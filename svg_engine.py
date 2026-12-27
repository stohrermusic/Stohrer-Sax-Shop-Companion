import math
import os
import re
import struct
import sys
import svgwrite
from config import (DEFAULT_SETTINGS, get_dart_settings_for_size, get_sizing_for_size,
                    get_engraving_settings_for_size, get_engraving_placement_for_size)

# numpy is optional — used only to vectorize the radial-bias nesting scan.
# The macOS Intel build ships without numpy; in that case we fall back to the
# pure-Python implementation (slower but identical results).
try:
    import numpy as _np
    _HAS_NUMPY = True
except ImportError:  # pragma: no cover
    _np = None
    _HAS_NUMPY = False

# ==========================================
# CORE MATH & LOGIC
# ==========================================

_SQUARE_POWER = 0.01  # small power → sign(c) * |c|^p approaches a square wave


def _wave_value(raw_cos, shape_factor):
    """Map a raw cosine value (-1..1) to a shaped wave value (-1..1).

    shape_factor spans triangle → sine → square:
      0.0  = Triangle (linear ramps between peak and valley)
      0.5  = Sine (the raw cosine itself)
      1.0  = Square (sharp transitions between flats at +/-1)
    Values in between blend smoothly — 0..0.5 blends triangle→sine,
    0.5..1 blends sine→square.
    """
    s = max(0.0, min(1.0, shape_factor))

    # Clamp for numerical safety before arcsin
    raw_c = max(-1.0, min(1.0, raw_cos))

    triangle = (2.0 / math.pi) * math.asin(raw_c)
    sine = raw_c
    sign = 1.0 if raw_c >= 0 else -1.0
    square = sign * (abs(raw_c) ** _SQUARE_POWER)

    if s <= 0.5:
        t = s * 2.0
        return (1.0 - t) * triangle + t * sine
    t = (s - 0.5) * 2.0
    return (1.0 - t) * sine + t * square


# Darted pads are cut with a dart tip at 12 o'clock, over the size label,
# so the label always has a tip's room above it rather than a notch (Matt,
# 2026-10-26; before this, whether a tip or a notch sat there depended on
# the pad size). The angle is in Y-down coordinates (SVG, the preview
# canvas); the G-code engine works Y-up and uses its negation.
DART_TIP_ANGLE = -math.pi / 2


def dart_wave_raw(num_points, theta, tip_angle=0.0):
    """Raw cosine of the dart wave at angle theta, peaking (a dart tip) at
    tip_angle. The SVG path, the G-code cut and the pad preview all walk
    the outline with this, so they turn the darts the same way."""
    return math.cos(num_points * (theta - tip_angle))


def calculate_star_path(cx, cy, outer_r, inner_r, num_points=12, shape_factor=0.5, tip_angle=0.0):
    """
    Generates an SVG path string for a darted (geared) leather pad shape.
    shape_factor spans 0.0 (Triangle) → 0.5 (Sine) → 1.0 (Square).
    A dart tip points at tip_angle (DART_TIP_ANGLE puts it over the label).
    """
    path_data = []

    avg_r = (outer_r + inner_r) / 2.0
    amplitude = (outer_r - inner_r) / 2.0

    steps = int(num_points * 8)
    if steps < 64:
        steps = 64

    angle_step = (2 * math.pi) / steps

    for i in range(steps + 1):
        theta = i * angle_step
        raw_wave = dart_wave_raw(num_points, theta, tip_angle)
        shaped_wave = _wave_value(raw_wave, shape_factor)
        r = avg_r + amplitude * shaped_wave

        x = cx + r * math.cos(theta)
        y = cy + r * math.sin(theta)

        command = "M" if i == 0 else "L"
        path_data.append(f"{command} {x:.3f} {y:.3f}")

    path_data.append("Z")
    return " ".join(path_data)

def leather_back_wrap(pad_size, multiplier, extra_base=0.0):
    base_wrap = 0
    if pad_size >= 45:
        base_wrap = 3.2
    elif pad_size >= 12:
        base_wrap = 1.2 + (pad_size - 12) * (2.0 / 33.0)
    elif pad_size >= 6:
        base_wrap = 1.0 + (pad_size - 6) * (0.2 / 6.0)
    else:
        base_wrap = 1.0
        
    # Apply the Dart Bonus (if any) before multiplier
    total_base = base_wrap + extra_base
    return total_base * multiplier

def get_felt_thickness_mm(settings, sizing=None):
    src = sizing or settings
    thickness = src.get("felt_thickness", 3.175)
    if src.get("felt_thickness_unit") == "in":
        return thickness * 25.4
    return thickness

def leather_wrap_for_size(pad_size, settings, sizing=None):
    """The back wrap the leather disc gets for this pad size, in mm: the
    size's base wrap, plus the dart wrap bonus when the size has darts,
    times the wrap multiplier. One place, because the leather disc and the
    adhesive ring are both built from it and must not drift apart."""
    if sizing is None:
        sizing = get_sizing_for_size(pad_size, settings)
    dart_cfg = get_dart_settings_for_size(pad_size, settings)
    if dart_cfg:
        bonus = dart_cfg.get("wrap_bonus", 0.75)
        return leather_back_wrap(pad_size, sizing["leather_wrap_multiplier"], extra_base=bonus)
    return leather_back_wrap(pad_size, sizing["leather_wrap_multiplier"])


def get_disc_diameter(pad_size, material, settings):
    if material == 'die_ring':
        return 70.0 if pad_size >= 40.0 else 50.0

    # The NESTING diameter of an adhesive ring, not its cut: the ring plus
    # the number engraved beside it when that number doesn't fit in the
    # hole. Renderers take the cut from adhesive_ring_geometry.
    if material == ADHESIVE_RING:
        return adhesive_ring_geometry(pad_size, settings)["footprint_r"] * 2

    sizing = get_sizing_for_size(pad_size, settings)

    if material == 'felt': return pad_size - sizing["felt_offset"]
    if material == 'card': return pad_size - (sizing["felt_offset"] + sizing["card_to_felt_offset"])
    if material == 'exact_size': return pad_size

    if material == 'leather':
        wrap = leather_wrap_for_size(pad_size, settings, sizing)
        felt_thickness_mm = get_felt_thickness_mm(settings, sizing)
        diameter = pad_size + 2 * (felt_thickness_mm + wrap)
        return round(diameter * 2) / 2

    return 0


# --- Adhesive rings ---------------------------------------------------------
# A ring of double-sided tape per pad, for sticking a thin silicone wrap to
# the back of the card (beta, Matt 2026-11-05). Opt-in fifth Pad Maker
# material. A plain ring: no engraving settings, no center-hole option, no
# darts. Its pad size is traced as single-stroke digits on the ring's own
# cut layer -- in the hole (on the waste plug) when the hole is big enough
# to read it, otherwise on the scrap just under the ring.
ADHESIVE_RING = 'adhesive_ring'
# Materials Labeled Zones never groups, whatever the Pad Maker's setting:
# adhesive rings, and Tooling's die inserts (see nest_with_zones).
ZONE_FREE_MATERIALS = (ADHESIVE_RING, 'die_ring')
ADHESIVE_RING_SOLID_MAX_PAD_MM = 9.5   # pads this size and under are solid discs, no inner cut (Matt)
ADHESIVE_RING_MIN_HOLE_MM = 2.0        # above that size, an inner diameter under this is dropped too
ADHESIVE_RING_MIN_WIDTH_MM = 0.5       # a trim can't thin the ring below this
ADHESIVE_RING_LEGIBLE_FONT_MM = 2.5    # smallest number height worth tracing; decides inside vs outside
ADHESIVE_RING_MAX_FONT_MM = 5.0        # cap for a number in a big hole
ADHESIVE_RING_HOLE_CLEARANCE_MM = 1.0  # inside number to the inner cut, all round
ADHESIVE_RING_OUTSIDE_GAP_MM = 1.0     # outer cut to the top of an outside number


def adhesive_ring_geometry(pad_size, settings):
    """Everything about one adhesive ring, relative to its center.

    The single source for the SVG renderer, the G-code engine, the pad
    preview and the nesting preview, and (through get_disc_diameter) for
    the nester's footprint.

      outer_r      cut radius = the card disc's radius for this pad size.
      inner_r      inner cut radius, or 0.0 when the part is a solid disc:
                   every pad of ADHESIVE_RING_SOLID_MAX_PAD_MM (9.5) and
                   under (Matt, 2026-11-05), and any larger pad whose inner
                   diameter would come out under ADHESIVE_RING_MIN_HOLE_MM.
      width        outer_r - inner_r wanted: the leather disc's back wrap
                   for this size (dart wrap bonus included) plus
                   settings["adhesive_ring_trim_mm"], never under
                   ADHESIVE_RING_MIN_WIDTH_MM.
      text, font   the pad size as the other materials print it, and its
                   height in mm.
      placement    'inside': centered in the hole at the largest height
                   that keeps ADHESIVE_RING_HOLE_CLEARANCE_MM to the inner
                   cut, capped at ADHESIVE_RING_MAX_FONT_MM. Chosen when
                   that height is at least ADHESIVE_RING_LEGIBLE_FONT_MM.
                   'outside': at the legible height on the scrap, centered
                   under the ring, ADHESIVE_RING_OUTSIDE_GAP_MM below the
                   outer cut. Small rings and solid discs.
      strokes      the number as stroke-font polylines (never filled),
                   in Y-DOWN coordinates relative to the ring center, so
                   "under" is +y. adhesive_ring_number_strokes() places
                   them for either output.
      box          (x0, y0, x1, y1) around the strokes, same frame.
      footprint_r  radius of the circle, centered on the ring, that holds
                   the ring and the number's box. Equal to outer_r for an
                   inside number. This is what nests; see get_disc_diameter.

    Returns the same keys with no strokes when the card disc itself has no
    size (outer_r <= 0), so callers never have to special-case it.
    """
    outer_r = get_disc_diameter(pad_size, 'card', settings) / 2
    try:
        trim = float(settings.get("adhesive_ring_trim_mm", 0.0) or 0.0)
    except (TypeError, ValueError):
        trim = 0.0
    width = max(leather_wrap_for_size(pad_size, settings) + trim, ADHESIVE_RING_MIN_WIDTH_MM)
    text = zone_label_text(pad_size)

    if outer_r <= 0:
        return {"outer_r": 0.0, "inner_r": 0.0, "width": width, "text": text,
                "font": 0.0, "placement": "outside", "strokes": [],
                "box": (0.0, 0.0, 0.0, 0.0), "footprint_r": 0.0}

    inner_d = 2 * (outer_r - width)
    solid = (pad_size <= ADHESIVE_RING_SOLID_MAX_PAD_MM + 1e-9
             or inner_d < ADHESIVE_RING_MIN_HOLE_MM)
    inner_r = 0.0 if solid else inner_d / 2

    # The number at height 1, centered on its own stroke box (Y-up, as the
    # stroke font is drawn). The font cell carries side bearings; centering
    # the strokes themselves is what makes "centered" true on the material.
    from gcode_engine import get_text_strokes
    unit = get_text_strokes(text, 1.0, 0.0, 0.0)
    pts = [p for stroke in unit for p in stroke]
    ux0, ux1 = min(p[0] for p in pts), max(p[0] for p in pts)
    uy0, uy1 = min(p[1] for p in pts), max(p[1] for p in pts)
    mx, my = (ux0 + ux1) / 2, (uy0 + uy1) / 2
    unit = [[(x - mx, y - my) for x, y in stroke] for stroke in unit]
    half_w, half_h = (ux1 - ux0) / 2, (uy1 - uy0) / 2
    reach = max(math.hypot(x, y) for stroke in unit for x, y in stroke)

    placement, font, dy = "outside", ADHESIVE_RING_LEGIBLE_FONT_MM, 0.0
    if inner_r > 0:
        fit = (inner_r - ADHESIVE_RING_HOLE_CLEARANCE_MM) / reach
        if fit >= ADHESIVE_RING_LEGIBLE_FONT_MM:
            placement, font = "inside", min(fit, ADHESIVE_RING_MAX_FONT_MM)
    if placement == "outside":
        dy = outer_r + ADHESIVE_RING_OUTSIDE_GAP_MM + half_h * font

    # Y-up font -> Y-down frame: the glyphs' tops point at -y, so the
    # number reads upright in the SVG as it is, and in the G-code once the
    # whole frame is flipped (adhesive_ring_number_strokes, y_up=True).
    strokes = [[(x * font, dy - y * font) for x, y in stroke] for stroke in unit]
    box = (-half_w * font, dy - half_h * font, half_w * font, dy + half_h * font)
    footprint_r = outer_r
    if placement == "outside":
        footprint_r = max(outer_r, max(math.hypot(bx, by)
                                       for bx in (box[0], box[2]) for by in (box[1], box[3])))
    return {"outer_r": outer_r, "inner_r": inner_r, "width": width, "text": text,
            "font": font, "placement": placement, "strokes": strokes,
            "box": box, "footprint_r": footprint_r}


def adhesive_ring_number_strokes(geom, cx, cy, y_up=False):
    """The ring's number as absolute polylines around a ring centered at
    (cx, cy). y_up=False for SVG and canvases; y_up=True for G-code, where
    cy is the already-flipped center -- the same physical points."""
    sign = -1.0 if y_up else 1.0
    return [[(cx + x, cy + sign * y) for x, y in stroke] for stroke in geom["strokes"]]

# --- Leather locator marks -------------------------------------------------
# Engraved guides on the leather showing where the felt sits, so a pad with
# no center hole can be centered by eye before pressing. Marks must be on the
# side the felt touches (flesh side), so the leather is cut flesh-side up.
LOCATOR_EDGE_MARGIN_MM = 1.0   # lines stop this far inside the cut (or the dart valleys)
LOCATOR_MIN_LINE_MM = 0.8      # a line shorter than this isn't a guide; drop it
LOCATOR_DASH_MM = 1.0
LOCATOR_GAP_MM = 0.6
LOCATOR_CIRCLE_SEGMENTS = 72
LOCATOR_STYLES = ("lines", "circle", "both")


def locator_marks_apply(pad_size, material, settings):
    """True when this pad gets locator marks: leather, feature on, size in range."""
    if material != 'leather' or not settings.get("locator_marks_enabled", False):
        return False
    lo = float(settings.get("locator_marks_min_size", 7.0))
    hi = float(settings.get("locator_marks_max_size", 16.0))
    return lo <= pad_size <= hi


def locator_mark_geometry(pad_size, outer_r, settings):
    """Locator mark primitives for one leather disc, relative to its center.

    Returns a dict {"felt_r": float, "circles": [radius, ...],
    "segments": [((x0, y0), (x1, y1)), ...], "dashed": bool} or None when
    the pad gets no marks. Everything is symmetric about both axes, so the
    same primitives serve SVG (Y-down) and G-code (Y-up) unchanged — both
    engines and the pad preview call this, which is what keeps them in
    agreement.

    The felt footprint on the flat leather is the felt disc itself:
    felt_r = get_disc_diameter(pad, 'felt') / 2. Lines run from the felt
    edge outward and stop LOCATOR_EDGE_MARGIN_MM inside the outer cut, or
    inside the dart valleys on a darted pad, so no mark runs off material.
    """
    if not locator_marks_apply(pad_size, 'leather', settings):
        return None
    felt_r = get_disc_diameter(pad_size, 'felt', settings) / 2
    if felt_r <= 0 or felt_r >= outer_r:
        return None

    # Outer limit: the dart valleys on a darted pad, else the cut.
    dart_cfg = get_dart_settings_for_size(pad_size, settings)
    limit_r = outer_r
    if dart_cfg is not None:
        sizing = get_sizing_for_size(pad_size, settings)
        inner_r = felt_r + get_felt_thickness_mm(settings, sizing) + dart_cfg.get("overwrap", 0.5)
        limit_r = inner_r if inner_r < outer_r else outer_r - 0.2
    outer_end = limit_r - LOCATOR_EDGE_MARGIN_MM

    style = settings.get("locator_marks_style", "lines")
    if style not in LOCATOR_STYLES:
        style = "lines"
    dashed = bool(settings.get("locator_marks_dashed", False))

    circles, segments = [], []
    if style in ("circle", "both"):
        circles.append(felt_r)
    if style in ("lines", "both") and outer_end - felt_r >= LOCATOR_MIN_LINE_MM:
        # Dashes are laid from the FELT edge outward, so the inner end — the
        # one that locates — is always a full dash landing exactly on felt_r.
        if dashed:
            spans = []
            start = felt_r
            while start < outer_end:
                end = min(start + LOCATOR_DASH_MM, outer_end)
                if end - start >= LOCATOR_DASH_MM * 0.4:
                    spans.append((start, end))
                start = end + LOCATOR_GAP_MM
        else:
            spans = [(felt_r, outer_end)]
        for ux, uy in ((1, 0), (-1, 0), (0, 1), (0, -1)):
            for a, b in spans:
                segments.append(((ux * a, uy * a), (ux * b, uy * b)))

    if not circles and not segments:
        return None
    return {"felt_r": felt_r, "circles": circles, "segments": segments, "dashed": dashed}


def locator_circle_points(radius, dashed, segments=LOCATOR_CIRCLE_SEGMENTS):
    """Polyline(s) for a locator circle, relative to the center.

    Solid: one closed polyline. Dashed: arcs of LOCATOR_DASH_MM separated by
    LOCATOR_GAP_MM, each sampled along the circle. Shared by G-code and the
    SVG dashed branch so both draw the same points.
    """
    if not dashed:
        return [[(radius * math.cos(2 * math.pi * i / segments),
                  radius * math.sin(2 * math.pi * i / segments)) for i in range(segments + 1)]]
    circ = 2 * math.pi * radius
    n = max(4, int(circ // (LOCATOR_DASH_MM + LOCATOR_GAP_MM)))
    pitch = 2 * math.pi / n
    dash_angle = pitch * LOCATOR_DASH_MM / (LOCATOR_DASH_MM + LOCATOR_GAP_MM)
    per_dash = max(3, int(math.ceil(segments / n)) + 1)
    arcs = []
    for k in range(n):
        a0 = k * pitch
        arcs.append([(radius * math.cos(a0 + dash_angle * j / (per_dash - 1)),
                      radius * math.sin(a0 + dash_angle * j / (per_dash - 1)))
                     for j in range(per_dash)])
    return arcs


def dart_valley_radius(pad_size, r, sizing, dart_cfg, settings):
    """Radius of a darted leather disc's dart valleys: the star's inner
    radius, before kerf. The felt disc plus the felt thickness plus the
    overwrap, never reaching the cut edge. Both engines cut the star from
    this, and with darted_out_from_valley on the "out" label placement
    measures from it to the top of the number (Matt, 2026-10-26: the
    label has to sit just inside the valley, and the valley's depth grows
    with pad size, so measuring from the cut edge needed a different
    value for every size band)."""
    felt_thick = get_felt_thickness_mm(settings, sizing)
    felt_r = (pad_size - sizing.get("felt_offset", 0.75)) / 2
    inner_r = felt_r + felt_thick + dart_cfg.get("overwrap", 0.5)
    if inner_r >= r:
        inner_r = r - 0.2
    return inner_r


def should_have_center_hole(pad_size, hole_dia, settings):
    sizing = get_sizing_for_size(pad_size, settings)
    min_size = sizing.get("min_hole_size", 16.5)
    return hole_dia > 0 and pad_size >= min_size

def check_for_oversized_engravings(pads, material_vars, settings):
    oversized = {}
    for material, var in material_vars.items():
        if not var.get(): continue
        # Adhesive rings carry no engraving settings; their number sizes
        # itself (adhesive_ring_geometry), so there is nothing to warn about.
        if material == ADHESIVE_RING: continue

        oversized_sizes = set()
        for pad in pads:
            pad_size = pad['size']
            eng_cfg = get_engraving_settings_for_size(pad_size, settings)
            font_size = eng_cfg.get("engraving_font_size", {}).get(material, 2.0)
            diameter = get_disc_diameter(pad_size, material, settings)
            radius = diameter / 2
            if font_size >= radius * 0.8:
                oversized_sizes.add(pad_size)

        if oversized_sizes:
            oversized[material] = oversized_sizes
    return oversized

def _scan_radial_python(dia, r_val, placed_list, target_x, target_y,
                         width_mm, height_mm, spacing_mm):
    """Reference Python implementation of the radial (closest-to-target) scan.

    Iterates the full sheet at 1 mm steps starting from spacing_mm, keeping
    the closest valid (non-colliding) cell to the target point. Iteration
    order is y-outer, x-inner so that on ties the earlier-visited cell wins.

    Kept as a fallback for environments without numpy and as the parity
    reference for tests.
    """
    best_pos = None
    best_dist = float('inf')
    y = spacing_mm
    while y + dia + spacing_mm <= height_mm:
        x = spacing_mm
        while x + dia + spacing_mm <= width_mm:
            cx, cy = x + r_val, y + r_val
            dist = math.sqrt((cx - target_x) ** 2 + (cy - target_y) ** 2)
            if dist < best_dist:
                is_collision = any(
                    (cx - px)**2 + (cy - py)**2 < (r_val + pr + spacing_mm)**2
                    for _, px, py, pr in placed_list)
                if not is_collision:
                    best_dist = dist
                    best_pos = (cx, cy)
            x += 1
        y += 1
    return best_pos


def _scan_radial_numpy(dia, r_val, placed_list, target_x, target_y,
                        width_mm, height_mm, spacing_mm):
    """Vectorized radial scan. Identical results to _scan_radial_python.

    Builds the candidate grid as a numpy array, computes squared distance
    to the target in one bulk op, argsorts (stable so y-then-x tie-break
    is preserved), then walks the sorted candidates and returns the first
    non-colliding cell — which is by construction the closest valid cell.
    """
    # The Python loop visits x in [spacing_mm, spacing_mm+1, ...] while
    # x + dia + spacing_mm <= width_mm. So the largest x is x_max =
    # width_mm - dia - spacing_mm. The number of integer steps from
    # spacing_mm to x_max inclusive is floor(x_max - spacing_mm) + 1.
    x_max = width_mm - dia - spacing_mm
    y_max = height_mm - dia - spacing_mm
    eps = 1e-9
    if x_max < spacing_mm - eps or y_max < spacing_mm - eps:
        return None
    n_x = int(math.floor(x_max - spacing_mm + eps)) + 1
    n_y = int(math.floor(y_max - spacing_mm + eps)) + 1
    if n_x <= 0 or n_y <= 0:
        return None

    xs = spacing_mm + _np.arange(n_x, dtype=_np.float64)
    ys = spacing_mm + _np.arange(n_y, dtype=_np.float64)
    cxs = xs + r_val  # candidate disc-center x for each column
    cys = ys + r_val  # candidate disc-center y for each row
    cxs0 = float(cxs[0])
    cys0 = float(cys[0])

    # Build occupancy mask: True where a candidate disc would collide with
    # an already-placed pad. Each placed pad only affects cells inside the
    # bounding box of its exclusion zone, so the per-pad work scales with
    # pad area, not full-sheet area.
    occupied = _np.zeros((n_y, n_x), dtype=bool)
    for _, px, py, pr in placed_list:
        rsum = r_val + pr + spacing_mm
        xi_min = int(math.ceil((px - rsum - cxs0) - eps))
        xi_max = int(math.floor((px + rsum - cxs0) + eps))
        yi_min = int(math.ceil((py - rsum - cys0) - eps))
        yi_max = int(math.floor((py + rsum - cys0) + eps))
        if xi_min < 0:
            xi_min = 0
        if yi_min < 0:
            yi_min = 0
        if xi_max > n_x - 1:
            xi_max = n_x - 1
        if yi_max > n_y - 1:
            yi_max = n_y - 1
        if xi_max < xi_min or yi_max < yi_min:
            continue
        sub_cx = cxs[xi_min:xi_max + 1]
        sub_cy = cys[yi_min:yi_max + 1]
        sub_d2 = (sub_cx[None, :] - px) ** 2 + (sub_cy[:, None] - py) ** 2
        occupied[yi_min:yi_max + 1, xi_min:xi_max + 1] |= sub_d2 < rsum * rsum

    # Distance² from each candidate to the target. Invalid (occupied) cells
    # become +inf so argmin skips them. argmin's first-occurrence tie-break
    # matches the y-outer/x-inner flat order of the Python reference.
    dx = cxs - target_x
    dy = cys - target_y
    dist_sq = dy[:, None] ** 2 + dx[None, :] ** 2
    if occupied.any():
        masked = _np.where(occupied, _np.inf, dist_sq)
    else:
        masked = dist_sq

    flat_idx = int(_np.argmin(masked))
    if not _np.isfinite(masked.flat[flat_idx]):
        return None
    yi = flat_idx // n_x
    xi = flat_idx % n_x
    return (float(cxs[xi]), float(cys[yi]))


def _scan_radial(dia, r_val, placed_list, target_x, target_y,
                  width_mm, height_mm, spacing_mm):
    """Dispatch to the numpy-vectorized scan if available, else Python."""
    if _HAS_NUMPY:
        return _scan_radial_numpy(dia, r_val, placed_list,
                                   target_x, target_y,
                                   width_mm, height_mm, spacing_mm)
    return _scan_radial_python(dia, r_val, placed_list,
                                target_x, target_y,
                                width_mm, height_mm, spacing_mm)


def _scan_linear_python(dia, r_val, placed_list, width_mm, height_mm, spacing_mm,
                        scan_x_reversed, scan_y_reversed, x_primary):
    """Reference Python implementation of the linear (cardinal / no-bias) scan.

    Walks the sheet at 1 mm steps from the biased edge -- y-outer / x-inner,
    or x-outer / y-inner for the east/west biases -- and returns the first
    cell whose disc collides with nothing in ``placed_list``. Preserved
    verbatim from the pre-vectorization closure inside _nest_discs: it is
    the parity reference for _scan_linear_numpy and the runtime fallback
    when numpy is unavailable.
    """
    if scan_y_reversed:
        y_start = height_mm - spacing_mm - dia
        y_ok = lambda yv: yv >= spacing_mm
        y_step = -1
    else:
        y_start = spacing_mm
        y_ok = lambda yv: yv + dia + spacing_mm <= height_mm
        y_step = 1

    if scan_x_reversed:
        x_start = width_mm - spacing_mm - dia
        x_ok = lambda xv: xv >= spacing_mm
        x_step = -1
    else:
        x_start = spacing_mm
        x_ok = lambda xv: xv + dia + spacing_mm <= width_mm
        x_step = 1

    if x_primary:
        x = x_start
        while x_ok(x):
            y = y_start
            while y_ok(y):
                cx, cy = x + r_val, y + r_val
                is_collision = any((cx - px)**2 + (cy - py)**2 < (r_val + pr + spacing_mm)**2 for _, px, py, pr in placed_list)
                if not is_collision:
                    return (cx, cy)
                y += y_step
            x += x_step
    else:
        y = y_start
        while y_ok(y):
            x = x_start
            while x_ok(x):
                cx, cy = x + r_val, y + r_val
                is_collision = any((cx - px)**2 + (cy - py)**2 < (r_val + pr + spacing_mm)**2 for _, px, py, pr in placed_list)
                if not is_collision:
                    return (cx, cy)
                x += x_step
            y += y_step
    return None


def _linear_axis_cells(extent_mm, dia, spacing_mm, reversed_scan):
    """The 1 mm cell origins the Python reference visits along one axis.

    Returns (visit, ascending): ``visit`` in scan order, ``ascending`` the
    same values low-to-high (the layout _build_occupancy_grid needs). Both
    are None when not even one disc fits. A forward scan starts at
    spacing_mm and runs while ``v + dia + spacing_mm <= extent``; a reversed
    scan starts at ``extent - spacing_mm - dia`` and runs while
    ``v >= spacing_mm`` -- the two grids are anchored at opposite edges and
    only coincide when the free span is a whole number of millimetres.
    """
    eps = 1e-9
    far = extent_mm - spacing_mm - dia
    if far < spacing_mm - eps:
        return None, None
    n = int(math.floor(far - spacing_mm + eps)) + 1
    if n <= 0:
        return None, None
    if reversed_scan:
        visit = far - _np.arange(n, dtype=_np.float64)
        return visit, visit[::-1]
    visit = spacing_mm + _np.arange(n, dtype=_np.float64)
    return visit, visit


def _scan_linear_numpy(dia, r_val, placed_list, width_mm, height_mm, spacing_mm,
                       scan_x_reversed, scan_y_reversed, x_primary):
    """Vectorized linear scan. Identical results to _scan_linear_python.

    Builds the occupancy mask once over the whole candidate grid (per-pad
    work limited to each pad's exclusion bounding box), flips the axes into
    the reference's visit order, and takes the first free cell -- exactly
    the cell the Python loop would have returned on.

    Until this existed the cardinal and "off" biases were the one scan
    still running the pure-Python loop: O(cells x placed) per disc, which
    on a 15.5" square felt sheet with ~120 pads took minutes on the Tk main
    thread. Windows reported the app as hung and users force-closed it.
    """
    xs_visit, xs_asc = _linear_axis_cells(width_mm, dia, spacing_mm, scan_x_reversed)
    ys_visit, ys_asc = _linear_axis_cells(height_mm, dia, spacing_mm, scan_y_reversed)
    if xs_visit is None or ys_visit is None:
        return None

    occupied = _build_occupancy_grid(xs_asc + r_val, ys_asc + r_val, r_val,
                                     placed_list, spacing_mm)
    # Reorder the ascending (n_y, n_x) grid into the reference's visit order.
    if scan_y_reversed:
        occupied = occupied[::-1, :]
    if scan_x_reversed:
        occupied = occupied[:, ::-1]
    if x_primary:
        occupied = occupied.T          # x-outer / y-inner
    free = ~occupied
    if not free.any():
        return None
    flat_idx = int(_np.argmax(free.ravel()))
    if x_primary:
        n_y = ys_visit.shape[0]
        xi, yi = flat_idx // n_y, flat_idx % n_y
    else:
        n_x = xs_visit.shape[0]
        yi, xi = flat_idx // n_x, flat_idx % n_x
    return (float(xs_visit[xi]) + r_val, float(ys_visit[yi]) + r_val)


def _scan_linear(*args, **kwargs):
    """Dispatch to the numpy-vectorized scan if available, else Python."""
    if _HAS_NUMPY:
        return _scan_linear_numpy(*args, **kwargs)
    return _scan_linear_python(*args, **kwargs)


# Die inserts always nest in rows from the sheet's bottom-left corner as
# drawn: the bottom row left to right, then the next row up, largest first
# (the "s" scan). That corner is the G-code origin and where the head is
# jogged to for Frame & Cut. Not the corner scan ("sw"), which also starts
# there: it places smallest first, so a mixed list leaves its 70 mm rings
# for the last sheets and needs more of them (the full set 7 to 60 on a
# 12 x 12 in sheet: 6 sheets from the corner scan, 5 by rows).
DIE_NEST_EDGE_BIAS = "s"


def nest_edge_bias(material, settings):
    """The edge bias a nest of `material` scans with.

    Pads use the Pad Maker's Edge Bias setting. Tooling's die inserts do
    not: they share the settings dict, so they used to inherit whatever the
    Pad Maker was set to, and its default ("center") starts in the middle
    of the sheet, which is the worst start for rings that are 50 and 70 mm
    across (seven dies, 30 to 44, on a 130 x 130 mm sheet: 1 placed from
    the centre, 3 by rows, and the job done in two sheets where the centre
    took three). Both nesters read the bias here and nowhere else,
    so every die path (SVG, G-code, Frame & Cut, the fit check, Scrap
    Mode) nests the same layout, and the Pad Maker's setting is never
    written to.
    """
    if material == 'die_ring':
        return DIE_NEST_EDGE_BIAS
    return settings.get("edge_bias", "center")


def _nest_discs(pads, material, width_mm, height_mm, settings, spacing_mm=1.0, polygon=None, preplaced=None):
    """
    Greedy circle-packing algorithm. Returns list of placed discs as (pad_size, cx, cy, r).
    Discs that couldn't be placed are omitted from the result.

    If polygon is provided (list of (x,y) tuples in mm), uses polygon nesting instead of rectangle.

    Supports 'max' quantity: fixed-qty pads are placed first, then max pads fill remaining space.
    """
    if polygon:
        return _nest_discs_polygon(pads, material, settings, polygon,
                                    spacing_mm, preplaced=preplaced)

    # Separate fixed and max pads
    fixed_pads = [p for p in pads if p['qty'] != 'max']
    max_pads = [p for p in pads if p['qty'] == 'max']

    # Build disc list from fixed pads
    discs = []
    for pad in fixed_pads:
        pad_size, qty = pad['size'], pad['qty']
        diameter = get_disc_diameter(pad_size, material, settings)
        for _ in range(qty):
            discs.append((pad_size, diameter))

    # Seeding `placed` marks space as already taken without contributing
    # to the result: the scan functions collision-check against this list
    # unchanged, so no scan math (and no parity contract) is touched. The
    # caller strips the seeds back out. Used to keep pads out of areas a
    # labeled group already owns.
    n_pre = len(preplaced or [])
    placed = list(preplaced or [])
    fixed_total = len(discs)
    fixed_placed = 0

    # Edge bias scan direction
    edge_bias = nest_edge_bias(material, settings)

    # Corner bias: smallest first (small discs nestle into corners efficiently).
    # All others: largest first (standard greedy circle packing).
    if edge_bias in ("nw", "ne", "sw", "se"):
        discs.sort(key=lambda x: x[1])
    else:
        discs.sort(key=lambda x: -x[1])
    scan_y_reversed = edge_bias in ("s", "se", "sw")
    scan_x_reversed = edge_bias in ("e", "ne", "se")
    is_radial = edge_bias in ("center", "ne", "nw", "se", "sw")
    x_primary = edge_bias in ("w", "e")

    # Radial targets for distance-based placement
    _radial_targets = {
        "center": (width_mm / 2, height_mm / 2),
        "nw": (0, 0),
        "ne": (width_mm, 0),
        "sw": (0, height_mm),
        "se": (width_mm, height_mm),
    }

    def _scan_place(dia, r_val, placed_list):
        """Scan the sheet for a valid placement respecting edge bias direction."""

        if is_radial:
            target_x, target_y = _radial_targets[edge_bias]
            return _scan_radial(dia, r_val, placed_list, target_x, target_y,
                                width_mm, height_mm, spacing_mm)

        # Cardinal directions and "off": linear scan from the biased edge
        return _scan_linear(dia, r_val, placed_list, width_mm, height_mm, spacing_mm,
                            scan_x_reversed, scan_y_reversed, x_primary)

    # Place fixed pads
    for pad_size, dia in discs:
        r = dia / 2
        pos = _scan_place(dia, r, placed)
        if pos:
            placed.append((pad_size, pos[0], pos[1], r))
            fixed_placed += 1

    # Fill remaining space with max pad (if any)
    if max_pads:
        max_pad = max_pads[0]
        max_size = max_pad['size']
        max_dia = get_disc_diameter(max_size, material, settings)
        max_r = max_dia / 2

        while True:
            pos = _scan_place(max_dia, max_r, placed)
            if pos:
                placed.append((max_size, pos[0], pos[1], max_r))
            else:
                break  # No more room for max pads

    # Drop the seeds — they were space reservations, not results.
    return placed[n_pre:], fixed_placed, fixed_total


# ==========================================
# POLYGON NESTING HELPERS
# ==========================================

def _point_in_polygon(x, y, polygon):
    """
    Ray casting algorithm to check if point (x,y) is inside polygon.
    Polygon is a list of (x, y) tuples.
    """
    n = len(polygon)
    inside = False

    j = n - 1
    for i in range(n):
        xi, yi = polygon[i]
        xj, yj = polygon[j]

        if ((yi > y) != (yj > y)) and (x < (xj - xi) * (y - yi) / (yj - yi) + xi):
            inside = not inside
        j = i

    return inside


def _distance_point_to_segment(px, py, x1, y1, x2, y2):
    """
    Calculate the minimum distance from point (px, py) to line segment (x1,y1)-(x2,y2).
    """
    dx = x2 - x1
    dy = y2 - y1
    length_sq = dx * dx + dy * dy

    if length_sq == 0:
        # Segment is a point
        return math.sqrt((px - x1) ** 2 + (py - y1) ** 2)

    # Parameter t for projection onto segment
    t = max(0, min(1, ((px - x1) * dx + (py - y1) * dy) / length_sq))

    # Closest point on segment
    closest_x = x1 + t * dx
    closest_y = y1 + t * dy

    return math.sqrt((px - closest_x) ** 2 + (py - closest_y) ** 2)


def _circle_fits_in_polygon(cx, cy, radius, polygon, spacing_mm=1.0):
    """
    Check if a circle with center (cx, cy) and given radius fits inside the polygon.
    The circle must be at least spacing_mm away from all edges.
    """
    # First check if center is inside
    if not _point_in_polygon(cx, cy, polygon):
        return False

    # Check distance to each edge
    n = len(polygon)
    for i in range(n):
        x1, y1 = polygon[i]
        x2, y2 = polygon[(i + 1) % n]

        dist = _distance_point_to_segment(cx, cy, x1, y1, x2, y2)
        if dist < radius + spacing_mm:
            return False

    return True


def _distance_to_nearest_edge(cx, cy, polygon):
    """Calculate minimum distance from point (cx, cy) to any polygon edge."""
    min_dist = float('inf')
    n = len(polygon)
    for i in range(n):
        x1, y1 = polygon[i]
        x2, y2 = polygon[(i + 1) % n]
        dist = _distance_point_to_segment(cx, cy, x1, y1, x2, y2)
        min_dist = min(min_dist, dist)
    return min_dist


def _distance_to_nearest_vertex(cx, cy, polygon):
    """Calculate minimum distance from point (cx, cy) to any polygon vertex (corner)."""
    min_dist = float('inf')
    for vx, vy in polygon:
        dist = math.sqrt((cx - vx) ** 2 + (cy - vy) ** 2)
        min_dist = min(min_dist, dist)
    return min_dist


# ==========================================
# VECTORIZED POLYGON HELPERS (numpy)
# ==========================================
# These mirror the scalar polygon helpers above but operate on a 2D grid of
# candidate cells in a single bulk op. Used by the vectorized polygon scan.
# Each returns a numpy array shape (n_y, n_x); the per-pad polygon-nesting
# loops then mask + argmin to find the best valid cell.

def _points_in_polygon_grid(cxs, cys, polygon):
    """Vectorized ray-cast point-in-polygon for a candidate grid.

    cxs: 1D numpy array of candidate x values (length n_x).
    cys: 1D numpy array of candidate y values (length n_y).
    Returns: bool array shape (n_y, n_x), True where (cx, cy) is inside.

    Matches the per-point algorithm in _point_in_polygon exactly: for each
    edge (j -> i), toggle inside where the edge crosses the cell's y AND
    the cell's x is to the left of the intersection.
    """
    cx_grid = cxs[None, :].astype(_np.float64)
    cy_grid = cys[:, None].astype(_np.float64)
    inside = _np.zeros((cy_grid.shape[0], cx_grid.shape[1]), dtype=bool)
    n = len(polygon)
    with _np.errstate(divide='ignore', invalid='ignore'):
        for i in range(n):
            xi, yi = polygon[i]
            xj, yj = polygon[(i - 1) % n]
            cross = (yi > cy_grid) != (yj > cy_grid)
            # For horizontal edges (yi == yj) the division is by zero; the
            # `cross` mask is False for all cells there (both sides equal),
            # so the NaN/inf produced in x_intersect never feeds the xor.
            x_intersect = (xj - xi) * (cy_grid - yi) / (yj - yi) + xi
            below = cx_grid < x_intersect
            inside ^= cross & below
    return inside


def _distances_grid_to_segment(cx_grid, cy_grid, x1, y1, x2, y2):
    """Distance from each cell in (cx_grid, cy_grid) to a single line segment.

    cx_grid, cy_grid: 2D broadcasting-shaped numpy arrays (or compatible).
    Returns: 2D array of distances, same shape as the broadcast of inputs.
    """
    dx = x2 - x1
    dy = y2 - y1
    length_sq = dx * dx + dy * dy
    if length_sq < 1e-12:
        # Degenerate segment — distance to the point.
        return _np.sqrt((cx_grid - x1) ** 2 + (cy_grid - y1) ** 2)
    t = ((cx_grid - x1) * dx + (cy_grid - y1) * dy) / length_sq
    t = _np.clip(t, 0.0, 1.0)
    proj_x = x1 + t * dx
    proj_y = y1 + t * dy
    return _np.sqrt((cx_grid - proj_x) ** 2 + (cy_grid - proj_y) ** 2)


def _distances_grid_to_polygon_edges(cxs, cys, polygon):
    """Min distance from each cell to any polygon edge. Returns (n_y, n_x)."""
    cx_grid = cxs[None, :].astype(_np.float64)
    cy_grid = cys[:, None].astype(_np.float64)
    min_dist = _np.full((cy_grid.shape[0], cx_grid.shape[1]), _np.inf,
                         dtype=_np.float64)
    n = len(polygon)
    for i in range(n):
        x1, y1 = polygon[i]
        x2, y2 = polygon[(i + 1) % n]
        d = _distances_grid_to_segment(cx_grid, cy_grid, x1, y1, x2, y2)
        _np.minimum(min_dist, d, out=min_dist)
    return min_dist


def _distances_grid_to_vertices(cxs, cys, polygon):
    """Min distance from each cell to any polygon vertex. Returns (n_y, n_x)."""
    cx_grid = cxs[None, :].astype(_np.float64)
    cy_grid = cys[:, None].astype(_np.float64)
    min_dist = _np.full((cy_grid.shape[0], cx_grid.shape[1]), _np.inf,
                         dtype=_np.float64)
    for vx, vy in polygon:
        d = _np.sqrt((cx_grid - vx) ** 2 + (cy_grid - vy) ** 2)
        _np.minimum(min_dist, d, out=min_dist)
    return min_dist


def _build_occupancy_grid(cxs, cys, r_val, placed_discs, spacing_mm):
    """Boolean occupancy mask (n_y, n_x) — True where a disc would collide.

    Per-pad work is limited to the bounding box of its exclusion zone so
    cost scales with pad area rather than full-sheet area.
    """
    n_x = len(cxs)
    n_y = len(cys)
    occupied = _np.zeros((n_y, n_x), dtype=bool)
    if not placed_discs:
        return occupied
    cxs0 = float(cxs[0])
    cys0 = float(cys[0])
    # The grid steps by 1 in this codebase. If that ever changes, derive
    # the step from cxs/cys instead of hard-coding it here.
    eps = 1e-9
    for _, px, py, pr in placed_discs:
        rsum = r_val + pr + spacing_mm
        xi_min = int(math.ceil((px - rsum - cxs0) - eps))
        xi_max = int(math.floor((px + rsum - cxs0) + eps))
        yi_min = int(math.ceil((py - rsum - cys0) - eps))
        yi_max = int(math.floor((py + rsum - cys0) + eps))
        if xi_min < 0:
            xi_min = 0
        if yi_min < 0:
            yi_min = 0
        if xi_max > n_x - 1:
            xi_max = n_x - 1
        if yi_max > n_y - 1:
            yi_max = n_y - 1
        if xi_max < xi_min or yi_max < yi_min:
            continue
        sub_cx = cxs[xi_min:xi_max + 1]
        sub_cy = cys[yi_min:yi_max + 1]
        sub_d2 = (sub_cx[None, :] - px) ** 2 + (sub_cy[:, None] - py) ** 2
        occupied[yi_min:yi_max + 1, xi_min:xi_max + 1] |= sub_d2 < rsum * rsum
    return occupied


# ==========================================
# POLYGON SCAN — PYTHON REFERENCE & NUMPY
# ==========================================
# Both implementations match the original nested-function behavior exactly:
# y-outer / x-inner iteration, strict `score < best_score` tie-break (the
# first cell to reach the minimum wins), 1mm grid step starting at
# (min_x + spacing_mm, min_y + spacing_mm).

def _find_best_polygon_large_python(r, placed_discs, polygon,
                                     min_x, max_x, min_y, max_y,
                                     centroid_x, centroid_y,
                                     bias_target_x, bias_target_y, bias_weight,
                                     spacing_mm, step):
    """Reference Python scan for large-disc polygon placement."""
    best_pos = None
    best_score = float('inf')
    y = min_y + spacing_mm
    while y + r <= max_y:
        x = min_x + spacing_mm
        while x + r <= max_x:
            cx, cy = x + r, y + r
            if bias_weight == 0.0:
                bias = 0.0
            else:
                bias = bias_weight * math.sqrt(
                    (cx - bias_target_x) ** 2 + (cy - bias_target_y) ** 2)
            score = math.sqrt(
                (cx - centroid_x) ** 2 + (cy - centroid_y) ** 2) + bias
            if score < best_score:
                if _circle_fits_in_polygon(cx, cy, r, polygon, spacing_mm):
                    is_collision = any(
                        (cx - px) ** 2 + (cy - py) ** 2
                        < (r + pr + spacing_mm) ** 2
                        for _, px, py, pr in placed_discs)
                    if not is_collision:
                        best_score = score
                        best_pos = (cx, cy)
            x += step
        y += step
    return best_pos


def _find_best_polygon_small_python(r, placed_discs, polygon,
                                     min_x, max_x, min_y, max_y,
                                     bias_target_x, bias_target_y, bias_weight,
                                     spacing_mm, step):
    """Reference Python scan for small-disc polygon placement (edge-seeking)."""
    best_pos = None
    best_score = float('inf')
    y = min_y + spacing_mm
    while y + r <= max_y:
        x = min_x + spacing_mm
        while x + r <= max_x:
            cx, cy = x + r, y + r
            if not _circle_fits_in_polygon(cx, cy, r, polygon, spacing_mm):
                x += step
                continue
            is_collision = any(
                (cx - px) ** 2 + (cy - py) ** 2 < (r + pr + spacing_mm) ** 2
                for _, px, py, pr in placed_discs)
            if is_collision:
                x += step
                continue

            edge_dist = _distance_to_nearest_edge(cx, cy, polygon)
            edge_gap = edge_dist - r - spacing_mm
            vertex_dist = _distance_to_nearest_vertex(cx, cy, polygon)
            if not placed_discs:
                snugness = 0
            else:
                min_gap = float('inf')
                for _, px, py, pr in placed_discs:
                    dist = math.sqrt((cx - px) ** 2 + (cy - py) ** 2)
                    gap = dist - (r + pr + spacing_mm)
                    if gap < min_gap:
                        min_gap = gap
                snugness = min_gap
            if bias_weight == 0.0:
                bias = 0.0
            else:
                bias = bias_weight * math.sqrt(
                    (cx - bias_target_x) ** 2 + (cy - bias_target_y) ** 2)
            score = edge_gap * 1.0 + vertex_dist * 0.3 + snugness * 0.5 + bias
            if score < best_score:
                best_score = score
                best_pos = (cx, cy)
            x += step
        y += step
    return best_pos


def _polygon_candidate_grid(r, min_x, max_x, min_y, max_y, spacing_mm, step):
    """Build the same candidate grid as the Python polygon scan.

    Returns (cxs, cys) numpy arrays, or (None, None) if no candidates fit.
    """
    eps = 1e-9
    x_start = min_x + spacing_mm
    y_start = min_y + spacing_mm
    x_max = max_x - r
    y_max = max_y - r
    if x_start > x_max + eps or y_start > y_max + eps:
        return None, None
    n_x = int(math.floor((x_max - x_start) / step + eps)) + 1
    n_y = int(math.floor((y_max - y_start) / step + eps)) + 1
    if n_x <= 0 or n_y <= 0:
        return None, None
    xs = x_start + _np.arange(n_x, dtype=_np.float64) * step
    ys = y_start + _np.arange(n_y, dtype=_np.float64) * step
    cxs = xs + r
    cys = ys + r
    return cxs, cys


def _find_best_polygon_large_numpy(r, placed_discs, polygon,
                                    min_x, max_x, min_y, max_y,
                                    centroid_x, centroid_y,
                                    bias_target_x, bias_target_y, bias_weight,
                                    spacing_mm, step):
    """Vectorized large-disc polygon scan. Identical results to the Python ref."""
    cxs, cys = _polygon_candidate_grid(r, min_x, max_x, min_y, max_y,
                                        spacing_mm, step)
    if cxs is None:
        return None

    inside = _points_in_polygon_grid(cxs, cys, polygon)
    edge_dist = _distances_grid_to_polygon_edges(cxs, cys, polygon)
    valid = inside & (edge_dist >= r + spacing_mm)

    occupied = _build_occupancy_grid(cxs, cys, r, placed_discs, spacing_mm)
    valid &= ~occupied

    if not valid.any():
        return None

    score = _np.sqrt((cxs[None, :] - centroid_x) ** 2
                     + (cys[:, None] - centroid_y) ** 2)
    if bias_weight > 0.0:
        score = score + bias_weight * _np.sqrt(
            (cxs[None, :] - bias_target_x) ** 2
            + (cys[:, None] - bias_target_y) ** 2)

    masked = _np.where(valid, score, _np.inf)
    flat_idx = int(_np.argmin(masked))
    if not _np.isfinite(masked.flat[flat_idx]):
        return None
    n_x = cxs.shape[0]
    yi = flat_idx // n_x
    xi = flat_idx % n_x
    return (float(cxs[xi]), float(cys[yi]))


def _find_best_polygon_small_numpy(r, placed_discs, polygon,
                                    min_x, max_x, min_y, max_y,
                                    bias_target_x, bias_target_y, bias_weight,
                                    spacing_mm, step):
    """Vectorized small-disc polygon scan. Identical results to the Python ref."""
    cxs, cys = _polygon_candidate_grid(r, min_x, max_x, min_y, max_y,
                                        spacing_mm, step)
    if cxs is None:
        return None

    inside = _points_in_polygon_grid(cxs, cys, polygon)
    edge_dist = _distances_grid_to_polygon_edges(cxs, cys, polygon)
    valid = inside & (edge_dist >= r + spacing_mm)

    occupied = _build_occupancy_grid(cxs, cys, r, placed_discs, spacing_mm)
    valid &= ~occupied

    if not valid.any():
        return None

    vertex_dist = _distances_grid_to_vertices(cxs, cys, polygon)
    edge_gap = edge_dist - r - spacing_mm

    if placed_discs:
        snugness = _np.full((cys.shape[0], cxs.shape[0]), _np.inf,
                             dtype=_np.float64)
        for _, px, py, pr in placed_discs:
            d = _np.sqrt((cxs[None, :] - px) ** 2 + (cys[:, None] - py) ** 2)
            gap = d - (r + pr + spacing_mm)
            _np.minimum(snugness, gap, out=snugness)
    else:
        snugness = _np.zeros((cys.shape[0], cxs.shape[0]), dtype=_np.float64)

    score = edge_gap * 1.0 + vertex_dist * 0.3 + snugness * 0.5
    if bias_weight > 0.0:
        score = score + bias_weight * _np.sqrt(
            (cxs[None, :] - bias_target_x) ** 2
            + (cys[:, None] - bias_target_y) ** 2)

    masked = _np.where(valid, score, _np.inf)
    flat_idx = int(_np.argmin(masked))
    if not _np.isfinite(masked.flat[flat_idx]):
        return None
    n_x = cxs.shape[0]
    yi = flat_idx // n_x
    xi = flat_idx % n_x
    return (float(cxs[xi]), float(cys[yi]))


def _find_best_polygon_large(*args, **kwargs):
    """Dispatch to vectorized scan if numpy is available."""
    if _HAS_NUMPY:
        return _find_best_polygon_large_numpy(*args, **kwargs)
    return _find_best_polygon_large_python(*args, **kwargs)


def _find_best_polygon_small(*args, **kwargs):
    """Dispatch to vectorized scan if numpy is available."""
    if _HAS_NUMPY:
        return _find_best_polygon_small_numpy(*args, **kwargs)
    return _find_best_polygon_small_python(*args, **kwargs)


def _nest_discs_polygon(pads, material, settings, polygon, spacing_mm=1.0, preplaced=None):
    """
    Smart circle-packing algorithm for polygon boundaries.

    - Large discs: prefer positions closest to centroid (center-out)
    - Small discs: prefer edges, corners, and snug fits against other discs

    Supports 'max' quantity: fixed-qty pads are placed first, then max pads fill remaining space.

    Returns list of placed discs as (pad_size, cx, cy, r).
    """
    # Separate fixed and max pads
    fixed_pads = [p for p in pads if p['qty'] != 'max']
    max_pads = [p for p in pads if p['qty'] == 'max']

    discs = []
    for pad in fixed_pads:
        pad_size, qty = pad['size'], pad['qty']
        diameter = get_disc_diameter(pad_size, material, settings)
        for _ in range(qty):
            discs.append((pad_size, diameter))
    discs.sort(key=lambda x: -x[1])  # Largest first
    # See _nest_discs for why seeding `placed` is safe.
    n_pre = len(preplaced or [])
    placed = list(preplaced or [])
    fixed_total = len(discs)
    fixed_placed = 0

    # Get bounding box of polygon for search limits
    min_x = min(p[0] for p in polygon)
    max_x = max(p[0] for p in polygon)
    min_y = min(p[1] for p in polygon)
    max_y = max(p[1] for p in polygon)

    # Calculate polygon centroid
    n = len(polygon)
    centroid_x = sum(p[0] for p in polygon) / n
    centroid_y = sum(p[1] for p in polygon) / n

    # Size threshold - small pads use edge-seeking behavior
    if settings.get("dart_range_mode", "universal") == "range":
        ranges = settings.get("dart_ranges", [])
        size_threshold = max((r["max_size"] for r in ranges), default=18.0) if ranges else 18.0
    else:
        size_threshold = settings.get("dart_threshold", 18.0)

    # Edge bias: compute a target point that pulls discs toward the biased edge/corner
    edge_bias = nest_edge_bias(material, settings)
    # Map bias direction to a target point on/near the polygon bounding box
    _bias_targets = {
        "center": (centroid_x, centroid_y),
        "n":  (centroid_x, min_y),
        "ne": (max_x, min_y),
        "e":  (max_x, centroid_y),
        "se": (max_x, max_y),
        "s":  (centroid_x, max_y),
        "sw": (min_x, max_y),
        "w":  (min_x, centroid_y),
        "nw": (min_x, min_y),
    }
    bias_target_x, bias_target_y = _bias_targets.get(edge_bias, (centroid_x, centroid_y))
    # Bias weight controls how strongly packing favors the biased direction
    # Scale relative to polygon size so it works for any shape
    bias_weight = 0.0 if edge_bias == "center" else 2.0

    # Use 1mm grid steps for accuracy (worth the extra time for scrap efficiency)
    step = 1

    # Place fixed pads via dispatch helpers (numpy vectorized when available,
    # falls back to the bit-identical Python reference otherwise).
    for pad_size, dia in discs:
        r = dia / 2
        if pad_size >= size_threshold:
            best_pos = _find_best_polygon_large(
                r, placed, polygon,
                min_x, max_x, min_y, max_y,
                centroid_x, centroid_y,
                bias_target_x, bias_target_y, bias_weight,
                spacing_mm, step)
        else:
            best_pos = _find_best_polygon_small(
                r, placed, polygon,
                min_x, max_x, min_y, max_y,
                bias_target_x, bias_target_y, bias_weight,
                spacing_mm, step)

        if best_pos:
            placed.append((pad_size, best_pos[0], best_pos[1], r))
            fixed_placed += 1

    # Fill remaining space with max pad (if any) — uses the large-disc scan.
    if max_pads:
        max_pad = max_pads[0]
        max_size = max_pad['size']
        max_dia = get_disc_diameter(max_size, material, settings)
        max_r = max_dia / 2

        while True:
            best_pos = _find_best_polygon_large(
                max_r, placed, polygon,
                min_x, max_x, min_y, max_y,
                centroid_x, centroid_y,
                bias_target_x, bias_target_y, bias_weight,
                spacing_mm, step)
            if best_pos:
                placed.append((max_size, best_pos[0], best_pos[1], max_r))
            else:
                break  # No more room for max pads

    # Drop the seeds — they were space reservations, not results.
    return placed[n_pre:], fixed_placed, fixed_total


# ==========================================
# LABELED ZONES
# ==========================================
# Small pads are hard to tell apart once they're off the laser: a 7.0 and a
# 7.5 disc look identical, and the per-disc number is either dropped by the
# font gate or unreadable (buried in the darts on leather, too small on
# card/felt). Leather can't be marked in the middle at all — that's the
# sealing surface — so the only place a usable label can go is the waste.
#
# A zone is a bordered rectangle holding every disc of one pad size in a
# grid, with the size engraved along its top edge. Zones are shelf-packed
# into a band along the bottom of the sheet; everything outside the zone
# size range nests normally in the rectangle above, at full density.
#
# Rectangles beat circles about 2:1 on fill for the sizes this targets
# (53-69% vs 28-36% measured on 7-12.5mm pads), which is why the zone is a
# grid and not a cluster. A grid is also countable, which is the point.
#
# The band deliberately avoids needing obstacle support in the scan paths:
# the leftover region stays a plain rectangle, so _nest_discs handles it
# unchanged and the parity-pinned scan functions are untouched.

ZONE_SHEET_MARGIN_MM = 2.0   # gap from sheet edge to the zone band

# The gap BETWEEN group boxes is settings["zone_group_gap_mm"], shared by
# both sheet types — see _group_metrics(). It used to be a rect-only
# constant here (2.0) and a separate polygon-only setting (6.0), so the
# same job produced differently-spaced boxes depending on sheet type.


def zone_label_text(pad_size):
    """Label for a zone of the given pad size. Digits and '.' only —
    STROKE_FONT/FILLED_FONT in gcode_engine carry no 'x', so a count
    suffix would need a new glyph in both fonts."""
    return f"{pad_size:.1f}".rstrip('0').rstrip('.')


def _zone_text_width_mm(text, font_size_mm):
    """Estimate engraved text width. Mirrors the per-disc auto-fit
    convention in _render_svg_discs so the two agree."""
    w = sum(0.3 if c == '.' else 0.6 for c in text)
    if len(text) > 1:
        w += 0.1 * (len(text) - 1)
    return w * font_size_mm


ZONE_GRID_SEARCH_STEP_MM = 2.0  # scan step when placing a grid in a polygon


def zone_grid_candidates(qty):
    """(cols, rows) options for qty discs, most block-like first.

    A grid is what makes a zone countable, which is the whole point — six
    pads should read as 3x2 and nine as 3x3, not as a long row.

    Scored as ``aspect + empty_slots``: squareness matters, but a grid
    with holes in it doesn't read as a block, so a gap costs about as much
    as one step of elongation. That lands 6 on 3x2, 9 on 3x3 and 8 on 4x2
    (exact) rather than 3x3-with-a-hole, while still giving a prime like 7
    a 4x2 with one gap instead of a row of seven. Ties break toward fewer
    holes, then wider-than-tall (a row-major block reads more naturally
    than its transpose).

    Callers try these in order so a compact block that won't fit the
    material can fall back to a flatter one rather than failing outright.
    """
    out = []
    for cols in range(1, max(1, qty) + 1):
        rows = math.ceil(qty / cols)
        aspect = max(cols, rows) / min(cols, rows)
        holes = cols * rows - qty
        out.append((round(aspect + holes, 6), holes,
                    0 if cols >= rows else 1, cols, rows))
    out.sort()
    # Drop duplicates that arise when several cols give the same shape.
    seen, shapes = set(), []
    for _a, _e, _t, cols, rows in out:
        if (cols, rows) not in seen:
            seen.add((cols, rows))
            shapes.append((cols, rows))
    return shapes


def _grid_positions(cols, rows, qty, disc_d, gutter_mm, left, top):
    """Disc centers for a cols x rows block whose bounding box starts at
    (left, top). Row-major, so a partial last row fills left to right."""
    out = []
    for row in range(rows):
        for col in range(cols):
            if len(out) >= qty:
                return out
            out.append((left + disc_d / 2 + col * (disc_d + gutter_mm),
                        top + disc_d / 2 + row * (disc_d + gutter_mm)))
    return out


def _zone_box(qty, disc_d, gutter_mm, border_mm, font_mm, label_text,
              shape=None):
    """Full zone geometry for qty equal discs: (cols, rows, w, h, inner_w).

    The grid shape comes from ``zone_grid_candidates`` — the single source
    of truth for both sheet types — so six pads read as 3x2 whether they
    land on a rectangular sheet or a traced scrap. This used to score
    zone area independently here, which quietly disagreed with the polygon
    path (6 as 2x3, 8 as 2x4, and a prime like 7 as a 1x7 column).

    ``shape`` forces a specific (cols, rows) so a caller can walk the
    candidate list when the preferred block won't fit the material.
    """
    cols, rows = shape if shape else zone_grid_candidates(qty)[0]
    text_w = _zone_text_width_mm(label_text, font_mm)
    inner_w = cols * disc_d + (cols - 1) * gutter_mm
    inner_h = rows * disc_d + (rows - 1) * gutter_mm
    w = max(inner_w, text_w) + 2 * border_mm
    h = inner_h + font_mm + 2 * border_mm
    return cols, rows, w, h, inner_w


def _group_metrics(settings):
    """The four numbers that define group box geometry, read in ONE place.

    Both packers (rectangular shelf-pack and polygon first-fit) must draw
    the same box for the same job, so neither reads these keys directly.
    They previously did, and disagreed: the border was 1.0 on rectangular
    sheets and 1.5 on traced polygons, and the inter-box gap was 2.0 vs
    6.0 — the same divergence class as the grid-shape rule unified in the
    2026-08-11 audit. Returns (gutter, border, font, group_gap).
    """
    return (float(settings.get("zone_gutter_mm", 1.0)),
            float(settings.get("zone_border_mm", 1.5)),
            float(settings.get("zone_label_font_mm", 2.5)),
            float(settings.get("zone_group_gap_mm", 1.0)))


def plan_zone_specs(pads, material, settings):
    """Split pads into zoned groups and free pads.

    Returns (zone_specs, free_pads). Each spec is a dict describing one
    zone's geometry; nothing is positioned yet. Pads outside the size
    range — and 'max'-quantity pads, which have no fixed count to grid —
    pass through untouched as free pads.
    """
    if not settings.get("zone_labels_enabled", False):
        return [], list(pads)

    lo = float(settings.get("zone_label_min_size", 7.0))
    hi = float(settings.get("zone_label_max_size", 12.5))
    gutter, border, font, _gap = _group_metrics(settings)

    specs, free = [], []
    for pad in pads:
        size, qty = pad['size'], pad['qty']
        if qty == 'max' or not (lo <= size <= hi) or qty < 1:
            free.append(pad)
            continue

        disc_d = get_disc_diameter(size, material, settings)
        text = zone_label_text(size)
        cols, rows, w, h, inner_w = _zone_box(qty, disc_d, gutter, border,
                                              font, text)

        specs.append({
            'size': size, 'qty': qty, 'disc_d': disc_d,
            'cols': cols, 'rows': rows,
            'w': w, 'h': h,
            'inner_w': inner_w, 'label': text,
            'font': font, 'border': border, 'gutter': gutter,
        })

    # Widest first: shelf packing wastes less when tall rows are built first.
    specs.sort(key=lambda s: (-s['h'], -s['w']))
    return specs, free


def _shelf_pack_zones(specs, width_mm, height_mm, group_gap=None):
    """Shelf-pack zone rectangles into a band at the BOTTOM of the sheet
    (SVG coords, so high Y). Returns (placed_zones, band_height, dropped).

    `group_gap` is the space between neighbouring boxes; callers pass the
    value from _group_metrics so this path and the polygon path space
    their boxes identically.

    A zone wider than the sheet is retried with flatter grid shapes before
    being given up on — same degrade-don't-refuse behaviour the polygon
    path uses. Whatever still can't be placed comes back in `dropped`; the
    caller must NOT quietly nest those pads loose (see nest_with_zones).
    """
    if not specs:
        return [], 0.0, []

    if group_gap is None:
        group_gap = 1.0
    usable_w = width_mm - 2 * ZONE_SHEET_MARGIN_MM
    shelves = []          # list of [height, [(spec, x)], used_w]
    dropped = []

    for spec in specs:
        if spec['w'] > usable_w:
            # Preferred block is too wide — walk to a narrower shape.
            for shape in zone_grid_candidates(spec['qty'])[1:]:
                cols, rows, w, h, inner_w = _zone_box(
                    spec['qty'], spec['disc_d'], spec['gutter'],
                    spec['border'], spec['font'], spec['label'], shape=shape)
                if w <= usable_w:
                    spec = dict(spec, cols=cols, rows=rows, w=w, h=h,
                                inner_w=inner_w)
                    break
            else:
                dropped.append(spec)
                continue
        for shelf in shelves:
            need = shelf[2] + group_gap + spec['w']
            if need <= usable_w:
                shelf[1].append((spec, ZONE_SHEET_MARGIN_MM + shelf[2] + group_gap))
                shelf[2] = need
                shelf[0] = max(shelf[0], spec['h'])
                break
        else:
            shelves.append([spec['h'], [(spec, ZONE_SHEET_MARGIN_MM)], spec['w']])

    # Drop whole shelves that would overflow the sheet height. Keep the
    # sheet usable rather than refusing to generate anything.
    band_h = 0.0
    kept = []
    for shelf in shelves:
        need = band_h + shelf[0] + group_gap
        if need + ZONE_SHEET_MARGIN_MM > height_mm:
            dropped.extend(s for s, _ in shelf[1])
            continue
        kept.append((shelf, band_h))
        band_h = need

    if not kept:
        return [], 0.0, dropped

    band_h += ZONE_SHEET_MARGIN_MM
    band_top = height_mm - band_h

    placed_zones = []
    for shelf, offset in kept:
        for spec, x in shelf[1]:
            placed_zones.append(dict(spec, shape='rect', x=x,
                                     y=band_top + offset + ZONE_SHEET_MARGIN_MM))

    return placed_zones, band_h, dropped


def zone_disc_positions(zone):
    """Disc centers for one placed zone, left-to-right then top-to-bottom.

    The label occupies the top strip inside the border, so the grid starts
    below it.
    """
    d = zone['disc_d']
    gutter = zone['gutter']
    border = zone['border']
    # Center the grid horizontally — the zone may be wider than the grid
    # when the label forced it wider.
    x0 = zone['x'] + (zone['w'] - zone['inner_w']) / 2 + d / 2
    y0 = zone['y'] + border + zone['font'] + d / 2

    out = []
    placed = 0
    for row in range(zone['rows']):
        for col in range(zone['cols']):
            if placed >= zone['qty']:
                return out
            out.append((x0 + col * (d + gutter), y0 + row * (d + gutter)))
            placed += 1
    return out


def _clip_polygon_y(polygon, y0, y1):
    """Sutherland-Hodgman clip of a polygon to the horizontal strip y0..y1.

    Returns [] when nothing survives. Handles concave outlines, which is
    the normal case for a traced scrap.
    """
    def _half(pts, keep, y_line):
        out = []
        n = len(pts)
        for i in range(n):
            ax, ay = pts[i]
            bx, by = pts[(i + 1) % n]
            keep_a, keep_b = keep(ay), keep(by)
            if keep_a:
                out.append((ax, ay))
            if keep_a != keep_b and by != ay:
                t = (y_line - ay) / (by - ay)
                out.append((ax + t * (bx - ax), y_line))
        return out

    pts = _half(list(polygon), lambda y: y >= y0, y0)
    if len(pts) < 3:
        return []
    pts = _half(pts, lambda y: y <= y1, y1)
    return pts if len(pts) >= 3 else []


def _polygon_bbox(polygon):
    xs = [p[0] for p in polygon]
    ys = [p[1] for p in polygon]
    return min(xs), min(ys), max(xs), max(ys)


def _rect_fits_in_polygon(x0, y0, x1, y1, polygon, clearance_mm):
    """Is the whole axis-aligned rectangle inside the polygon?

    Corners plus samples along each edge, so a concave notch biting into
    the middle of an edge is caught. Used to keep a group's engraved
    boundary on material rather than off the scrap edge.
    """
    steps = 8
    pts = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
    for i in range(1, steps):
        t = i / steps
        pts += [(x0 + (x1 - x0) * t, y0), (x0 + (x1 - x0) * t, y1),
                (x0, y0 + (y1 - y0) * t), (x1, y0 + (y1 - y0) * t)]
    for px, py in pts:
        if not _point_in_polygon(px, py, polygon):
            return False
        if clearance_mm > 0:
            n = len(polygon)
            for i in range(n):
                ax, ay = polygon[i]
                bx, by = polygon[(i + 1) % n]
                if _distance_point_to_segment(px, py, ax, ay, bx, by) < clearance_mm:
                    return False
    return True


def _cover_rect_with_circles(x0, y0, x1, y1, target_r=12.0):
    """Circles that fully cover a rectangle, as (tag, cx, cy, r) tuples.

    Used to reserve a placed group's footprint when nesting the leftover
    pads: the nester only collision-checks circles, so a rectangle has to
    be expressed as circles to keep loose pads out of a labeled group's
    box. Seeding the discs alone isn't enough — a pad would happily land
    in a gap inside someone else's group.

    The grid is sized so each circle covers its cell's half-diagonal,
    which guarantees coverage and overhangs the rectangle by a couple of
    millimetres. That overhang is harmless: it just keeps loose pads from
    crowding the engraved boundary.
    """
    w = max(x1 - x0, 1e-6)
    h = max(y1 - y0, 1e-6)
    step = max(target_r, 1e-6) * math.sqrt(2)
    nx = max(1, int(math.ceil(w / step)))
    ny = max(1, int(math.ceil(h / step)))
    cw, ch = w / nx, h / ny
    r = 0.5 * math.hypot(cw, ch)
    out = []
    for j in range(ny):
        for i in range(nx):
            out.append(("_zone_reserved",
                        x0 + (i + 0.5) * cw,
                        y0 + (j + 0.5) * ch,
                        r))
    return out


def _zone_scan_order(bias, min_x, min_y, max_x, max_y, box_w, box_h, step,
                     centre_x, centre_y):
    """Where a group's box is tried in a traced outline, first to last, as
    (x0, y0) of the box's top-left corner: the Edge Bias decides, so the
    labeled groups start where the loose pads start.

    Until 2026-11-11 the scan was always rows from the top, left to right,
    whatever the bias, so with "sw" the groups sat top-left and the pads
    bottom-left, and with the default "center" the pads clustered in the
    middle away from a group in the corner (Matt, on the User Guide's
    figure: "it looks like the zone got nested with a top left bias and
    the other pads nested with another type of bias").

    - "n" is that old scan exactly; "s" is rows from the bottom; "w" and
      "e" are columns from that side.
    - A corner is nearest-to-the-corner first, the grid anchored on the
      corner so a box can sit flush in it.
    - "center" (and anything unknown) is the box's centre nearest the
      outline's centroid first, the centroid the pad nester uses.

    Ties keep the row order from the bias side, so the result is the same
    on every run.
    """
    nx = int(math.floor((max_x - min_x - box_w + 1e-9) / step)) + 1
    ny = int(math.floor((max_y - min_y - box_h + 1e-9) / step)) + 1
    if nx < 1 or ny < 1:
        return []
    if bias in ("e", "ne", "se"):
        xs = [max_x - box_w - i * step for i in range(nx)]
    else:
        xs = [min_x + i * step for i in range(nx)]
    if bias in ("s", "se", "sw"):
        ys = [max_y - box_h - j * step for j in range(ny)]
    else:
        ys = [min_y + j * step for j in range(ny)]
    if bias in ("w", "e"):
        return [(x, y) for x in xs for y in ys]
    spots = [(x, y) for y in ys for x in xs]
    if bias in ("n", "s"):
        return spots
    if bias in ("nw", "ne", "sw", "se"):
        corner_x, corner_y = xs[0], ys[0]
        spots.sort(key=lambda q: (q[0] - corner_x) ** 2 + (q[1] - corner_y) ** 2)
    else:
        half_w, half_h = box_w / 2, box_h / 2
        spots.sort(key=lambda q: (q[0] + half_w - centre_x) ** 2 + (q[1] + half_h - centre_y) ** 2)
    return spots


def _nest_polygon_groups(pads, material, settings, polygon, spacing_mm):
    """Nest labeled GROUPS into a traced outline.

    Each zoned size becomes one group: a compact grid of its pads with a
    rectangle drawn round it and the size engraved on it. The groups are
    then nested into the scrap as units — first-fit, scanning from the
    Edge Bias side (_zone_scan_order) — so they tuck in wherever they fit
    rather than each claiming a full-width horizontal band.

    This replaced a one-band-per-size layout that stacked full-width
    strips down the scrap. Stacking was ruinous once the pads were
    gridded: grids stack rows, so two of them ate a 146mm scrap whole and
    the remaining sizes had nowhere to go (15 of 25 pads placed on a real
    piece). Packed as units the same four groups occupy 207 x 54mm and
    all 25 pads fit.

    Nothing here touches the parity-pinned scan functions: groups are
    positioned by this first-fit scan, and whatever is left over for
    unzoned sizes is handed to the normal nester as a plain clipped
    region.

    Returns (placed, zones).
    """
    specs, free_pads = plan_zone_specs(pads, material, settings)
    if not specs:
        placed, _, _ = _nest_discs(pads, material, 0, 0, settings,
                                   spacing_mm, polygon)
        return placed, []

    _gutter, border, font, group_gap = _group_metrics(settings)
    # Box geometry uses `border` (shared with the rectangular path);
    # `edge_margin` is a different job — extra room when testing this
    # group's discs against the traced outline.
    edge_margin = float(settings.get("zone_edge_margin_mm", 1.5))
    label_h = font + border
    clearance = spacing_mm + edge_margin
    min_x, min_y, max_x, max_y = _polygon_bbox(polygon)
    step = ZONE_GRID_SEARCH_STEP_MM
    bias = nest_edge_bias(material, settings)
    # The centroid the pad nester biases "center" toward (_nest_discs_polygon).
    centre_x = sum(pt[0] for pt in polygon) / len(polygon)
    centre_y = sum(pt[1] for pt in polygon) / len(polygon)

    # Biggest first: the roomy parts of a scrap get claimed before the
    # small groups fill in around them.
    specs.sort(key=lambda s: -(s['disc_d'] * max(1, s['qty'])))

    placed = []
    zones = []
    taken = []          # placed group rects, for overlap rejection

    for spec in specs:
        disc_d = spec['disc_d']
        qty = spec['qty']
        gutter = spec['gutter']
        spot = None

        for cols, rows in zone_grid_candidates(qty):
            grid_w = cols * disc_d + (cols - 1) * gutter
            grid_h = rows * disc_d + (rows - 1) * gutter
            box_w = max(grid_w, _zone_text_width_mm(spec['label'], font)) + 2 * border
            box_h = grid_h + label_h + border
            if box_w > (max_x - min_x) or box_h > (max_y - min_y):
                continue

            for x0, y0 in _zone_scan_order(bias, min_x, min_y, max_x, max_y,
                                           box_w, box_h, step, centre_x, centre_y):
                # Cheap rejections first: the disc test is the
                # expensive one and rarely needs to run.
                if any(not (x0 + box_w + group_gap <= t[0]
                            or t[2] + group_gap <= x0
                            or y0 + box_h + group_gap <= t[1]
                            or t[3] + group_gap <= y0)
                       for t in taken):
                    continue
                if not _rect_fits_in_polygon(x0, y0, x0 + box_w,
                                             y0 + box_h, polygon,
                                             spacing_mm):
                    continue
                gx = x0 + (box_w - grid_w) / 2
                gy = y0 + label_h
                pts = _grid_positions(cols, rows, qty, disc_d, gutter,
                                      gx, gy)
                if all(_circle_fits_in_polygon(px, py, disc_d / 2,
                                               polygon, clearance)
                       for px, py in pts):
                    spot = (pts, cols, rows, x0, y0, box_w, box_h)
                    break
            if spot is not None:
                break

        if spot is None:
            # Not nested loose (see nest_with_zones); the shortfall
            # surfaces through the wanted/got counting there.
            continue

        pts, cols, rows, bx, by, bw, bh = spot
        taken.append((bx, by, bx + bw, by + bh))
        placed.extend((spec['size'], px, py, disc_d / 2) for px, py in pts)
        zones.append({
            'shape': 'rect',
            'label': spec['label'],
            'size': spec['size'],
            'qty': qty,
            'font': font,
            'border': border,
            'gutter': gutter,
            'disc_d': disc_d,
            'cols': cols, 'rows': rows,
            'inner_w': cols * disc_d + (cols - 1) * gutter,
            'x': bx, 'y': by, 'w': bw, 'h': bh,
        })

    # Unzoned sizes fill whatever the groups left — anywhere in the
    # scrap, not just below them. Groups nest in 2D, so restricting the
    # leftovers to the strip under the lowest group (which is what this
    # did while the layout was stacked full-width bands) stranded most of
    # the piece: an "x max" fill placed nothing at all above the groups.
    # Reserving each group's footprint as cover circles lets the normal
    # nester use the whole outline while keeping loose pads out of the
    # labeled boxes.
    #
    # Zoned sizes that couldn't get a group are NOT nested here — see
    # nest_with_zones.
    if free_pads:
        reserved = []
        for tx0, ty0, tx1, ty1 in taken:
            reserved.extend(_cover_rect_with_circles(tx0, ty0, tx1, ty1))
        rest, _, _ = _nest_discs(free_pads, material, 0, 0, settings,
                                 spacing_mm, polygon, preplaced=reserved)
        placed.extend(rest)

    return placed, zones


def nest_with_zones(pads, material, width_mm, height_mm, settings,
                    spacing_mm=1.0, polygon=None):
    """Nest with labeled zones when enabled, else fall back to _nest_discs.

    Returns (placed, zones, fixed_placed, fixed_total) where `placed` keeps
    the plain (pad_size, cx, cy, r) shape every other caller expects, and
    `zones` is a parallel list of positioned zone dicts for the renderers.

    Two layouts, chosen by sheet shape:
      - rectangular sheet: grid blocks shelf-packed into a band along the
        bottom, or along the top for a north Edge Bias (n, nw, ne), filled
        from the left, or from the right for an east one (e, ne, se). A
        band keeps the leftover region a plain rectangle.
      - traced polygon: grid blocks first-fit into the outline as units,
        scanning from the Edge Bias side (_zone_scan_order).

    Both emit identical shape='rect' zone dicts and take their box
    geometry from _group_metrics, so the same job draws the same boxes
    either way.

    Scrap mode passes zones=[] from the caller — a scrap only takes part of
    a size's count, so a group would have to be re-sized per piece.
    """
    # Adhesive rings never group: a ring's number travels with the ring
    # (in its hole or just under it), and a zone's border and label are an
    # engraving layer, which this material doesn't have.
    #
    # Tooling's die inserts never group either. Labeled Zones is a Pad
    # Maker setting, and the die generators nest plainly (_nest_discs), but
    # the die FIT CHECK comes through here (can_all_pads_fit) with the
    # shared settings: with zones switched on for pads it grouped the 7 to
    # 12.5 mm die sizes, which are 50 mm rings, and refused jobs that fit
    # (nine dies 7 to 11 on 160 x 160 mm: refused, where the nest places
    # all nine).
    if material in ZONE_FREE_MATERIALS or not settings.get("zone_labels_enabled", False):
        placed, fp, ft = _nest_discs(pads, material, width_mm, height_mm,
                                     settings, spacing_mm, polygon)
        return placed, [], fp, ft

    if polygon:
        placed, zones = _nest_polygon_groups(pads, material, settings,
                                             polygon, spacing_mm)
        wanted = {}
        for pad in pads:
            if pad['qty'] != 'max':
                wanted[pad['size']] = wanted.get(pad['size'], 0) + pad['qty']
        got = {}
        for size, _cx, _cy, _r in placed:
            got[size] = got.get(size, 0) + 1
        fixed_total = sum(wanted.values())
        fixed_placed = sum(min(got.get(sz, 0), n) for sz, n in wanted.items())
        return placed, zones, fixed_placed, fixed_total

    specs, free_pads = plan_zone_specs(pads, material, settings)
    zones, band_h, dropped = _shelf_pack_zones(
        specs, width_mm, height_mm, group_gap=_group_metrics(settings)[3])

    # A zoned size that couldn't get a group is NOT nested loose — same
    # rule as the polygon path. Cutting it anyway drops an unlabeled pile
    # of small discs beside the labeled ones (the exact confusion zones
    # exist to prevent) while the caller sees a full count and reports
    # success. Counting it in fixed_total but not fixed_placed makes
    # can_all_pads_fit() surface the shortfall instead.
    dropped_qty = sum(spec['qty'] for spec in dropped)

    # The band follows the Edge Bias (2026-11-11): _shelf_pack_zones builds
    # it along the bottom from the left; a north bias mirrors it to the top
    # and an east bias to the right, so the groups sit on the side the
    # loose pads start from. "center", "w" and "s" keep the layout it
    # always had.
    bias = nest_edge_bias(material, settings)
    band_on_top = bias in ("n", "nw", "ne")
    if band_on_top:
        zones = [dict(z, y=height_mm - z['y'] - z['h']) for z in zones]
    if bias in ("e", "ne", "se"):
        zones = [dict(z, x=width_mm - z['x'] - z['w']) for z in zones]

    placed = []
    zoned_total = 0
    for zone in zones:
        r = zone['disc_d'] / 2
        for cx, cy in zone_disc_positions(zone):
            placed.append((zone['size'], cx, cy, r))
        zoned_total += zone['qty']

    # Free pads nest in the rectangle the band leaves: as it stands with
    # the band at the bottom, moved down by the band's height with the
    # band on top. The nester only ever sees the smaller rectangle.
    free_h = height_mm - band_h
    if free_pads and free_h > 0:
        free_placed, fp, ft = _nest_discs(free_pads, material, width_mm,
                                          free_h, settings, spacing_mm)
        if band_on_top:
            free_placed = [(sz, cx, cy + band_h, r) for sz, cx, cy, r in free_placed]
        placed.extend(free_placed)
    else:
        # No room above the band (it can consume the sheet exactly).
        # Nothing free is placed, but the fixed quantities still count
        # toward the total so can_all_pads_fit surfaces the shortfall
        # instead of the pads silently vanishing from both tallies.
        fp = 0
        ft = sum(p['qty'] for p in free_pads if p['qty'] != 'max')

    return placed, zones, fp + zoned_total, ft + zoned_total + dropped_qty


def can_all_pads_fit(pads, material, width_mm, height_mm, settings, polygon=None):
    _placed, _zones, fixed_placed, fixed_total = nest_with_zones(
        pads, material, width_mm, height_mm, settings, polygon=polygon)
    # Check if all fixed-quantity pads fit (max pads are flexible by definition)
    return fixed_placed == fixed_total


# ==========================================
# XTOOL STUDIO MODE
# ==========================================
#
# With settings["xtool_mode"] on, every SVG is written the way xTool Studio
# needs it (measured in xTool Studio 1.12.9; docs/decisions/xtool-studio.md):
#
#   - plain numbers, no "mm" inside the drawing: with them it reads the
#     shapes 3.78 times too big;
#   - each part in one <g>, so one Ungroup after the import leaves every pad
#     as one piece that Smart nesting moves whole;
#   - what is engraved is a solid shape and what is cut is a line, because it
#     sets solid shapes to Engrave and lines to Score or Cut. Its other nesting
#     setting (Auto-Ungroup) breaks the groups up and keeps only what lies
#     wholly inside an outline, so a number must not touch its cut line.
#
# Off, every file is byte for byte what it was.

SVG_DIGIT_HEIGHT = 0.7          # a <text>'s digits stand this much of its font size
XTOOL_LINE_MM = 0.2             # width of an engraved line drawn as a solid shape
XTOOL_ROUND_CLEARANCE_MM = 0.5  # number to a round cut line, as the G-code engine keeps
XTOOL_DART_CLEARANCE_MM = 0.2   # number to a dart's cut line


def xtool_mode(settings):
    """True when SVGs are to be written for xTool Studio."""
    return bool(settings.get("xtool_mode", False))


def _svg_part(dwg, into, settings):
    """Where one part's shapes go: a group of its own in xTool mode, else
    straight into `into` (the drawing), as always."""
    return into.add(dwg.g()) if xtool_mode(settings) else into


def _solid_path(dwg, contours, color):
    """Closed contours, in drawing coordinates, as one filled shape."""
    d = " ".join("M" + " L".join(f"{x:.4f},{y:.4f}" for x, y in c) + " Z" for c in contours if len(c) > 2)
    return dwg.path(d=d, fill=color, fill_rule='evenodd', stroke='none')


def _solid_line(dwg, points, color, width=XTOOL_LINE_MM):
    """An open line of points as a filled band."""
    left, right = [], []
    for i, (x, y) in enumerate(points):
        (ax, ay), (bx, by) = points[max(i - 1, 0)], points[min(i + 1, len(points) - 1)]
        length = math.hypot(bx - ax, by - ay) or 1.0
        nx, ny = -(by - ay) / length * width / 2, (bx - ax) / length * width / 2
        left.append((x + nx, y + ny))
        right.append((x - nx, y - ny))
    return _solid_path(dwg, [left + right[::-1]], color)


def _solid_circle_line(dwg, cx, cy, r, color, width=XTOOL_LINE_MM):
    """A circle's line as a filled band."""
    def ring(radius):
        n = 180
        return [(cx + radius * math.cos(2 * math.pi * i / n), cy + radius * math.sin(2 * math.pi * i / n))
                for i in range(n)]
    return _solid_path(dwg, [ring(r + width / 2), ring(r - width / 2)], color)


def _solid_number(text, font_size, cx, center_y):
    """A text's outlines in drawing coordinates (Y-down), its digits as tall
    as the <text> of that font size, or None when the font lacks a character."""
    from gcode_engine import FILLED_FONT, filled_text_contours
    if not text or any(ch not in FILLED_FONT for ch in text):
        return None
    return [[(x, 2 * center_y - y) for x, y in contour]
            for contour in filled_text_contours(text, font_size * SVG_DIGIT_HEIGHT, cx, center_y)]


def _svg_text(dwg, part, text, cx, center_y, font_size, color, settings, compatibility_mode, **extra):
    """Add a text centered on (cx, center_y): a <text>, or in xTool mode the
    same digits as a solid shape."""
    if xtool_mode(settings):
        contours = _solid_number(text, font_size, cx, center_y)
        if contours is not None:
            part.add(_solid_path(dwg, contours, color))
            return
    baseline = center_y + font_size * 0.35
    if compatibility_mode:
        part.add(dwg.text(text, insert=(cx, baseline), text_anchor="middle",
                          font_size=font_size, fill=color, **extra))
    else:
        part.add(dwg.text(text, insert=(f"{cx}mm", f"{baseline}mm"), text_anchor="middle",
                          font_size=f"{font_size}mm", fill=color, **extra))


def _dense(contours, step=0.15):
    """The contours' points with none further apart than `step`."""
    out = []
    for c in contours:
        for (ax, ay), (bx, by) in zip(c, c[1:] + c[:1]):
            n = max(1, math.ceil(math.hypot(bx - ax, by - ay) / step))
            out.extend((ax + (bx - ax) * i / n, ay + (by - ay) * i / n) for i in range(n))
    return out


def xtool_pad_number(text, font_size, offset_y, edge_at, clearance):
    """A pad's number as solid contours around the disc's own center (Y-down),
    clear of its cut line all round.

    `offset_y` is where the settings put the number's middle (negative = up);
    `edge_at(angle)` is the cut line's radius that way. The number stays put
    when it is clear, else moves toward the center by as little as clears it,
    and shrinks only when it does not fit in the middle either."""
    contours = _solid_number(text, font_size, 0.0, 0.0)
    if contours is None:
        return None
    pts = _dense(contours)

    def clear(dy, scale=1.0):
        return all(math.hypot(x * scale, y * scale + dy)
                   <= edge_at(math.atan2(y * scale + dy, x * scale)) - clearance for x, y in pts)

    dy, scale = offset_y, 1.0
    step = math.copysign(0.05, -offset_y) if offset_y else 0.0
    while step and not clear(dy):
        dy += step
        if dy * offset_y <= 0:
            dy = 0.0
            break
    while not clear(dy, scale) and scale > 0.1:
        scale *= 0.95
    return [[(x * scale, y * scale + dy) for x, y in c] for c in contours]


def _render_svg_discs(dwg, placed, material, hole_dia_preset, settings, compatibility_mode, stroke_w, into=None):
    """Render placed discs (outlines, holes, engravings) into an SVG drawing
    (`into`: the group to draw in, when it is not the drawing itself)."""
    into = dwg if into is None else into
    if material == ADHESIVE_RING:
        # Its own renderer: none of the hole / dart / label-placement /
        # auto-fit / locator logic below applies to a ring of tape.
        _render_svg_adhesive_rings(dwg, placed, settings, compatibility_mode, stroke_w)
        return

    layer_colors = settings.get("layer_colors", DEFAULT_SETTINGS["layer_colors"])
    solid_numbers = {}      # xTool mode: one number shape per pad size and radius

    for pad_size, cx, cy, r in placed:
        part = _svg_part(dwg, into, settings)
        sizing = get_sizing_for_size(pad_size, settings)
        eng_cfg = get_engraving_settings_for_size(pad_size, settings)
        plc_cfg = get_engraving_placement_for_size(pad_size, settings)
        dart_cfg = get_dart_settings_for_size(pad_size, settings) if material == 'leather' else None
        is_dart_pad = dart_cfg is not None
        # The edge the "out" placement measures from: the cut edge, or the
        # dart valley on a darted disc when darted_out_from_valley is on.
        label_edge_r = r
        from_valley = False

        if is_dart_pad:
            # --- STAR LOGIC ---
            inner_r = dart_valley_radius(pad_size, r, sizing, dart_cfg, settings)
            if settings.get("darted_out_from_valley", False):
                label_edge_r = inner_r
                from_valley = True
            outer_r = r

            circumference = 2 * math.pi * inner_r
            freq_mult = dart_cfg.get("frequency_multiplier", 1.0)
            num_points = int((circumference / 3.5) * freq_mult)
            if num_points < 12:
                num_points = 12
            if num_points % 2 != 0:
                num_points += 1

            shape_factor = dart_cfg.get("shape_factor", 0.5)
            path_d = calculate_star_path(cx, cy, outer_r, inner_r, num_points=num_points,
                                         shape_factor=shape_factor, tip_angle=DART_TIP_ANGLE)

            part.add(dwg.path(d=path_d, stroke=layer_colors[f'{material}_outline'], fill='none', stroke_width=stroke_w))
        else:
            # --- STANDARD CIRCLE LOGIC ---
            if compatibility_mode:
                part.add(dwg.circle(center=(cx, cy), r=r, stroke=layer_colors[f'{material}_outline'], fill='none', stroke_width=stroke_w))
            else:
                part.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{r}mm", stroke=layer_colors[f'{material}_outline'], fill='none', stroke_width=stroke_w))

        hole_dia = 0
        if should_have_center_hole(pad_size, hole_dia_preset, settings):
            hole_dia = hole_dia_preset

        if hole_dia > 0:
            if compatibility_mode:
                part.add(dwg.circle(center=(cx, cy), r=hole_dia / 2, stroke=layer_colors[f'{material}_center_hole'], fill='none', stroke_width=stroke_w))
            else:
                part.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{hole_dia / 2}mm", stroke=layer_colors[f'{material}_center_hole'], fill='none', stroke_width=stroke_w))

        # --- Leather locator marks (own layer) ---
        if material == 'leather':
            loc = locator_mark_geometry(pad_size, r, settings)
            if loc is not None:
                _render_svg_locator(dwg, cx, cy, loc, layer_colors.get('leather_locator', '#00E0E0'),
                                    compatibility_mode, stroke_w, part, xtool_mode(settings))

        font_size = eng_cfg.get("engraving_font_size", {}).get(material, 2.0)

        # --- Determine Engraving Settings (Standard vs Star) ---
        should_engrave = False

        if is_dart_pad:
            if dart_cfg.get("engraving_on", True):
                engraving_settings = plc_cfg.get("engraving_location", {}).get("darted_leather", {"mode": "from_outside", "value": 2.5})
                should_engrave = True
        else:
            if eng_cfg.get("engraving_on", True):
                engraving_settings = plc_cfg.get("engraving_location", {}).get(material, {"mode": "centered", "value": 0})
                should_engrave = True

        if should_engrave and (font_size >= r * 0.8):
            should_engrave = False

        if should_engrave:
            mode = engraving_settings['mode']
            value = engraving_settings['value']

            engraving_y = 0
            if mode == 'from_outside':
                # From the dart valley the value is the gap between the
                # valley and the near (top) edge of the number, so 0 means
                # touching the valley rather than half into the darts
                # (Matt, 2026-10-26). From the cut edge it stays the
                # distance to the middle of the number, as saved presets
                # expect.
                to_near_edge = font_size / 2 if from_valley else 0
                engraving_y = cy - (label_edge_r - value - to_near_edge)
            elif mode == 'from_inside':
                hole_r = hole_dia / 2 if hole_dia > 0 else 0
                engraving_y = cy - (hole_r + value)
            else:  # centered ("mid"): halfway between the hole edge and the cut edge
                # hole_dia is this disc's hole (0 when the pad gets none),
                # so a no-hole pad measures from its centre. Until
                # 2026-10-26 it measured from a phantom 1.75 mm hole radius.
                hole_r = hole_dia / 2 if hole_dia > 0 else 0
                offset_from_center = (r + hole_r) / 2
                engraving_y = cy - offset_from_center

            vertical_adjust = font_size * 0.35
            label_y = engraving_y + vertical_adjust
            text_content = f"{pad_size:.1f}".rstrip('0').rstrip('.')

            if xtool_mode(settings):
                key = (pad_size, r)
                if key not in solid_numbers:
                    if is_dart_pad:
                        def edge_at(angle, inner_r=inner_r, outer_r=outer_r, n=num_points, shape=shape_factor):
                            wave = _wave_value(dart_wave_raw(n, angle, DART_TIP_ANGLE), shape)
                            return (outer_r + inner_r) / 2 + (outer_r - inner_r) / 2 * wave
                        clearance = XTOOL_DART_CLEARANCE_MM
                    else:
                        def edge_at(angle, r=r):
                            return r
                        clearance = XTOOL_ROUND_CLEARANCE_MM
                    solid_numbers[key] = xtool_pad_number(text_content, font_size, engraving_y - cy,
                                                          edge_at, clearance)
                part.add(_solid_path(dwg, [[(cx + x, cy + y) for x, y in c] for c in solid_numbers[key]],
                                     layer_colors[f'{material}_engraving']))
                continue

            # Auto-fit: shift text toward center if it impinges on disc edge
            min_clearance = 0.5
            text_half_h = font_size / 2
            text_half_w = sum(0.3 if c == '.' else 0.6 for c in text_content)
            text_half_w += 0.1 * (len(text_content) - 1) if len(text_content) > 1 else 0
            text_half_w = text_half_w * font_size / 2

            # Check farthest corner of text bbox from disc center
            corners = [(cx - text_half_w, label_y - text_half_h),
                       (cx + text_half_w, label_y - text_half_h),
                       (cx - text_half_w, label_y + text_half_h),
                       (cx + text_half_w, label_y + text_half_h)]
            max_dist = max(math.sqrt((px - cx)**2 + (py - cy)**2) for px, py in corners)

            safe_radius = r - min_clearance
            if max_dist > safe_radius > 0:
                # Prefer shifting toward center over shrinking for readability
                centered_max_dist = math.sqrt(text_half_w**2 + text_half_h**2)
                if centered_max_dist <= safe_radius:
                    # Fits at full size — shift toward center just enough
                    max_offset = math.sqrt(safe_radius**2 - text_half_w**2) - text_half_h
                    dy = label_y - cy
                    if abs(dy) > max_offset:
                        label_y = cy + math.copysign(max_offset, dy)
                else:
                    # Too large even centered — center and scale as last resort
                    label_y = cy
                    scale = safe_radius / centered_max_dist
                    font_size *= scale

            if compatibility_mode:
                dwg.add(dwg.text(text_content,
                                 insert=(cx, label_y),
                                 text_anchor="middle",
                                 font_size=font_size,
                                 fill=layer_colors[f'{material}_engraving']))
            else:
                dwg.add(dwg.text(text_content,
                                 insert=(f"{cx}mm", f"{label_y}mm"),
                                 text_anchor="middle",
                                 font_size=f"{font_size}mm",
                                 fill=layer_colors[f'{material}_engraving']))


def _render_svg_adhesive_rings(dwg, placed, settings, compatibility_mode, stroke_w):
    """Draw adhesive rings: number, inner cut, outer cut, all on the ring's
    one layer color (the number is part of the cut layer; this material has
    no engraving settings).

    The radius in `placed` is the nesting footprint, which is larger than
    the ring whenever the number sits outside it, so the cut radius comes
    from adhesive_ring_geometry, never from `placed`. The number is emitted
    as polylines of the stroke font rather than a <text> element, so it
    arrives in LightBurn as single lines, the same points the G-code traces.
    """
    layer_colors = settings.get("layer_colors", DEFAULT_SETTINGS["layer_colors"])
    color = layer_colors.get('adhesive_ring_cut', DEFAULT_SETTINGS["layer_colors"]['adhesive_ring_cut'])

    def _u(v):
        return v if compatibility_mode else f"{v}mm"

    for pad_size, cx, cy, _footprint_r in placed:
        geom = adhesive_ring_geometry(pad_size, settings)
        if geom["outer_r"] <= 0:
            continue
        part = _svg_part(dwg, dwg, settings)
        # Raw numbers (no unit suffix) so svgwrite's Tiny 1.2 polyline
        # validator accepts them; the viewBox maps one unit to one mm.
        for stroke in adhesive_ring_number_strokes(geom, cx, cy):
            part.add(dwg.polyline(points=[(round(x, 4), round(y, 4)) for x, y in stroke],
                                  stroke=color, fill='none', stroke_width=stroke_w))
        if geom["inner_r"] > 0:
            part.add(dwg.circle(center=(_u(cx), _u(cy)), r=_u(geom["inner_r"]),
                                stroke=color, fill='none', stroke_width=stroke_w))
        part.add(dwg.circle(center=(_u(cx), _u(cy)), r=_u(geom["outer_r"]),
                            stroke=color, fill='none', stroke_width=stroke_w))


def _render_svg_locator(dwg, cx, cy, loc, color, compatibility_mode, stroke_w, part=None, solid=False):
    """Draw one disc's locator marks (from locator_mark_geometry) on their own
    layer, into `part` (the disc's group) when given. `solid` (xTool mode):
    as thin filled shapes, so they are engraved and never cut."""
    part = dwg if part is None else part

    def _u(v):
        return v if compatibility_mode else f"{v}mm"

    if solid:
        for radius in loc["circles"]:
            if loc["dashed"]:
                for arc in locator_circle_points(radius, True):
                    part.add(_solid_line(dwg, [(cx + x, cy + y) for x, y in arc], color))
            else:
                part.add(_solid_circle_line(dwg, cx, cy, radius, color))
        for (x0, y0), (x1, y1) in loc["segments"]:
            part.add(_solid_line(dwg, [(cx + x0, cy + y0), (cx + x1, cy + y1)], color))
        return

    for radius in loc["circles"]:
        if loc["dashed"]:
            for arc in locator_circle_points(radius, True):
                dwg.add(dwg.polyline(points=[(cx + x, cy + y) for x, y in arc],
                                     stroke=color, fill='none', stroke_width=stroke_w))
        else:
            dwg.add(dwg.circle(center=(_u(cx), _u(cy)), r=_u(radius),
                               stroke=color, fill='none', stroke_width=stroke_w))
    for (x0, y0), (x1, y1) in loc["segments"]:
        dwg.add(dwg.line(start=(_u(cx + x0), _u(cy + y0)), end=(_u(cx + x1), _u(cy + y1)),
                         stroke=color, stroke_width=stroke_w))


def _render_svg_pads(dwg, placed, zones, material, hole_dia_preset, settings, compatibility_mode, stroke_w):
    """Everything on a Pad Maker sheet: the discs, then the zones. In xTool
    mode each zone is one group with its own discs in it, so it stays a
    labeled block."""
    if not (zones and xtool_mode(settings)):
        _render_svg_discs(dwg, placed, material, hole_dia_preset, settings, compatibility_mode, stroke_w)
        _render_svg_zones(dwg, zones, material, settings, compatibility_mode, stroke_w)
        return

    loose = list(placed)
    for zone in zones:
        inside = [d for d in loose if zone['x'] < d[1] < zone['x'] + zone['w']
                  and zone['y'] < d[2] < zone['y'] + zone['h']]
        loose = [d for d in loose if d not in inside]
        block = _svg_part(dwg, dwg, settings)
        _render_svg_discs(dwg, inside, material, hole_dia_preset, settings, compatibility_mode, stroke_w, block)
        _render_svg_zones(dwg, [zone], material, settings, compatibility_mode, stroke_w, block)
    _render_svg_discs(dwg, loose, material, hole_dia_preset, settings, compatibility_mode, stroke_w)


def _render_svg_zones(dwg, zones, material, settings, compatibility_mode, stroke_w, into=None):
    """Draw zone borders and labels on the engraving layer.

    Border and label share the engraving color: the border is scored, not
    cut, so the sheet stays in one piece and no part can drop early.
    """
    if not zones:
        return

    into = dwg if into is None else into
    layer_colors = settings.get("layer_colors", DEFAULT_SETTINGS["layer_colors"])
    color = layer_colors[f'{material}_engraving']

    for zone in zones:
        font = zone['font']
        label_cx = zone['x'] + zone['w'] / 2
        label_cy = zone['y'] + zone['border'] + font / 2

        if xtool_mode(settings):
            def frame(m, zone=zone):
                x0, y0 = zone['x'] - m, zone['y'] - m
                x1, y1 = zone['x'] + zone['w'] + m, zone['y'] + zone['h'] + m
                return [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
            into.add(_solid_path(dwg, [frame(0.0), frame(-XTOOL_LINE_MM)], color))
        elif compatibility_mode:
            into.add(dwg.rect(insert=(zone['x'], zone['y']),
                              size=(zone['w'], zone['h']), stroke=color,
                              fill='none', stroke_width=stroke_w))
        else:
            into.add(dwg.rect(insert=(f"{zone['x']}mm", f"{zone['y']}mm"),
                              size=(f"{zone['w']}mm", f"{zone['h']}mm"), stroke=color,
                              fill='none', stroke_width=stroke_w))

        _svg_text(dwg, into, zone['label'], label_cx, label_cy, font, color, settings, compatibility_mode)


def _create_svg_drawing(filename, width_mm, height_mm, settings):
    """Create an SVG drawing with the correct settings. xTool mode always
    takes the unitless form (see XTOOL STUDIO MODE)."""
    compatibility_mode = bool(settings.get("compatibility_mode", False)) or xtool_mode(settings)
    if compatibility_mode:
        dwg = svgwrite.Drawing(filename, size=(f"{width_mm}mm", f"{height_mm}mm"), viewBox=f"0 0 {width_mm} {height_mm}")
        stroke_w = 0.1
    else:
        dwg = svgwrite.Drawing(filename, size=(f"{width_mm}mm", f"{height_mm}mm"), viewBox=f"0 0 {width_mm} {height_mm}", profile='tiny')
        stroke_w = '0.1mm'
    return dwg, compatibility_mode, stroke_w


def nest_pads_with_zones(pads, material, width_mm, height_mm, settings, polygon=None):
    """Nest and return (placed, zones).

    Preferred entry point for the preview + generate flow, since the zone
    rectangles have to survive all the way to the renderers. `zones` is
    empty whenever labeled zones are off; both sheet types emit them when
    enabled (shelf-packed band on rectangles, first-fit groups in a
    traced polygon). Scrap mode passes zones=[] at its own call site.
    """
    placed, zones, _, _ = nest_with_zones(pads, material, width_mm, height_mm,
                                          settings, polygon=polygon)
    return placed, zones


def nest_pads(pads, material, width_mm, height_mm, settings, polygon=None):
    """Run the nesting algorithm and return placed disc positions.

    Returns list of (pad_size, cx, cy, r) tuples. Kept for callers that
    don't render zone borders; use nest_pads_with_zones when they matter.
    """
    return nest_pads_with_zones(pads, material, width_mm, height_mm,
                                settings, polygon=polygon)[0]


def generate_svg(pads, material, width_mm, height_mm, filename, hole_dia_preset, settings, polygon=None):
    placed, zones = nest_pads_with_zones(pads, material, width_mm, height_mm, settings, polygon=polygon)
    dwg, compatibility_mode, stroke_w = _create_svg_drawing(filename, width_mm, height_mm, settings)
    _render_svg_pads(dwg, placed, zones, material, hole_dia_preset, settings, compatibility_mode, stroke_w)
    dwg.save()


# ==========================================
# SCRAP MODE HELPERS
# ==========================================

def compute_remaining_pads(original_pads, placed):
    """
    Compute remaining pads after partial placement.

    Args:
        original_pads: List of {'size': float, 'qty': int|'max'} dicts
        placed: List of (pad_size, cx, cy, r) tuples from _nest_discs

    Returns:
        List of {'size': float, 'qty': int} for unplaced pads (excludes 'max' qty)
    """
    # Count what was placed by size
    placed_counts = {}
    for pad_size, cx, cy, r in placed:
        placed_counts[pad_size] = placed_counts.get(pad_size, 0) + 1

    # Subtract from original (only fixed-qty pads, not 'max')
    remaining = []
    for pad in original_pads:
        if pad['qty'] == 'max':
            continue  # Max pads don't carry over between scraps

        size = pad['size']
        original_qty = pad['qty']
        placed_qty = placed_counts.get(size, 0)

        # Calculate remaining for this size
        remaining_qty = original_qty - placed_qty

        if remaining_qty > 0:
            remaining.append({'size': size, 'qty': remaining_qty})

        # Reduce placed_counts so we don't double-count
        if placed_qty > 0:
            placed_counts[size] = max(0, placed_qty - original_qty)

    return remaining


def try_nest_partial(pads, material, width_mm, height_mm, settings, polygon=None):
    """
    Attempt to place as many pads as possible, return placed and remaining.

    This is the main entry point for scrap mode - it tries to fit pads on a scrap
    and returns both what was placed and what's left for the next scrap.

    Args:
        pads: List of {'size': float, 'qty': int|'max'} dicts
        material: Material type string
        width_mm, height_mm: Scrap dimensions in mm
        settings: App settings dict
        polygon: Optional polygon coordinates for irregular shapes

    Returns:
        (placed, remaining_pads, any_placed)
        - placed: [(pad_size, cx, cy, r), ...] - what was placed
        - remaining_pads: [{'size': float, 'qty': int}, ...] - what's left
        - any_placed: bool - True if at least one pad was placed

    There is deliberately no ordering search here. A multistart
    "large-batch optimization" (five disc orderings, best by material
    used) shipped in v2.5 and was removed on 2026-09-20: on Matt's real
    lists it moved usage by 0-1.3%, because the gaps left between big
    discs are smaller than the smallest pad in the list, and putting
    small sizes in the list fills them with plain largest-first anyway.
    Not worth a prompt and a second code path.
    """
    placed, _fixed_placed, _fixed_total = _nest_discs(
        pads, material, width_mm, height_mm, settings, polygon=polygon
    )
    remaining = compute_remaining_pads(pads, placed)
    any_placed = len(placed) > 0
    return placed, remaining, any_placed


def placed_disc_area(placed):
    """Total disc area of a placement, in mm² — the numerator of the
    "% used" figure the nesting preview prints."""
    return sum(math.pi * r * r for _, _, _, r in placed)


def generate_svg_from_placed(placed, material, width_mm, height_mm, filename, hole_dia_preset, settings,
                             polygon=None, zones=None):
    """
    Generate SVG from pre-computed placed discs.

    This is used by scrap mode where nesting is done separately via try_nest_partial().
    The function draws all the placed discs without re-running the nesting algorithm.

    Args:
        placed: List of (pad_size, cx, cy, r) tuples
        material: Material type string
        width_mm, height_mm: Sheet dimensions in mm
        filename: Output file path
        hole_dia_preset: Hole diameter setting
        settings: App settings dict
        polygon: Optional (unused, for API consistency)
        zones: Optional list of positioned zone dicts from nest_with_zones.
            Omitted by callers that never enabled labeled zones.
    """
    dwg, compatibility_mode, stroke_w = _create_svg_drawing(filename, width_mm, height_mm, settings)
    _render_svg_pads(dwg, placed, zones, material, hole_dia_preset, settings, compatibility_mode, stroke_w)
    dwg.save()


# ==========================================
# DIE INSERT SVG GENERATION
# ==========================================

def _svg_solid_arc_text(dwg, part, text, font_size, cx, cy, radius, center_angle, side, color):
    """A text along an arc as solid letters (xTool mode): the same letters,
    size and place as the polylines the other modes draw."""
    from gcode_engine import filled_text_contours_arc
    for glyph in filled_text_contours_arc(text, font_size, cx, 0.0, radius, center_angle, side):
        part.add(_solid_path(dwg, [[(x, cy - y) for x, y in c] for c in glyph], color))


def _render_svg_dies(dwg, placed, settings, compatibility_mode, stroke_w):
    """Render placed die rings (outer cut, inner cut, engravings) into an SVG drawing."""
    layer_colors = settings.get("layer_colors", DEFAULT_SETTINGS["layer_colors"])
    tooling = settings.get("tooling_settings", {})
    engrave_ring = tooling.get("engrave_ring", True)
    engrave_cutout = tooling.get("engrave_cutout", True)
    engraving_mode = tooling.get("engraving_mode", "filled")

    # Get kerf from acrylic gcode settings for cutout size calculation
    gcode_settings = settings.get("gcode_settings", {})
    acrylic_settings = gcode_settings.get("acrylic", {})
    kerf_width = acrylic_settings.get("kerf_width", 0.15)

    outer_cut_color = layer_colors.get('die_outer_cut', '#FF0000')
    inner_cut_color = layer_colors.get('die_inner_cut', '#0000FF')
    engraving_color = layer_colors.get('die_engraving', '#00E000')
    cutout_eng_color = layer_colors.get('die_cutout_engraving', '#FF8000')

    ring_font_size = tooling.get("ring_font_size", 3.5)
    cutout_font_size = tooling.get("cutout_font_size", 3.5)
    ring_location = tooling.get("ring_engraving_location", "centered")
    ring_offset = tooling.get("ring_engraving_offset", 0.0)

    for pad_size, cx, cy, r in placed:
        inner_r = pad_size / 2
        part = _svg_part(dwg, dwg, settings)

        # Outer cut circle
        if compatibility_mode:
            part.add(dwg.circle(center=(cx, cy), r=r, stroke=outer_cut_color, fill='none', stroke_width=stroke_w))
        else:
            part.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{r}mm", stroke=outer_cut_color, fill='none', stroke_width=stroke_w))

        # Inner cut circle (pad-sized hole)
        if compatibility_mode:
            part.add(dwg.circle(center=(cx, cy), r=inner_r, stroke=inner_cut_color, fill='none', stroke_width=stroke_w))
        else:
            part.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{inner_r}mm", stroke=inner_cut_color, fill='none', stroke_width=stroke_w))

        # Engraving on ring (pad size label between inner and outer circles)
        if engrave_ring:
            text_content = f"{pad_size:.1f}".rstrip('0').rstrip('.')
            font_size = ring_font_size
            ring_width = r - inner_r
            # Clamp font size to ring width
            if font_size > ring_width * 0.9:
                font_size = ring_width * 0.9
            if font_size < 1.0:
                font_size = 1.0

            if ring_location == "from_outside":
                label_cy = cy - (r - ring_offset)
            else:  # centered
                ring_center_r = (r + inner_r) / 2
                label_cy = cy - ring_center_r

            _svg_text(dwg, part, text_content, cx, label_cy, font_size, engraving_color,
                      settings, compatibility_mode)

        # "NOY" arced opposite the size number (Phil Noy credit on each
        # die insert). Only render if the ring size label was rendered too —
        # otherwise there's nothing to be opposite of.
        # Rendered as polylines via the same gcode arc helpers (filled or
        # stroke depending on engraving_mode) for SVG/laser parity.
        if engrave_ring:
            from gcode_engine import (get_text_strokes_arc,
                                       get_filled_text_strokes_arc)
            credit_font = ring_font_size
            ring_width_local = r - inner_r
            if credit_font > ring_width_local * 0.9:
                credit_font = ring_width_local * 0.9
            if credit_font < 1.0:
                credit_font = 1.0
            ring_center_r = (r + inner_r) / 2
            if xtool_mode(settings):
                _svg_solid_arc_text(dwg, part, "NOY", credit_font, cx, cy, ring_center_r,
                                    -math.pi / 2.0, 'bottom', engraving_color)
                noy_strokes = []
            elif engraving_mode == "filled":
                filled_spacing = acrylic_settings.get("filled_line_spacing", 0.15)
                noy_strokes = get_filled_text_strokes_arc(
                    "NOY", credit_font,
                    cx, 0.0, ring_center_r, -math.pi / 2.0,
                    filled_spacing, side='bottom')
            else:
                noy_strokes = get_text_strokes_arc(
                    "NOY", credit_font,
                    cx, 0.0, ring_center_r, -math.pi / 2.0, side='bottom')
            for stroke in noy_strokes:
                # Y-up gcode -> SVG Y-down. Raw numbers (no unit suffix)
                # so svgwrite's Tiny 1.2 polyline validator accepts them.
                pts = [(x, cy - y) for (x, y) in stroke]
                dwg.add(dwg.polyline(points=pts, stroke=engraving_color,
                                     fill='none', stroke_width=stroke_w))

        # Engraving on inner cutout disc (actual size after kerf)
        if engrave_cutout:
            actual_size = pad_size - kerf_width
            text_content = f"{actual_size:.2f}".rstrip('0').rstrip('.')
            font_size = cutout_font_size
            # Only engrave if inner disc is large enough
            if inner_r > font_size:
                _svg_text(dwg, part, text_content, cx, cy, font_size, cutout_eng_color,
                          settings, compatibility_mode)


def generate_die_svg(pads, width_mm, height_mm, filename, settings):
    """Generate SVG for die insert rings."""
    placed, _, _ = _nest_discs(pads, 'die_ring', width_mm, height_mm, settings)
    dwg, compatibility_mode, stroke_w = _create_svg_drawing(filename, width_mm, height_mm, settings)
    _render_svg_dies(dwg, placed, settings, compatibility_mode, stroke_w)
    dwg.save()
    return placed


def generate_die_svg_from_placed(placed, width_mm, height_mm, filename, settings):
    """Generate SVG for die inserts from pre-computed placements (scrap mode)."""
    dwg, compatibility_mode, stroke_w = _create_svg_drawing(filename, width_mm, height_mm, settings)
    _render_svg_dies(dwg, placed, settings, compatibility_mode, stroke_w)
    dwg.save()


# ==========================================
# DIE HOLDER SVG GENERATION
# ==========================================

# Die holder constants
HOLDER_OUTER_R = 42.5        # 85mm outer diameter
HOLDER_MAGNET_HOLE_R = 3.25  # 6.5mm magnet hole (layer 2)
HOLDER_PIN_HOLE_R = 1.75     # 3.5mm pin/alignment hole (layers 3-5)
HOLDER_LARGE_INNER_R = 35.0  # 70mm inner for large holder
HOLDER_SMALL_INNER_R = 25.0  # 50mm inner for small holder
HOLDER_LAYERS = 6            # Total layers in a holder stack
HOLDER_THICKNESS_MM = HOLDER_LAYERS * 3.0  # 18mm total

def _holder_pieces_for(variant, layer_count):
    """Return the piece list for a holder variant and layer count.

    Each piece is (type, inner_r). 5-layer = 2x pin, 6-layer = 3x pin.
    "both" = two complete independent holders (no shared layers).
    """
    if layer_count not in (5, 6):
        raise ValueError(f"layer_count must be 5 or 6, got {layer_count}")
    if variant not in ("large", "small", "both"):
        raise ValueError(f"variant must be 'large', 'small', or 'both', got {variant!r}")

    pin_count = layer_count - 3  # solid + magnet + Npin + ring = layer_count

    def one_holder(inner_r):
        return [('solid', None), ('magnet', None)] + \
               [('pin', None)] * pin_count + \
               [('ring', inner_r)]

    if variant == 'large':
        return one_holder(HOLDER_LARGE_INNER_R)
    if variant == 'small':
        return one_holder(HOLDER_SMALL_INNER_R)
    return one_holder(HOLDER_LARGE_INNER_R) + one_holder(HOLDER_SMALL_INNER_R)


def _pack_holder_grid(num_pieces, sheet_w_mm, sheet_h_mm,
                      outer_d=HOLDER_OUTER_R * 2, spacing=5.0):
    """Pick a grid (cols, rows) that fits num_pieces uniform OD circles into the sheet.

    Returns (cols, rows) for the layout closest to square that fits, or None
    if the sheet is too small. Pieces sit on a 5mm gutter from the top-left.
    """
    if num_pieces <= 0:
        return None
    pitch = outer_d + spacing
    max_cols = int((sheet_w_mm - spacing) // pitch)
    max_rows = int((sheet_h_mm - spacing) // pitch)
    if max_cols < 1 or max_rows < 1:
        return None
    if max_cols * max_rows < num_pieces:
        return None
    best = None
    for cols in range(1, max_cols + 1):
        rows = (num_pieces + cols - 1) // cols
        if rows > max_rows:
            continue
        score = (abs(cols - rows), cols * rows)
        if best is None or score < best[0]:
            best = (score, cols, rows)
    return (best[1], best[2]) if best else None


def _min_holder_sheet(num_pieces, outer_d=HOLDER_OUTER_R * 2, spacing=5.0):
    """Smallest near-square sheet (mm) that fits num_pieces uniform circles."""
    cols = max(1, math.ceil(math.sqrt(num_pieces)))
    rows = (num_pieces + cols - 1) // cols
    return (cols * outer_d + (cols + 1) * spacing,
            rows * outer_d + (rows + 1) * spacing)


def check_holder_sheet(variant, layer_count, sheet_width_mm, sheet_height_mm,
                       outer_d=HOLDER_OUTER_R * 2, spacing=5.0):
    """Raise ValueError (the user-facing message) if the holder pieces for
    this variant don't fit the sheet. The Tooling tab calls this BEFORE the
    save dialog, so a too-small sheet is reported before the user has
    picked a filename for a file that will never be written."""
    num_pieces = len(_holder_pieces_for(variant, layer_count))
    if _pack_holder_grid(num_pieces, sheet_width_mm, sheet_height_mm, outer_d, spacing) is None:
        min_w, min_h = _min_holder_sheet(num_pieces, outer_d, spacing)
        raise ValueError(
            f"{num_pieces} holder pieces don't fit on a "
            f"{sheet_width_mm:.0f} × {sheet_height_mm:.0f} mm sheet. "
            f"Need at least {min_w:.0f} × {min_h:.0f} mm."
        )


def generate_holder_svg(variant, filename, settings, *,
                        layer_count=6,
                        sheet_width_mm=None, sheet_height_mm=None):
    """
    Generate SVG for die holder pieces.

    Args:
        variant: "large", "small", or "both" (both = two complete holders)
        filename: Output file path
        settings: App settings dict
        layer_count: 5 (2x pin) or 6 (3x pin). Default 6.
        sheet_width_mm, sheet_height_mm: User sheet size. If None, auto-size
            into a near-square grid (legacy behavior). If supplied and pieces
            don't fit, raises ValueError.
    """
    layer_colors = settings.get("layer_colors", DEFAULT_SETTINGS["layer_colors"])
    cut_color = layer_colors.get('die_holder_cut', '#FF0000')
    hole_color = layer_colors.get('die_holder_hole', '#0000FF')
    # Match the engraving mode used by the gcode renderer so the SVG
    # preview shows the same fill the laser will actually do.
    tooling_settings = settings.get("tooling_settings", {})
    engraving_mode = tooling_settings.get("engraving_mode", "filled")
    gcode_settings_local = settings.get("gcode_settings", {})
    acrylic_local = gcode_settings_local.get("acrylic", {})
    filled_line_spacing_svg = acrylic_local.get("filled_line_spacing", 0.15)

    spacing = 5.0
    outer_d = HOLDER_OUTER_R * 2

    pieces = _holder_pieces_for(variant, layer_count)
    num_pieces = len(pieces)

    if sheet_width_mm is not None and sheet_height_mm is not None:
        layout = _pack_holder_grid(num_pieces, sheet_width_mm, sheet_height_mm,
                                   outer_d, spacing)
        if layout is None:
            min_w, min_h = _min_holder_sheet(num_pieces, outer_d, spacing)
            raise ValueError(
                f"{num_pieces} holder pieces don't fit on a "
                f"{sheet_width_mm:.0f} × {sheet_height_mm:.0f} mm sheet. "
                f"Need at least {min_w:.0f} × {min_h:.0f} mm."
            )
        cols, rows = layout
        width_mm = sheet_width_mm
        height_mm = sheet_height_mm
    else:
        # Legacy auto-size: near-square grid sized exactly to the pieces.
        cols = max(1, math.ceil(math.sqrt(num_pieces)))
        rows = (num_pieces + cols - 1) // cols
        width_mm = cols * outer_d + (cols + 1) * spacing
        height_mm = rows * outer_d + (rows + 1) * spacing

    dwg, compatibility_mode, stroke_w = _create_svg_drawing(filename, width_mm, height_mm, settings)

    for i, (piece_type, inner_r) in enumerate(pieces):
        col = i % cols
        row = i // cols
        cx = spacing + HOLDER_OUTER_R + col * (outer_d + spacing)
        cy = spacing + HOLDER_OUTER_R + row * (outer_d + spacing)
        part = _svg_part(dwg, dwg, settings)

        # Outer circle (always present)
        if compatibility_mode:
            part.add(dwg.circle(center=(cx, cy), r=HOLDER_OUTER_R, stroke=cut_color, fill='none', stroke_width=stroke_w))
        else:
            part.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{HOLDER_OUTER_R}mm", stroke=cut_color, fill='none', stroke_width=stroke_w))

        if piece_type == 'magnet':
            # Center hole for magnet (6.5mm dia)
            if compatibility_mode:
                part.add(dwg.circle(center=(cx, cy), r=HOLDER_MAGNET_HOLE_R, stroke=hole_color, fill='none', stroke_width=stroke_w))
            else:
                part.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{HOLDER_MAGNET_HOLE_R}mm", stroke=hole_color, fill='none', stroke_width=stroke_w))

        elif piece_type == 'pin':
            # Center alignment hole (3.5mm dia)
            if compatibility_mode:
                part.add(dwg.circle(center=(cx, cy), r=HOLDER_PIN_HOLE_R, stroke=hole_color, fill='none', stroke_width=stroke_w))
            else:
                part.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{HOLDER_PIN_HOLE_R}mm", stroke=hole_color, fill='none', stroke_width=stroke_w))

        elif piece_type == 'ring':
            # Retaining ring: inner circle
            if compatibility_mode:
                part.add(dwg.circle(center=(cx, cy), r=inner_r, stroke=cut_color, fill='none', stroke_width=stroke_w))
            else:
                part.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{inner_r}mm", stroke=cut_color, fill='none', stroke_width=stroke_w))

            eng_color = layer_colors.get('die_engraving', '#00E000')
            tooling = settings.get("tooling_settings", {})
            font_size = tooling.get("ring_font_size", 3.5)
            ring_width = HOLDER_OUTER_R - inner_r
            if font_size > ring_width * 0.9:
                font_size = ring_width * 0.9
            ring_center_r = (HOLDER_OUTER_R + inner_r) / 2

            # "DESIGNED BY PHIL NOY" arced along the top of the ring annulus.
            # Phil Noy gave away this method for free; this credit honors him.
            # Replaces the previous size-range label (which was redundant
            # with the variant name shown in the UI).
            #
            # Rendered as polylines (not textPath) so the SVG preview matches
            # the laser-cut path exactly, and so the same code path works
            # under svgwrite's Tiny 1.2 profile (which doesn't support
            # textPath). The arc helpers compute Y-up gcode coords; we flip
            # to SVG Y-down by negating the Y component around cy.
            from gcode_engine import (get_text_strokes_arc,
                                       get_filled_text_strokes_arc)
            if xtool_mode(settings):
                _svg_solid_arc_text(dwg, part, "DESIGNED BY PHIL NOY", font_size, cx, cy, ring_center_r,
                                    math.pi / 2.0, 'top', eng_color)
                credit_strokes = []
            elif engraving_mode == "filled":
                credit_strokes = get_filled_text_strokes_arc(
                    "DESIGNED BY PHIL NOY", font_size,
                    cx, 0.0, ring_center_r, math.pi / 2.0,
                    filled_line_spacing_svg, side='top')
            else:
                credit_strokes = get_text_strokes_arc(
                    "DESIGNED BY PHIL NOY", font_size,
                    cx, 0.0, ring_center_r, math.pi / 2.0, side='top')
            for stroke in credit_strokes:
                # Y-up gcode -> SVG Y-down. Polyline points are raw numbers
                # in viewBox units (which are mm here); svgwrite Tiny 1.2
                # rejects unit suffixes inside polyline `points`.
                pts = [(x, cy - y) for (x, y) in stroke]
                dwg.add(dwg.polyline(points=pts, stroke=eng_color,
                                     fill='none', stroke_width=stroke_w))

    dwg.save()


# ==========================================
# KERF TEST SVG GENERATION
# ==========================================

KERF_TEST_DIAMETERS = [10.0, 20.0, 30.0]

def generate_die_organizer_svg(variant, filename, settings=None):
    """Copy the bundled die-organizer template SVG to ``filename``.

    Static design (Matt's CAD output): three Upper plates plus one Lower
    glue together with the four corner alignment holes. The SVG ships
    as-is, byte for byte, for LightBurn or other laser software. The G-code
    path reads the same drawing (read_die_organizer_drawing below).

    In xTool mode the same drawing is turned on its side, 330 mm across:
    standing up it is taller than most xTool beds, and xTool Studio then
    offers to shrink it to fit.
    """
    source = die_organizer_asset_path(variant)
    if not xtool_mode(settings or {}):
        import shutil
        shutil.copyfile(source, filename)
        return
    import xml.etree.ElementTree as ET
    ns = "http://www.w3.org/2000/svg"
    ET.register_namespace("", ns)
    tree = ET.parse(source)
    root = tree.getroot()
    x, y, w, h = (float(v) for v in root.get("viewBox").split())
    turned = ET.Element(f"{{{ns}}}g", {"transform": f"matrix(0,-1,1,0,{-y:g},{x + w:g})"})
    turned.extend(list(root))
    for child in list(root):
        root.remove(child)
    root.append(turned)
    root.set("width", f"{h:g}mm")
    root.set("height", f"{w:g}mm")
    root.set("viewBox", f"0 0 {h:g} {w:g}")
    tree.write(filename, encoding="utf-8", xml_declaration=True)


def die_organizer_asset_path(variant):
    """The bundled drawing for an organizer plate ('upper' or 'lower')."""
    if variant not in ('upper', 'lower'):
        raise ValueError(f"variant must be 'upper' or 'lower', got {variant!r}")
    if getattr(sys, 'frozen', False):
        base = sys._MEIPASS
    else:
        base = os.path.dirname(__file__)
    asset = os.path.join(base, 'tooling_assets', f'die_organizer_{variant}.svg')
    if not os.path.exists(asset):
        raise FileNotFoundError(f"Die organizer template missing: {asset}")
    return asset


# ---- Die organizer: reading the drawing for G-code -------------------------
#
# The organizer is two CAD drawings, not something this app computes, and
# for years it was SVG only. Since 2026-11-09 it has a G-code path too
# (Matt: "building a gcode path for what needs it sounds like the right
# call"; the aim is that nobody needs LightBurn). That path reads the same
# bundled file the SVG button copies.
#
# The drawings are simple and the reader is deliberately no more than they
# need: `rect` (some with `rx`), `circle` and `ellipse`, each a direct
# child of <svg>, each moved by `translate(x,y)` or by a `matrix(...)` that
# is a pure rotation plus a move (the upper plate's finger slot is an
# ellipse turned 89 degrees that way). ANYTHING ELSE RAISES. A replacement
# drawing with a path, a group, a scale or a unit suffix must fail loudly
# here, never be half read and mis-cut.

ORGANIZER_MARGIN_MM = 2.0     # plate to the sheet's left and bottom edges, in the G-code
# How far a chord of a linearized arc may sag from the true curve, for the
# G-code toolpaths computed here (organizer plates, tonehole crescents).
TOOLPATH_ARC_TOLERANCE_MM = 0.002

_ORG_NUMBER = r'[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?'
_ORG_TRANSLATE = re.compile(rf'^\s*translate\(\s*({_ORG_NUMBER})\s*[, ]\s*({_ORG_NUMBER})\s*\)\s*$')
_ORG_MATRIX = re.compile(r'^\s*matrix\(\s*' + r'\s*[, ]\s*'.join([f'({_ORG_NUMBER})'] * 6) + r'\s*\)\s*$')


class OrganizerDrawingError(ValueError):
    """The organizer drawing holds something the G-code path does not
    read, or a feature too small to cut with this kerf."""


class OrganizerKerfError(OrganizerDrawingError):
    """The organizer plate cannot be cut with this kerf: it is negative
    (`opening` is None), or wider than one of the plate's openings
    (`opening` is that opening's size as text, "60.6 x 15.5" for a slot or
    an oval, "6.5" for a hole). The tab turns it into a translated message,
    as it does for the crescent's kerf; str() is plain English."""

    def __init__(self, kerf_mm, opening=None, what="opening"):
        self.kerf_mm, self.opening, self.what = kerf_mm, opening, what
        if opening is None:
            super().__init__("the kerf cannot be negative")
        else:
            super().__init__(f"a {opening} mm {what} is too small for a kerf of {kerf_mm:g} mm")


def read_die_organizer_drawing(variant=None, path=None):
    """Read an organizer plate drawing into shapes.

    Returns {'width', 'height', 'outer', 'inner'}: the plate size in mm,
    its outer boundary and its openings (slots, holes, the finger slot) in
    file order. Each shape is a dict with 'kind' ('rect', 'circle' or
    'ellipse'), its own numbers in its own frame ('x','y','w','h','r' /
    'cx','cy','r' / 'cx','cy','rx','ry'), and 'angle', 'tx', 'ty': the
    turn (radians) and move that put it on the plate, in mm with the
    plate's top-left corner at (0, 0) and y down, as in the file.

    Raises OrganizerDrawingError for anything it does not read (see the
    note above), and when the drawing has no single rectangle that is the
    whole plate.
    """
    import xml.etree.ElementTree as ET
    source = path or die_organizer_asset_path(variant)
    try:
        root = ET.parse(source).getroot()
    except ET.ParseError as e:
        raise OrganizerDrawingError(f"the organizer drawing is not readable XML: {e}")

    def num(el, name, default=None):
        raw = el.get(name)
        if raw is None:
            if default is None:
                raise OrganizerDrawingError(f"<{tag(el)}> has no {name}")
            return default
        if not re.fullmatch(_ORG_NUMBER, raw.strip()):
            raise OrganizerDrawingError(f"<{tag(el)}> {name}={raw!r} is not a plain number in mm")
        return float(raw)

    def tag(el):
        return el.tag.split('}')[-1]

    if tag(root) != 'svg':
        raise OrganizerDrawingError("the organizer drawing is not an SVG")
    try:
        min_x, min_y, width, height = (float(v) for v in root.get('viewBox', '').replace(',', ' ').split())
    except ValueError:
        raise OrganizerDrawingError("the organizer drawing has no usable viewBox")

    shapes = []
    for el in root:
        kind = tag(el)
        if kind not in ('rect', 'circle', 'ellipse'):
            raise OrganizerDrawingError(
                f"the organizer drawing holds a <{kind}>; only rect, circle and ellipse are read")
        if len(el):
            raise OrganizerDrawingError(f"<{kind}> has child elements")
        transform = el.get('transform', 'translate(0,0)')
        m = _ORG_TRANSLATE.match(transform)
        if m:
            angle, tx, ty = 0.0, float(m.group(1)), float(m.group(2))
        else:
            m = _ORG_MATRIX.match(transform)
            if not m:
                raise OrganizerDrawingError(f"<{kind}> transform {transform!r} is not a translate or a matrix")
            a, b, c, d, tx, ty = (float(v) for v in m.groups())
            # A turn and a move, nothing else: no scale, skew or mirror.
            if (abs(a - d) > 1e-4 or abs(b + c) > 1e-4 or abs(a * a + b * b - 1.0) > 1e-4):
                raise OrganizerDrawingError(f"<{kind}> transform {transform!r} scales, skews or mirrors")
            angle = math.atan2(b, a)
        shape = {'kind': kind, 'angle': angle, 'tx': tx - min_x, 'ty': ty - min_y}
        if kind == 'rect':
            r = num(el, 'rx', 0.0)
            if el.get('ry') is not None and abs(num(el, 'ry') - r) > 1e-9:
                raise OrganizerDrawingError("<rect> has different rx and ry")
            shape.update(x=num(el, 'x', 0.0), y=num(el, 'y', 0.0),
                         w=num(el, 'width'), h=num(el, 'height'), r=r)
            if shape['w'] <= 0 or shape['h'] <= 0 or r < 0 or 2 * r > min(shape['w'], shape['h']) + 1e-9:
                raise OrganizerDrawingError("<rect> has an impossible size or corner radius")
        elif kind == 'circle':
            shape.update(cx=num(el, 'cx', 0.0), cy=num(el, 'cy', 0.0), r=num(el, 'r'))
            if shape['r'] <= 0:
                raise OrganizerDrawingError("<circle> has no radius")
        else:
            shape.update(cx=num(el, 'cx', 0.0), cy=num(el, 'cy', 0.0), rx=num(el, 'rx'), ry=num(el, 'ry'))
            if shape['rx'] <= 0 or shape['ry'] <= 0:
                raise OrganizerDrawingError("<ellipse> has no size")
        shapes.append(shape)

    def is_plate(s):
        if s['kind'] != 'rect' or abs(s['angle']) > 1e-9:
            return False
        return (abs(s['tx'] + s['x']) < 1e-6 and abs(s['ty'] + s['y']) < 1e-6
                and abs(s['w'] - width) < 1e-6 and abs(s['h'] - height) < 1e-6)

    plates = [s for s in shapes if is_plate(s)]
    if len(plates) != 1:
        raise OrganizerDrawingError(
            f"the organizer drawing should have one rectangle that is the whole plate; found {len(plates)}")
    return {'width': width, 'height': height, 'outer': plates[0],
            'inner': [s for s in shapes if s is not plates[0]]}


def organizer_shape_path(shape, grow_mm=0.0, tol=TOOLPATH_ARC_TOLERANCE_MM):
    """The closed outline of one organizer shape on the plate (mm, y down,
    first == last), moved `grow_mm` outward along its whole length (inward
    when negative): its exact parallel curve, for kerf.

    A rectangle's corners keep their centres and their radius changes by
    grow_mm (a square corner stays square going inward and gets a radius
    going outward); a circle's radius changes; an ellipse is offset along
    its normals, since a grown ellipse is not an ellipse. Corner arcs are
    true arcs, linearized to `tol`. Raises OrganizerDrawingError when the
    shape is too small to survive the offset (a slot narrower than the
    kerf).
    """
    g = float(grow_mm)
    kind = shape['kind']
    if kind == 'rect':
        x, y, w, h = shape['x'] - g, shape['y'] - g, shape['w'] + 2 * g, shape['h'] + 2 * g
        if w <= 1e-9 or h <= 1e-9:
            raise OrganizerKerfError(abs(2 * g), f"{shape['w']:g} x {shape['h']:g}", "slot")
        r = max(0.0, shape['r'] + g)
        r = min(r, w / 2, h / 2)
        pts = []
        # Clockwise on screen (y down), starting on the top edge.
        for cx, cy, a0 in ((x + w - r, y + r, -math.pi / 2), (x + w - r, y + h - r, 0.0),
                           (x + r, y + h - r, math.pi / 2), (x + r, y + r, math.pi)):
            corner = _arc_points(cx, cy, r, a0, a0 + math.pi / 2, tol)
            pts += corner if not pts else [p for p in corner if p != pts[-1]]
        pts.append(pts[0])
    elif kind == 'circle':
        r = shape['r'] + g
        if r <= 1e-9:
            raise OrganizerKerfError(abs(2 * g), f"{2 * shape['r']:g}", "hole")
        # Quarter by quarter, so the four extreme points are on the path and
        # the hole measures exactly its diameter across.
        pts = []
        for q in range(4):
            quarter = _arc_points(shape['cx'], shape['cy'], r, q * math.pi / 2, (q + 1) * math.pi / 2, tol)
            pts += quarter if not pts else quarter[1:]
        pts[-1] = pts[0]
    else:
        a, b = shape['rx'], shape['ry']
        # Tightest curve of an ellipse is at the end of its long axis.
        if g < 0 and -g >= min(a * a / b, b * b / a) - 1e-9:
            raise OrganizerKerfError(abs(2 * g), f"{2 * a:g} x {2 * b:g}", "oval")
        step = 2.0 * math.acos(max(-1.0, 1.0 - tol / max(a, b)))
        n = max(16, math.ceil(2 * math.pi / step))
        pts = []
        for i in range(n):
            t = 2 * math.pi * i / n
            nx, ny = b * math.cos(t), a * math.sin(t)          # outward normal, not yet unit length
            length = math.hypot(nx, ny)
            pts.append((shape['cx'] + a * math.cos(t) + g * nx / length,
                        shape['cy'] + b * math.sin(t) + g * ny / length))
        pts.append(pts[0])
    ca, sa = math.cos(shape['angle']), math.sin(shape['angle'])
    return [(shape['tx'] + ca * px - sa * py, shape['ty'] + sa * px + ca * py) for px, py in pts]


def die_organizer_toolpaths(variant, kerf_mm=0.0, path=None):
    """Everything the laser traces to cut an organizer plate, compensated
    for kerf so the plate and its openings come out at drawn size:
    openings moved half a kerf inward, the plate's own edge half a kerf
    outward. Returns {'width', 'height', 'inner': [path, ...], 'outer':
    path, 'counts': {kind: n}} in plate mm, y down."""
    kerf_mm = float(kerf_mm)
    if kerf_mm < 0:
        raise OrganizerKerfError(kerf_mm)
    drawing = read_die_organizer_drawing(variant, path=path)
    counts = {}
    for s in drawing['inner'] + [drawing['outer']]:
        counts[s['kind']] = counts.get(s['kind'], 0) + 1
    return {'width': drawing['width'], 'height': drawing['height'],
            'inner': [organizer_shape_path(s, -kerf_mm / 2) for s in drawing['inner']],
            'outer': organizer_shape_path(drawing['outer'], kerf_mm / 2),
            'counts': counts}


def die_organizer_min_sheet(variant='upper'):
    """(width, height) in mm of the smallest sheet an organizer plate fits
    on: the plate plus ORGANIZER_MARGIN_MM all round."""
    drawing = read_die_organizer_drawing(variant)
    return drawing['width'] + 2 * ORGANIZER_MARGIN_MM, drawing['height'] + 2 * ORGANIZER_MARGIN_MM


def generate_kerf_test_svg(material_name, filename, settings):
    """
    Generate an SVG kerf test pattern: 3 circles at known diameters with
    engraved size labels. No kerf compensation applied.
    """
    layer_colors = settings.get("layer_colors", DEFAULT_SETTINGS["layer_colors"])
    cut_color = layer_colors.get('die_outer_cut', '#FF0000')
    eng_color = layer_colors.get('die_engraving', '#00E000')

    spacing = 5.0
    max_r = max(KERF_TEST_DIAMETERS) / 2
    title_height = 8.0
    label_height = 6.0

    # Calculate positions
    positions = []
    x_cursor = spacing
    for dia in KERF_TEST_DIAMETERS:
        r = dia / 2
        cx = x_cursor + max_r
        positions.append((dia, cx, r))
        x_cursor += max_r * 2 + spacing

    width_mm = x_cursor
    cy = title_height + label_height + max_r + spacing
    height_mm = cy + max_r + spacing

    dwg, compat, stroke_w = _create_svg_drawing(filename, width_mm, height_mm, settings)

    # Title
    title_text = f"Kerf Test \u2014 {material_name}"
    title_y = title_height * 0.7
    if compat:
        dwg.add(dwg.text(title_text, insert=(width_mm / 2, title_y),
                         text_anchor="middle", font_size=4.0, fill=eng_color,
                         font_weight="bold"))
    else:
        dwg.add(dwg.text(title_text, insert=(f"{width_mm / 2}mm", f"{title_y}mm"),
                         text_anchor="middle", font_size="4.0mm", fill=eng_color,
                         font_weight="bold"))

    # Circles and labels
    for dia, cx, r in positions:
        label_text = f"{dia:.0f}"
        label_y = title_height + label_height * 0.5
        if compat:
            dwg.add(dwg.text(label_text, insert=(cx, label_y),
                             text_anchor="middle", font_size=3.5, fill=eng_color))
            dwg.add(dwg.circle(center=(cx, cy), r=r, stroke=cut_color,
                               fill='none', stroke_width=stroke_w))
        else:
            dwg.add(dwg.text(label_text, insert=(f"{cx}mm", f"{label_y}mm"),
                             text_anchor="middle", font_size="3.5mm", fill=eng_color))
            dwg.add(dwg.circle(center=(f"{cx}mm", f"{cy}mm"), r=f"{r}mm",
                               stroke=cut_color, fill='none', stroke_width=stroke_w))

    dwg.save()


# ==========================================
# TONEHOLE CRESCENT
# ==========================================
#
# A crescent set into the mouthpiece side of a tonehole covers part of its
# open area, which flattens that note. The outer edge is the tonehole wall;
# the inner edge is an arc of a second circle (the "inner circle") slid in
# from the far side until the uncovered lens between the two circles is the
# open area the user wants left. Coordinates are mm with the tonehole centre
# at the origin and y DOWN (SVG convention), crescent on the -y side — the
# top of the drawing is the mouthpiece side.
#
# The user sets two things: how much open area to cover, and how curved the
# inner edge is. Curvature is expressed relative to the tonehole's own
# (1.0 = the inner edge has the tonehole's radius, the classic crescent).

CRESCENT_CURVE_STANDARD = 75     # slider position (0-100) where the inner edge matches the tonehole's curve
CRESCENT_FLATTEST = 0.2          # inner-edge curvature at slider 0 (radius 5x the tonehole's): nearly a flat D
CRESCENT_ROUNDEST = 0.5          # slider 100: this fraction of the way (in curvature) from the standard
                                 # crescent toward a round opening, which is where the horns would close
CRESCENT_MAX_PERCENT = 75.0
CRESCENT_MAX_TONEHOLE_MM = 200.0
CRESCENT_MAX_THICKNESS_MM = 50.0
CRESCENT_SVG_MARGIN_MM = 2.0
CRESCENT_ARC_SEGMENTS = 128      # per arc, for the preview outline and the STL
CRESCENT_MAX_QTY = 50            # per list entry
CRESCENT_GAP_MM = 3.0            # between parts in a file with more than one
CRESCENT_LABEL_FONT_MM = 3.0     # list number engraved under each part
CRESCENT_LABEL_GAP_MM = 1.0      # part to top of its number
CRESCENT_MAX_KERF_MM = 1.0       # G-code: beyond this a kerf is a typo, and half of it would reach the number


def _circle_overlap_area(r1, r2, d):
    """Area of the lens where two circles (radii r1, r2, centres d apart) overlap."""
    if d >= r1 + r2:
        return 0.0
    if d <= abs(r1 - r2):
        return math.pi * min(r1, r2) ** 2
    c1 = max(-1.0, min(1.0, (d * d + r1 * r1 - r2 * r2) / (2 * d * r1)))
    c2 = max(-1.0, min(1.0, (d * d + r2 * r2 - r1 * r1) / (2 * d * r2)))
    k = (-d + r1 + r2) * (d + r1 - r2) * (d - r1 + r2) * (d + r1 + r2)
    return r1 * r1 * math.acos(c1) + r2 * r2 * math.acos(c2) - 0.5 * math.sqrt(max(0.0, k))


def crescent_inner_curvature(curve, fraction):
    """Inner-edge curvature relative to the tonehole's, for a slider position.

    0..CRESCENT_CURVE_STANDARD runs linearly from CRESCENT_FLATTEST to 1.0.
    Rounder than standard, the inner circle gets smaller than the tonehole,
    and it can't get smaller than the opening it leaves: at curvature
    1/sqrt(1 - fraction) the opening is a round hole touching the far wall
    and the horns meet. That limit depends on how much area is covered, so
    the rounder half of the slider is measured as a fraction of the way
    there rather than as a fixed curvature — a fixed range would be
    impossible at small percentages, which are the common ones.
    """
    c = max(0.0, min(100.0, float(curve)))
    if c <= CRESCENT_CURVE_STANDARD:
        return CRESCENT_FLATTEST + (1.0 - CRESCENT_FLATTEST) * c / CRESCENT_CURVE_STANDARD
    k_round = 1.0 / math.sqrt(1.0 - fraction)
    t = (c - CRESCENT_CURVE_STANDARD) / (100.0 - CRESCENT_CURVE_STANDARD)
    return 1.0 + t * CRESCENT_ROUNDEST * (k_round - 1.0)


def tonehole_crescent_geometry(tonehole_d_mm, percent, curve=CRESCENT_CURVE_STANDARD):
    """Solve the crescent for a tonehole ID, % of open area to cover, and curve.

    Returns a dict (mm, tonehole-centred, y down):
      radius        tonehole radius (the outer edge)
      inner_radius  radius of the inner edge's arc
      offset        inner circle's centre, this far +y of the tonehole centre
      tip_x, tip_y  the horns are at (+/-tip_x, tip_y)
      width         widest point of the crescent, on the centreline
      open_percent  open area left, % of the tonehole's
      equivalent_d  diameter of a round hole with the same open area
    Raises ValueError for out-of-range input.
    """
    tonehole_d_mm = float(tonehole_d_mm)
    percent = float(percent)
    if not (0.0 < tonehole_d_mm <= CRESCENT_MAX_TONEHOLE_MM):
        raise ValueError(f"tonehole diameter must be above 0 and at most {CRESCENT_MAX_TONEHOLE_MM:g} mm")
    if not (0.0 < percent <= CRESCENT_MAX_PERCENT):
        raise ValueError(f"percentage must be above 0 and at most {CRESCENT_MAX_PERCENT:g}")
    R = tonehole_d_mm / 2.0
    fraction = percent / 100.0
    Rc = R / crescent_inner_curvature(curve, fraction)
    target = (1.0 - fraction) * math.pi * R * R
    # The overlap shrinks monotonically as the inner circle slides away.
    lo, hi = abs(R - Rc), R + Rc
    for _i in range(100):
        mid = (lo + hi) / 2.0
        if _circle_overlap_area(R, Rc, mid) > target:
            lo = mid
        else:
            hi = mid
    offset = (lo + hi) / 2.0
    tip_y = (offset * offset + R * R - Rc * Rc) / (2.0 * offset)
    tip_x = math.sqrt(max(0.0, R * R - tip_y * tip_y))
    return {
        'radius': R,
        'inner_radius': Rc,
        'offset': offset,
        'tip_x': tip_x,
        'tip_y': tip_y,
        'width': offset - Rc + R,
        'open_percent': 100.0 - percent,
        'equivalent_d': tonehole_d_mm * math.sqrt(1.0 - fraction),
    }


def tonehole_crescent_bounds(geom):
    """(min_x, min_y, max_x, max_y) of the crescent itself.

    Everything lies on the mouthpiece side of the horns' chord (the two
    circles' radical axis), so the horns are the lowest points; the outer
    arc reaches the full tonehole width only once it wraps past halfway.
    """
    R = geom['radius']
    half_w = R if geom['tip_y'] > 0 else geom['tip_x']
    return (-half_w, -R, half_w, geom['tip_y'])


def tonehole_crescent_outline(geom, segments=CRESCENT_ARC_SEGMENTS):
    """The crescent's two edges as point lists, each from the left horn to
    the right horn over the mouthpiece side: (outer, inner). They share
    their end points exactly. outer + reversed(inner)[1:-1] is the closed
    outline."""
    R, Rc, off = geom['radius'], geom['inner_radius'], geom['offset']
    tx, ty = geom['tip_x'], geom['tip_y']
    a_r = math.atan2(ty, tx)                  # right horn, seen from the tonehole centre
    b_r = math.atan2(ty - off, tx)            # right horn, seen from the inner circle's centre
    outer, inner = [], []
    for i in range(segments + 1):
        f = i / segments
        a = (math.pi - a_r) + (math.pi + 2 * a_r) * f
        b = (math.pi - b_r) + (math.pi + 2 * b_r) * f
        outer.append((R * math.cos(a), R * math.sin(a)))
        inner.append((Rc * math.cos(b), off + Rc * math.sin(b)))
    for pts in (outer, inner):
        pts[0] = (-tx, ty)
        pts[-1] = (tx, ty)
    return outer, inner


def tonehole_crescent_svg_path(geom, cx, cy):
    """SVG path data for the crescent with the tonehole centre at (cx, cy):
    two true arcs, so laser software gets a smooth curve, not a polyline."""
    R, Rc = geom['radius'], geom['inner_radius']
    lx, rx, ty = cx - geom['tip_x'], cx + geom['tip_x'], cy + geom['tip_y']
    large_outer = 1 if geom['tip_y'] > 0 else 0                 # wraps past halfway round the tonehole
    large_inner = 1 if geom['tip_y'] > geom['offset'] else 0    # ... or round the inner circle
    # Eight decimals, not the usual four: on a small tonehole at a low
    # percentage the horns sit within 1e-4 mm of a diameter apart, where
    # the arc centre a reader rebuilds from the endpoints moves ~250x as
    # far as they do. At four decimals both arcs collapse into the same
    # semicircle; at six the area is still off by a few tenths of a percent.
    return (f"M {lx:.8f},{ty:.8f} "
            f"A {R:.8f},{R:.8f} 0 {large_outer} 1 {rx:.8f},{ty:.8f} "
            f"A {Rc:.8f},{Rc:.8f} 0 {large_inner} 0 {lx:.8f},{ty:.8f} Z")


class CrescentKerfError(ValueError):
    """This crescent cannot be cut with this kerf. `reason` is 'kerf' (the
    kerf itself is out of range), 'gap' (the opening between the horns is
    narrower than the kerf) or 'inner' (the inner edge's radius is). The
    tab turns it into a translated message; str() is plain English."""

    def __init__(self, reason, size_mm, kerf_mm):
        self.reason, self.size_mm, self.kerf_mm = reason, size_mm, kerf_mm
        what = {'kerf': "the kerf must be between 0 and {m:g} mm".format(m=CRESCENT_MAX_KERF_MM),
                'gap': f"the opening between the horns ({size_mm:.2f} mm) is narrower than the kerf",
                'inner': f"the inner edge's radius ({size_mm:.2f} mm) is smaller than half the kerf"}[reason]
        super().__init__(f"cannot cut this crescent with a {kerf_mm:g} mm kerf: {what}")


def _arc_points(cx, cy, r, a0, a1, tol=TOOLPATH_ARC_TOLERANCE_MM):
    """Points along a circular arc from angle a0 to a1 (radians, either
    direction, y down like everything here), both ends included, close
    enough together that no chord sags more than `tol` from the true arc.
    A zero radius or a zero sweep is the single point."""
    if r <= 1e-12 or abs(a1 - a0) < 1e-12:
        return [(cx + r * math.cos(a0), cy + r * math.sin(a0))]
    step = 2.0 * math.acos(max(-1.0, 1.0 - tol / r)) if r > tol else math.pi / 2
    n = max(1, math.ceil(abs(a1 - a0) / step))
    return [(cx + r * math.cos(a0 + (a1 - a0) * i / n),
             cy + r * math.sin(a0 + (a1 - a0) * i / n)) for i in range(n + 1)]


def tonehole_crescent_toolpath(geom, kerf_mm=0.0, tol=TOOLPATH_ARC_TOLERANCE_MM):
    """The closed laser path that cuts a crescent to its designed outline:
    the curve half a kerf outside the design, all the way round.

    The beam removes half its kerf on each side of the line it follows, so
    a part cut on its own outline comes out small. This is the outline's
    exact parallel curve, not a scaled copy: the outer edge is the tonehole
    circle with its radius grown by kerf/2, the inner edge is the inner
    circle with its radius shrunk by kerf/2 (same centres), and each horn
    is wrapped by an arc of radius kerf/2 centred on the horn's tip. The
    tip is then exactly half a kerf from the path on both sides, so the
    horns come out as sharp as the beam can make them and where the design
    put them.

    The two offset circles are NOT run on to where they cross (a mitred
    corner). The part would be the same, but on a thin crescent the edges
    meet at a shallow angle and that crossing is far away: 6 mm past the
    horns on a 43 mm tonehole at 2 % with a 0.2 mm kerf, straight through
    the number engraved under the part and into its neighbour. The round
    wrap never leaves the design by more than kerf/2.

    With kerf 0 this is the design outline itself. Returns points (mm,
    tonehole-centred, y down), first == last. Raises CrescentKerfError when
    the kerf is out of range or wider than the opening between the horns:
    a gap narrower than the kerf cannot be cut, the beam would bridge it.
    Compensation never thins the part (the path only moves away from it),
    so a thin crescent is never refused for being thin.
    """
    kerf_mm = float(kerf_mm)
    if not (0.0 <= kerf_mm <= CRESCENT_MAX_KERF_MM):
        raise CrescentKerfError('kerf', kerf_mm, kerf_mm)
    h = kerf_mm / 2.0
    R, Rc, off = geom['radius'], geom['inner_radius'], geom['offset']
    tx, ty = geom['tip_x'], geom['tip_y']
    if h > 0:
        if 2.0 * tx <= kerf_mm:
            raise CrescentKerfError('gap', 2.0 * tx, kerf_mm)
        if Rc <= h:
            raise CrescentKerfError('inner', Rc, kerf_mm)
    a_r = math.atan2(ty, tx)                  # right horn, seen from the tonehole centre
    b_r = math.atan2(ty - off, tx)            # right horn, seen from the inner circle's centre
    # Outer edge, left horn to right horn over the mouthpiece side.
    pts = _arc_points(0.0, 0.0, R + h, math.pi - a_r, 2 * math.pi + a_r, tol)
    if h > 0:                                 # round the right horn, on its far side
        pts += _arc_points(tx, ty, h, a_r, math.pi + b_r, tol)[1:]
    # Inner edge back, right horn to left horn over the mouthpiece side.
    pts += _arc_points(0.0, off, Rc - h, 2 * math.pi + b_r, math.pi - b_r, tol)[1:]
    if h > 0:                                 # round the left horn
        pts += _arc_points(-tx, ty, h, -b_r, math.pi - a_r, tol)[1:]
    pts[-1] = pts[0]
    return pts


def layout_tonehole_crescents(entries, numbered=None):
    """Place every part for a list of crescents, in list order.

    entries: [{'tonehole_d', 'percent', 'curve', 'qty'}, ...]; each entry
    becomes qty identical parts. numbered: leave room under each part for
    its 1-based entry number. Defaults to on with more than one entry: a
    B and a Bb crescent a couple of mm apart look alike once cut, and the
    number can't go on the part (it's a few mm wide), so it goes on the
    scrap beside it. Copies of one crescent need no telling apart.

    Shelf-packs the parts' bounding boxes into rows about as wide as the
    layout ends up tall. Returns (parts, width_mm, height_mm); each part is
    {'geom', 'cx', 'cy', 'number', 'label_x', 'label_y'} with (cx, cy) the
    tonehole centre on the sheet (mm, y down, margin included) and the
    label fields None when unnumbered.
    """
    if not entries:
        raise ValueError("no crescents to lay out")
    if numbered is None:
        numbered = len(entries) > 1
    strip = CRESCENT_LABEL_GAP_MM + CRESCENT_LABEL_FONT_MM if numbered else 0.0
    cells = []
    for n, e in enumerate(entries, 1):
        qty = int(e.get('qty', 1))
        if not 1 <= qty <= CRESCENT_MAX_QTY:
            raise ValueError(f"quantity must be 1 to {CRESCENT_MAX_QTY}")
        g = tonehole_crescent_geometry(e['tonehole_d'], e['percent'],
                                       e.get('curve', CRESCENT_CURVE_STANDARD))
        x0, y0, x1, y1 = tonehole_crescent_bounds(g)
        cells += [(g, n, x0, y0, x1 - x0, y1 - y0)] * qty

    gap, m = CRESCENT_GAP_MM, CRESCENT_SVG_MARGIN_MM
    area = sum((w + gap) * (h + strip + gap) for _g, _n, _x0, _y0, w, h in cells)
    row_limit = max(max(c[4] for c in cells), math.sqrt(area))
    parts = []
    x = y = row_h = width = 0.0
    for g, n, x0, y0, w, h in cells:
        if x > 0 and x + w > row_limit + 1e-9:
            y += row_h + gap
            x = row_h = 0.0
        part = {'geom': g, 'cx': m + x - x0, 'cy': m + y - y0,
                'number': None, 'label_x': None, 'label_y': None}
        if numbered:
            # Baseline about a cap height below the top of the label strip.
            part.update(number=n, label_x=m + x + w / 2,
                        label_y=m + y + h + CRESCENT_LABEL_GAP_MM + 0.75 * CRESCENT_LABEL_FONT_MM)
        parts.append(part)
        width = max(width, x + w)
        row_h = max(row_h, h + strip)
        x += w + gap
    # Rounded up, not to nearest: a size rounded down trims the margin.
    return parts, math.ceil((width + 2 * m) * 1000) / 1000, math.ceil((y + row_h + 2 * m) * 1000) / 1000


def generate_tonehole_crescent_svg(entries, filename, settings):
    """Write a list of crescents (see layout_tonehole_crescents) as cut
    paths, numbered on the scrap when there's more than one entry. No kerf
    compensation — the material is the user's choice. Returns the parts."""
    parts, width_mm, height_mm = layout_tonehole_crescents(entries)
    layer_colors = settings.get("layer_colors", DEFAULT_SETTINGS["layer_colors"])
    cut_color = layer_colors.get('die_outer_cut', '#FF0000')
    eng_color = layer_colors.get('die_engraving', '#00E000')
    dwg, compat, stroke_w = _create_svg_drawing(filename, width_mm, height_mm, settings)
    if xtool_mode(settings):
        for p in parts:     # a part and its number under it, one group
            part = _svg_part(dwg, dwg, settings)
            part.add(dwg.path(d=tonehole_crescent_svg_path(p['geom'], p['cx'], p['cy']),
                              stroke=cut_color, fill='none', stroke_width=stroke_w))
            if p['number'] is not None:
                _svg_text(dwg, part, str(p['number']), p['label_x'],
                          p['label_y'] - CRESCENT_LABEL_FONT_MM * 0.35,
                          CRESCENT_LABEL_FONT_MM, eng_color, settings, compat)
        dwg.save()
        return parts
    for p in parts:
        if p['number'] is None:
            continue
        if compat:
            dwg.add(dwg.text(str(p['number']), insert=(p['label_x'], p['label_y']),
                             text_anchor="middle", font_size=CRESCENT_LABEL_FONT_MM, fill=eng_color))
        else:
            dwg.add(dwg.text(str(p['number']), insert=(f"{p['label_x']}mm", f"{p['label_y']}mm"),
                             text_anchor="middle", font_size=f"{CRESCENT_LABEL_FONT_MM}mm", fill=eng_color))
    for p in parts:
        # Path data is unitless in both output modes; it inherits the
        # viewBox's 1 unit = 1 mm.
        dwg.add(dwg.path(d=tonehole_crescent_svg_path(p['geom'], p['cx'], p['cy']),
                         stroke=cut_color, fill='none', stroke_width=stroke_w))
    dwg.save()
    return parts


def tonehole_crescent_solid(geom, thickness_mm, segments=CRESCENT_ARC_SEGMENTS):
    """Triangles of the crescent extruded to thickness_mm, lying flat on z=0.

    Mouthpiece side is +y (the outline is mirrored out of SVG's y-down).
    The faces are a strip between the two edges — matched point for point,
    with the degenerate triangle at each horn dropped — plus a wall quad
    per outline segment. Closed and consistently wound outward, so a slicer
    reads it as one watertight part. Returns [((x,y,z), (x,y,z), (x,y,z)), ...].
    """
    thickness_mm = float(thickness_mm)
    if not (0.0 < thickness_mm <= CRESCENT_MAX_THICKNESS_MM):
        raise ValueError(f"thickness must be above 0 and at most {CRESCENT_MAX_THICKNESS_MM:g} mm")
    outer, inner = tonehole_crescent_outline(geom, segments)
    outer = [(x, -y) for x, y in outer]
    inner = [(x, -y) for x, y in inner]
    n = len(outer) - 1
    faces = []
    for i in range(n):
        if i < n - 1:
            faces.append((outer[i], outer[i + 1], inner[i + 1]))
        if i > 0:
            faces.append((outer[i], inner[i + 1], inner[i]))

    def signed_area(a, b, c):
        return ((b[0] - a[0]) * (c[1] - a[1]) - (c[0] - a[0]) * (b[1] - a[1])) / 2.0

    # Wind the cap counter-clockwise seen from above (normal +z). Every strip
    # triangle has the same winding, so one test decides for all of them.
    if signed_area(*faces[0]) < 0:
        faces = [(a, c, b) for a, b, c in faces]
    loop = outer + inner[-2:0:-1]
    if sum(signed_area((0.0, 0.0), p, q) for p, q in zip(loop, loop[1:] + loop[:1])) < 0:
        loop.reverse()

    t = thickness_mm
    tris = []
    for a, b, c in faces:
        tris.append(((a[0], a[1], t), (b[0], b[1], t), (c[0], c[1], t)))
        tris.append(((a[0], a[1], 0.0), (c[0], c[1], 0.0), (b[0], b[1], 0.0)))
    for p, q in zip(loop, loop[1:] + loop[:1]):
        p0, q0 = (p[0], p[1], 0.0), (q[0], q[1], 0.0)
        p1, q1 = (p[0], p[1], t), (q[0], q[1], t)
        tris.append((p0, q0, q1))
        tris.append((p0, q1, p1))
    return tris


def _write_binary_stl(filename, triangles):
    """Binary STL, mm. The header must not begin with "solid" — some
    readers take that to mean ASCII STL."""
    with open(filename, 'wb') as f:
        f.write(b"Stohrer Sax Shop Companion".ljust(80, b" "))
        f.write(struct.pack('<I', len(triangles)))
        for a, b, c in triangles:
            ux, uy, uz = b[0] - a[0], b[1] - a[1], b[2] - a[2]
            vx, vy, vz = c[0] - a[0], c[1] - a[1], c[2] - a[2]
            nx, ny, nz = uy * vz - uz * vy, uz * vx - ux * vz, ux * vy - uy * vx
            length = math.sqrt(nx * nx + ny * ny + nz * nz) or 1.0
            f.write(struct.pack('<12fH', nx / length, ny / length, nz / length,
                                *a, *b, *c, 0))


def generate_tonehole_crescent_stl(entries, thickness_mm, filename):
    """Write a list of crescents as printable solids thickness_mm tall, one
    STL, laid out like the SVG (unnumbered: a print has no engrave layer).
    Returns the parts."""
    parts, _w, _h = layout_tonehole_crescents(entries, numbered=False)
    tris = []
    for p in parts:
        cx, cy = p['cx'], p['cy']
        # The solid is built mirrored (+y = mouthpiece side), so the sheet's
        # y-down offset goes in negated.
        for tri in tonehole_crescent_solid(p['geom'], thickness_mm):
            tris.append(tuple((x + cx, y - cy, z) for x, y, z in tri))
    _write_binary_stl(filename, tris)
    return parts


# ==========================================
# FEEDS & SPEEDS TESTER
# ==========================================

FEEDS_SPEEDS_SPACING_MM = 3.0      # edge-to-edge spacing between discs within a block
FEEDS_SPEEDS_SHEET_MARGIN_MM = 3.0  # margin from sheet edge to outermost discs

# When a test piece has a center hole (washer / shim), its ID can't sit at the
# center anymore — that's cut away. It moves into the lower ring. These bound
# the auto-fit so the number stays on solid annular material and stays legible.
FEEDS_SPEEDS_LABEL_MIN_FONT_MM = 2.0      # don't shrink the ID below this
FEEDS_SPEEDS_LABEL_RING_CLEARANCE_MM = 1.0  # total radial clearance (0.5mm each side)


def feeds_speeds_label_geometry(diameter_mm, inner_diameter_mm=0.0):
    """Return (label_dy_mm, font_size_mm) for a Speed & Power test disc's ID.

    label_dy_mm is how far the ID label is shifted toward the BOTTOM of the
    disc from its center, in mm:
      - Solid disc (inner_diameter_mm <= 0): 0.0 — the label stays centered and
        the font matches the historical formula exactly (no behavior change).
      - Washer (inner_diameter_mm > 0): the label moves into the lower ring,
        centered on the mid-annulus radius, with the font auto-fit to the ring
        width (floored at FEEDS_SPEEDS_LABEL_MIN_FONT_MM so it stays readable).

    gcode_engine (engraving strokes) and the preview dialog both call this so
    the drawn label and the cut label land in the same place.
    """
    solid_font = max(min(diameter_mm * 0.3, 5.0), 2.5)
    if not inner_diameter_mm or inner_diameter_mm <= 0:
        return 0.0, solid_font
    outer_r = diameter_mm / 2.0
    inner_r = inner_diameter_mm / 2.0
    annulus = outer_r - inner_r
    label_dy = (inner_r + outer_r) / 2.0  # mid-ring radius (toward the bottom)
    fit_font = annulus - FEEDS_SPEEDS_LABEL_RING_CLEARANCE_MM
    font = min(min(diameter_mm * 0.3, 5.0), fit_font)
    font = max(font, FEEDS_SPEEDS_LABEL_MIN_FONT_MM)
    return label_dy, font


def feeds_speeds_ring_fits_label(diameter_mm, inner_diameter_mm):
    """True if a holed disc's ring is wide enough to hold a legible ID label.

    Used by the UI to warn (not block) when the hole is so large the ID would
    have to overflow the ring. Mirrors feeds_speeds_label_geometry's fit math.
    """
    if not inner_diameter_mm or inner_diameter_mm <= 0:
        return True
    annulus = (diameter_mm - inner_diameter_mm) / 2.0
    return annulus - FEEDS_SPEEDS_LABEL_RING_CLEARANCE_MM >= FEEDS_SPEEDS_LABEL_MIN_FONT_MM


def _grid_pack_discs(diameter_mm, cols, rows, num_blocks, sheet_w_mm, sheet_h_mm,
                     spacing_mm=FEEDS_SPEEDS_SPACING_MM,
                     margin_mm=FEEDS_SPEEDS_SHEET_MARGIN_MM,
                     block_gap_mm=None):
    """
    Pack equal-diameter discs into a grid of blocks on a sheet.

    Layout: num_blocks side-by-side horizontally. Each block is a cols x rows
    grid with `spacing_mm` between disc edges. Blocks are separated by
    `block_gap_mm` (defaults to ~2.5 x spacing).

    Returns (positions, total_w_mm, total_h_mm) where positions is a list of
    (cx, cy) tuples in placement order: for block b in [0..num_blocks),
    for row r in [0..rows), for col c in [0..cols), append the disc center.
    The caller's matrix-expansion order must match this iteration order so
    the i-th matrix triple lands on the i-th position.

    Raises ValueError if the matrix doesn't fit, with the minimum required
    sheet size in the message.
    """
    cols = max(1, int(cols))
    rows = max(1, int(rows))
    num_blocks = max(1, int(num_blocks))
    if block_gap_mm is None:
        block_gap_mm = max(spacing_mm * 2.5, diameter_mm * 0.4)

    pitch = diameter_mm + spacing_mm
    block_w = cols * diameter_mm + max(cols - 1, 0) * spacing_mm
    total_w = (num_blocks * block_w
               + max(num_blocks - 1, 0) * block_gap_mm
               + 2 * margin_mm)
    total_h = rows * diameter_mm + max(rows - 1, 0) * spacing_mm + 2 * margin_mm

    if total_w > sheet_w_mm + 1e-6 or total_h > sheet_h_mm + 1e-6:
        raise ValueError(
            f"Test matrix doesn't fit on sheet. Need at least "
            f"{total_w:.1f} × {total_h:.1f} mm; got "
            f"{sheet_w_mm:.1f} × {sheet_h_mm:.1f} mm."
        )

    positions = []
    for block_idx in range(num_blocks):
        block_x0 = margin_mm + block_idx * (block_w + block_gap_mm)
        for row_idx in range(rows):
            cy = margin_mm + diameter_mm / 2 + row_idx * pitch
            for col_idx in range(cols):
                cx = block_x0 + diameter_mm / 2 + col_idx * pitch
                positions.append((cx, cy))
    return positions, total_w, total_h


def _min_feeds_speeds_sheet(diameter_mm, cols, rows, num_blocks,
                             spacing_mm=FEEDS_SPEEDS_SPACING_MM,
                             margin_mm=FEEDS_SPEEDS_SHEET_MARGIN_MM,
                             block_gap_mm=None):
    """Return (min_w_mm, min_h_mm) needed to fit the given matrix."""
    cols = max(1, int(cols))
    rows = max(1, int(rows))
    num_blocks = max(1, int(num_blocks))
    if block_gap_mm is None:
        block_gap_mm = max(spacing_mm * 2.5, diameter_mm * 0.4)
    block_w = cols * diameter_mm + max(cols - 1, 0) * spacing_mm
    min_w = (num_blocks * block_w
             + max(num_blocks - 1, 0) * block_gap_mm
             + 2 * margin_mm)
    min_h = rows * diameter_mm + max(rows - 1, 0) * spacing_mm + 2 * margin_mm
    return min_w, min_h


def feeds_speeds_linspace(start, end, stops):
    """Evenly-spaced integer values from start to end inclusive over `stops` points.

    Stops <= 1 returns a single-element list with `start` rounded.
    Start == end with stops > 1 returns a list of duplicates (caller is
    expected to decide if that's meaningful).
    """
    stops = max(1, int(stops))
    if stops == 1:
        return [int(round(start))]
    step = (end - start) / (stops - 1)
    return [int(round(start + i * step)) for i in range(stops)]


def build_feeds_speeds_matrix(speed_cfg, power_cfg, passes_cfg):
    """
    Expand three sweep configs into ordered (speed, power, passes) triples
    and a (cols, rows, num_blocks) grid shape.

    Each config is a dict with keys:
      'sweep' (bool), 'value' (number, used when not swept),
      'start', 'end' (numbers, used when swept), 'stops' (int).

    Iteration order (outermost → innermost) is passes, power, speed,
    matching _grid_pack_discs' (block, row, col) iteration so the i-th
    triple lands on the i-th packed position.

    Clamps: passes >= 1, power in [1, 100], speed >= 1, stops in [2, 10].
    Raises ValueError if any required number is missing or non-numeric.
    """
    def values_for(name, cfg, *, kind):
        try:
            if cfg.get('sweep'):
                start = float(cfg['start'])
                end = float(cfg['end'])
                stops = int(cfg.get('stops', 4))
                stops = max(2, min(10, stops))
                return feeds_speeds_linspace(start, end, stops)
            else:
                return [int(round(float(cfg['value'])))]
        except (KeyError, TypeError, ValueError) as exc:
            raise ValueError(f"{name}: {exc}")

    speeds = values_for("Speed", speed_cfg, kind='speed')
    powers = values_for("Power", power_cfg, kind='power')
    passes_list = values_for("Passes", passes_cfg, kind='passes')

    speeds = [max(1, s) for s in speeds]
    powers = [max(1, min(100, p)) for p in powers]
    passes_list = [max(1, p) for p in passes_list]

    triples = []
    for p_count in passes_list:
        for power in powers:
            for speed in speeds:
                triples.append((speed, power, p_count))

    return triples, len(speeds), len(powers), len(passes_list)




def polygon_anchor_vertex(points):
    """The vertex Frame & Cut treats as the material's bottom-left corner:
    the one nearest the bounding box's bottom-left, with Y up.

    The cut's G92 offset, "Try Auto Locate" and the polygon dialog's
    machine anchor must all name the same corner, so they all call this.
    Until v2.86 Auto Locate took the LEFTMOST vertex instead, which on a
    tilted scrap is often the top-left one: a 250 x 150 mm scrap turned
    2 degrees counter-clockwise sent the head 150 mm from where the frame
    and the cut assumed it was. Ties keep the first vertex in order."""
    xmin = min(p[0] for p in points)
    ymin = min(p[1] for p in points)
    return min(points,
               key=lambda p: (p[0] - xmin) ** 2 + (p[1] - ymin) ** 2)
