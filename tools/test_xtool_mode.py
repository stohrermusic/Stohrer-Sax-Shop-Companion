"""Options > xTool Compatibility Mode: every SVG written for xTool Studio.

What xTool Studio needs from a file was measured in the program itself
(docs/decisions/xtool-studio.md). This suite pins it on the written files,
Pad Maker and Tooling:

  - plain numbers inside the drawing, never "mm" (it read those 3.78x too big)
  - one group per part, so Smart nesting moves a pad whole
  - what is engraved is a solid shape, what is cut is a line, and there is no
    live text on a part
  - nothing engraved touches its cut line (its Auto-Ungroup keeps only what
    lies wholly inside an outline)
  - the cuts themselves are the ones the other modes write
  - G-code does not change, and with the tick off no file does

and drives the tick in both Options menus and the Done boxes.

The GUI part self-skips without a display. Isolated profile.
"""
import copy
import gettext
import math
import os
import re
import sys
import tempfile
import traceback
import xml.etree.ElementTree as ET

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, REPO)
_PROFILE = tempfile.mkdtemp(prefix="ssc-xtool-")
os.environ["SAXSHOP_CONFIG_DIR"] = _PROFILE

from i18n import init_translation  # noqa: E402
init_translation("en")

import box_guard  # noqa: E402
box_guard.install()

import numpy as np  # noqa: E402

import gcode_engine as ge  # noqa: E402
import svg_engine as se  # noqa: E402
from config import DEFAULT_SETTINGS, SIZING_PRESET_KEYS, get_engraving_settings_for_size  # noqa: E402

OUT = tempfile.mkdtemp(prefix="ssc-xtool-out-")
PADS = [{'size': s, 'qty': q} for s, q in
        ((7.0, 2), (8.5, 3), (10.0, 2), (12.0, 3), (17.0, 2), (18.5, 2), (25.5, 1), (42.0, 1))]
N_PADS = sum(p['qty'] for p in PADS)
MATERIALS = ("felt", "card", "leather", "exact_size")
NOTE = ("In xTool Studio: import the file, press Ungroup once, then Nest. "
        "Set the lines to Cut.")

results = []


def check(name, fn):
    try:
        if fn() is False:
            raise AssertionError("check returned False")
        box_guard.settle()
        print(f"  PASS  {name}")
        results.append(True)
    except Exception as e:
        print(f"  FAIL  {name}: {e}{box_guard.reset()}")
        traceback.print_exc()
        results.append(False)


def settings(xtool=True, **over):
    s = copy.deepcopy(DEFAULT_SETTINGS)
    s["xtool_mode"] = xtool
    s.update(over)
    return s


def tag(el):
    return el.tag.split('}')[-1]


def read(path):
    """(the root, its drawing children) of a written SVG."""
    root = ET.parse(path).getroot()
    return root, [el for el in root if tag(el) != "defs"]


def pad_file(material, s, name="pads", pads=PADS, w=260, h=220):
    path = os.path.join(OUT, f"{name}_{material}.svg")
    placed, zones, fixed, total = se.nest_with_zones(pads, material, w, h, s)
    assert fixed == total, f"the test list does not fit: {fixed} of {total}"
    se.generate_svg_from_placed(placed, material, w, h, path, 3.5, s, zones=zones)
    return path, placed, zones


def contours(d):
    """Every closed contour of a path of straight lines, as points."""
    out = []
    for piece in re.split(r"[Zz]", d):
        pts = [(float(x), float(y)) for x, y in
               re.findall(r"(-?\d+(?:\.\d+)?)[ ,]+(-?\d+(?:\.\d+)?)", piece)]
        if pts:
            out.append(pts)
    return out


def dense(contour, step=0.1):
    """The contour's points and more along its straight pieces, no further than step apart."""
    out = []
    for (ax, ay), (bx, by) in zip(contour, contour[1:] + contour[:1]):
        n = max(1, math.ceil(math.hypot(bx - ax, by - ay) / step))
        out += [(ax + (bx - ax) * i / n, ay + (by - ay) * i / n) for i in range(n)]
    return out


def against(points, poly):
    """For every point: whether it is inside the closed line, and how far from it."""
    p = np.asarray(points, float)[:, None, :]
    a = np.asarray(poly, float)
    b = np.roll(a, -1, axis=0)
    keep = np.any(a != b, axis=1)
    a, b = a[keep][None], b[keep][None]
    d = b - a
    t = np.clip(((p - a) * d).sum(2) / (d * d).sum(2), 0.0, 1.0)
    far = np.sqrt((((p - a) - t[..., None] * d) ** 2).sum(2)).min(1)
    spans = (a[..., 1] > p[..., 1]) != (b[..., 1] > p[..., 1])
    rise = np.where(d[..., 1] == 0, 1.0, d[..., 1])
    crosses = spans & (p[..., 0] < d[..., 0] * (p[..., 1] - a[..., 1]) / rise + a[..., 0])
    return crosses.sum(1) % 2 == 1, far


def all_inside(points, poly):
    return bool(against(points, poly)[0].all())


def none_inside(points, poly):
    return not against(points, poly)[0].any()


def is_solid(el):
    return el.get("fill") not in (None, "none")


def outline(el):
    """A cut line's points: a circle or a path."""
    if tag(el) == "circle":
        cx, cy, r = float(el.get("cx")), float(el.get("cy")), float(el.get("r"))
        return [(cx + r * math.cos(k * math.pi / 180), cy + r * math.sin(k * math.pi / 180)) for k in range(360)]
    return contours(el.get("d"))[0]


def no_units_inside(path):
    """Only the root's width and height may carry a unit."""
    text = open(path, encoding="utf-8").read()
    body = text[text.index(">", text.index("<svg")) + 1:]
    found = re.findall(r'="[^"]*\dmm[^"]*"', body)
    assert not found, f"{os.path.basename(path)}: lengths with a unit: {found[:3]}"


def one_pad(group, clear=0.4):
    """Check one pad's group; returns its (outline element, solids, other lines)."""
    assert tag(group) == "g", tag(group)
    shapes = list(group)
    assert not [e for e in shapes if tag(e) in ("text", "g")], [tag(e) for e in shapes]
    lines = [e for e in shapes if not is_solid(e)]
    solids = [e for e in shapes if is_solid(e)]
    for e in solids:
        assert e.get("stroke") == "none", "an engraved shape must have no line: it would be cut too"
    for e in lines:
        assert e.get("stroke") not in (None, "none")
    edge = outline(lines[0])
    if tag(lines[0]) == "path":     # darts: closer, and measured to their slanted sides
        clear = min(clear, 0.1)
    for e in solids:
        hits, far = against([p for c in contours(e.get("d")) for p in dense(c)], edge)
        assert hits.all(), "engraving outside the cut line"
        assert far.min() >= clear, f"engraving {far.min():.3f} mm from the cut line"
    for e in lines[1:]:
        assert all_inside(outline(e), edge)
    return lines[0], solids, lines[1:]


# ------------------------------------------------------------------ pads
def every_pad_is_one_clean_piece():
    for material in MATERIALS:
        path, placed, _zones = pad_file(material, settings())
        no_units_inside(path)
        root, parts = read(path)
        assert root.get("width") == "260mm" and root.get("viewBox") == "0 0 260 220"
        assert len(parts) == N_PADS == len(placed), f"{material}: {len(parts)} groups for {N_PADS} pads"
        numbered = 0
        for part, (size, _cx, _cy, r) in zip(parts, placed):
            _edge, solids, holes = one_pad(part)
            # The font rule of every mode: no number on a disc too small for it.
            font = get_engraving_settings_for_size(size, settings())["engraving_font_size"][material]
            assert len(solids) == int(font < r * 0.8), f"{material} {size}: {len(solids)} engraved shapes"
            numbered += len(solids)
            assert len(holes) == (1 if size >= 16.5 else 0), f"{material} {size}: {len(holes)} holes"
        assert numbered >= 5, f"{material}: only {numbered} numbers (the check would prove little)"
check("pads: one group each; the number a solid shape clear of the cut line; no text, no units, on every material",
      every_pad_is_one_clean_piece)


def darted_numbers_clear_the_darts():
    # Every dart shape and placement a number could be put at.
    for shape in (0.0, 0.5, 1.0):
        for value in (0.0, 0.5, 1.0, 2.5):
            for valley in (False, True):
                s = settings(dart_shape_factor=shape, darted_out_from_valley=valley)
                s["engraving_location"]["darted_leather"] = {"mode": "from_outside", "value": value}
                path, _placed, _z = pad_file("leather", s, "darts",
                                             [{'size': z, 'qty': 1} for z in (8.5, 10.0, 12.0, 15.5, 17.5)])
                for part in read(path)[1]:
                    edge, solids, _holes = one_pad(part)
                    assert tag(edge) == "path" and len(solids) == 1, (shape, value, tag(edge), len(solids))
check("darted leather: the number stays clear of the darts at every dart shape and placement",
      darted_numbers_clear_the_darts)


def the_cuts_are_the_ones_the_other_modes_write():
    def cuts(path):
        out = []
        for e in ET.parse(path).getroot().iter():
            if tag(e) == "circle":
                out.append(("circle",) + tuple(round(float(e.get(k)), 6) for k in ("cx", "cy", "r")) + (e.get("stroke"),))
            elif tag(e) == "path" and not is_solid(e):
                out.append(("path", e.get("d"), e.get("stroke")))
        return sorted(out)
    for material in MATERIALS:
        ours = cuts(pad_file(material, settings(), "on")[0])
        theirs = cuts(pad_file(material, settings(False, compatibility_mode=True), "off")[0])
        assert ours == theirs and len(ours) >= N_PADS, material
    s_on, s_off = settings(), settings(False, compatibility_mode=True)
    dies = [{'size': d, 'qty': 1} for d in (12.0, 25.5, 39.5, 45.0)]
    a, b = os.path.join(OUT, "da.svg"), os.path.join(OUT, "db.svg")
    se.generate_die_svg(dies, 300, 250, a, s_on)
    se.generate_die_svg(dies, 300, 250, b, s_off)
    assert cuts(a) == cuts(b)
    se.generate_holder_svg("both", a, s_on)
    se.generate_holder_svg("both", b, s_off)
    assert cuts(a) == cuts(b)
check("the cut lines and holes are exactly those of the unitless mode (pads, dies, holders)",
      the_cuts_are_the_ones_the_other_modes_write)


def a_number_that_is_clear_does_not_move():
    r = 20.0
    got = se.xtool_pad_number("42", 3.0, -12.0, lambda a: r, 0.5)
    ys = [y for c in got for _x, y in c]
    assert abs((min(ys) + max(ys)) / 2 + 12.0) < 0.05, "moved although it was clear"
    assert abs((max(ys) - min(ys)) - 3.0 * se.SVG_DIGIT_HEIGHT) < 0.1, "not as tall as the <text> digits"
    got = se.xtool_pad_number("42", 3.0, -19.8, lambda a: r, 0.5)
    far = max(math.hypot(x, y) for c in got for x, y in c)
    assert 19.4 < far <= 19.5 + 1e-6, f"moved by more than it had to: {far}"
    # Nothing fits at full size: centered and smaller, never outside.
    got = se.xtool_pad_number("107.5", 6.0, -3.0, lambda a: 4.0, 0.5)
    assert max(math.hypot(x, y) for c in got for x, y in c) <= 3.5 + 1e-6
check("a number stays where the settings put it, moves only as far as it must, and shrinks last",
      a_number_that_is_clear_does_not_move)


def locator_marks_engrave():
    for style in se.LOCATOR_STYLES:
        for dashed in (False, True):
            s = settings(locator_marks_enabled=True, darts_enabled=False,
                         locator_marks_style=style, locator_marks_dashed=dashed)
            path, placed, _z = pad_file("leather", s, "loc")
            color = s["layer_colors"]["leather_locator"]
            marked = 0
            for part, (size, _x, _y, _r) in zip(read(path)[1], placed):
                _edge, solids, lines = one_pad(part)
                assert all(e.get("stroke") != color for e in lines), "a locator mark drawn as a line would be cut"
                marks = [e for e in solids if e.get("fill") == color]
                marked += bool(marks)
                assert bool(marks) == (se.locator_mark_geometry(size, _r, s) is not None), size
            assert marked >= 4, f"{style}: only {marked} pads marked (the check would prove little)"
check("leather locator marks are solid shapes (engraved), never lines (cut)", locator_marks_engrave)


def a_zone_is_one_block():
    s = settings(zone_labels_enabled=True)
    path, placed, zones = pad_file("felt", s, "zones")
    parts = read(path)[1]
    assert len(zones) == 4, f"{len(zones)} blocks for the four sizes from 7.0 to 12.5 mm"
    blocks = [p for p in parts if any(tag(e) == "g" for e in p)]
    loose = [p for p in parts if p not in blocks]
    assert len(blocks) == len(zones), (len(blocks), len(zones))
    held = 0
    for block, zone in zip(blocks, zones):
        pads = [e for e in block if tag(e) == "g"]
        rest = [e for e in block if tag(e) != "g"]
        assert len(pads) == zone["qty"], (len(pads), zone["qty"])
        assert len(rest) == 2 and all(is_solid(e) and tag(e) == "path" for e in rest), "border and label must engrave"
        border = contours(rest[0].get("d"))
        assert len(border) == 2, "the border is a frame"
        for p in pads:
            edge, _solids, _h = one_pad(p)
            assert all_inside(outline(edge), border[1]), "a pad reaches over its block's border"
        held += len(pads)
    for p in loose:
        one_pad(p)
    assert held + len(loose) == N_PADS == len(placed), (held, len(loose))
check("a labeled zone is one group: its border, its label and its own pads", a_zone_is_one_block)


def adhesive_rings_are_all_cut():
    s = settings(adhesive_ring_enabled=True)
    path, placed, _z = pad_file("adhesive_ring", s, "ring")
    no_units_inside(path)
    parts = read(path)[1]
    assert len(parts) == len(placed) == N_PADS
    for p in parts:
        assert tag(p) == "g" and len(p) >= 2 and not [e for e in p if is_solid(e) or tag(e) == "text"]
check("adhesive rings: one group each, number and ring all lines (the number is cut, as always)",
      adhesive_rings_are_all_cut)


# --------------------------------------------------------------- tooling
def dies_and_holders():
    for mode in ("filled", "line"):
        s = settings()
        s["tooling_settings"]["engraving_mode"] = mode
        path = os.path.join(OUT, "dies.svg")
        placed = se.generate_die_svg([{'size': d, 'qty': 1} for d in (12.0, 25.5, 39.5, 45.0)], 300, 250, path, s)
        no_units_inside(path)
        parts = read(path)[1]
        assert len(parts) == len(placed) == 4
        for p in parts:
            edge, solids, inner = one_pad(p)
            assert len(inner) == 1 and len(solids) == 5, f"ring number, N, O, Y, cutout number: {len(solids)}"
            # Phil Noy's name: three letters, under the hole, in the ring.
            hole = outline(inner[0])
            letters = solids[1:4]
            for e in letters:
                pts = [q for c in contours(e.get("d")) for q in c]
                assert none_inside(pts, hole), "NOY must sit in the ring"
                assert min(y for _x, y in pts) > float(edge.get("cy")), "NOY sits opposite the size number"
        for variant, rings in (("large", 1), ("small", 1), ("both", 2)):
            se.generate_holder_svg(variant, path, s)
            no_units_inside(path)
            parts = read(path)[1]
            assert len(parts) == len(se._holder_pieces_for(variant, 6))
            credits = 0
            for p in parts:
                _edge, solids, _inner = one_pad(p)
                credits += len(solids) == len("DESIGNEDBYPHILNOY")
                assert len(solids) in (0, len("DESIGNEDBYPHILNOY")), len(solids)
            assert credits == rings, f"{variant}: the Phil Noy credit is on {credits} rings, not {rings}"
check("die inserts and holders: one group a piece; sizes, NOY and DESIGNED BY PHIL NOY as solid letters",
      dies_and_holders)


def the_solid_credit_is_the_engraved_one():
    # Same letters in the same place as the polylines of the other modes.
    lines = ge.get_filled_text_strokes_arc("DESIGNED BY PHIL NOY", 3.5, 50.0, 60.0, 38.75, math.pi / 2, 0.1, side='top')
    glyphs = ge.filled_text_contours_arc("DESIGNED BY PHIL NOY", 3.5, 50.0, 60.0, 38.75, math.pi / 2, 'top')
    a = [p for s in lines for p in s]
    b = [p for g in glyphs for c in g for p in c]
    for k in (0, 1):
        for pick in (min, max):
            assert abs(pick(p[k] for p in a) - pick(p[k] for p in b)) < 0.12
    assert len(glyphs) == len("DESIGNEDBYPHILNOY")
check("the solid credit covers the same letters in the same place as the filled engraving",
      the_solid_credit_is_the_engraved_one)


def crescents_and_kerf_test():
    path = os.path.join(OUT, "c.svg")
    entries = [dict(tonehole_d=20.0, percent=25.0, curve=75, qty=2), dict(tonehole_d=30.0, percent=40.0, curve=20, qty=1)]
    parts_info = se.generate_tonehole_crescent_svg(entries, path, settings())
    no_units_inside(path)
    parts = read(path)[1]
    assert len(parts) == len(parts_info) == 3
    for p in parts:
        assert [is_solid(e) for e in p] == [False, True], "a crescent and its number, in one group"
    se.generate_tonehole_crescent_svg(entries[:1], path, settings())
    assert [len(p) for p in read(path)[1]] == [1, 1], "one crescent twice: no numbers"
    se.generate_kerf_test_svg("Acrylic", path, settings())
    no_units_inside(path)
    circles = [e for e in read(path)[1] if tag(e) == "circle"]
    assert [2 * float(e.get("r")) for e in circles] == se.KERF_TEST_DIAMETERS
check("tonehole crescents keep their numbers in their group; the kerf test comes in at size", crescents_and_kerf_test)


def the_organizer_lies_down():
    for variant in ("upper", "lower"):
        path = os.path.join(OUT, "o.svg")
        se.generate_die_organizer_svg(variant, path, settings())
        root, kids = read(path)
        assert (root.get("width"), root.get("height"), root.get("viewBox")) == ("330mm", "230mm", "0 0 330 230")
        assert len(kids) == 1 and tag(kids[0]) == "g"
        a, b, c, d, e, f = (float(v) for v in re.findall(r"-?[\d.]+", kids[0].get("transform")))
        assert (a * d - b * c, a, d) == (1.0, 0.0, 0.0), "a quarter turn, not a mirror"
        source = ET.parse(se.die_organizer_asset_path(variant)).getroot()
        assert [(tag(x), x.attrib) for x in kids[0]] == [(tag(x), x.attrib) for x in source], "the drawing itself changed"
        x0, y0, w, h = (float(v) for v in source.get("viewBox").split())
        corners = [(a * x + c * y + e, b * x + d * y + f) for x in (x0, x0 + w) for y in (y0, y0 + h)]
        assert sorted(corners) == [(0.0, 0.0), (0.0, 230.0), (330.0, 0.0), (330.0, 230.0)], corners
        se.generate_die_organizer_svg(variant, path, settings(False))
        with open(path, "rb") as got, open(se.die_organizer_asset_path(variant), "rb") as want:
            assert got.read() == want.read(), "with the mode off it is the bundled drawing, byte for byte"
check("die organizer: the same drawing on its side, 330 x 230 mm; untouched with the mode off", the_organizer_lies_down)


# ------------------------------------------------------------ off, G-code
def off_changes_nothing():
    bare = settings()
    del bare["xtool_mode"]
    for material in MATERIALS + ("adhesive_ring",):
        for extra in ({}, {"zone_labels_enabled": True}, {"locator_marks_enabled": True, "darts_enabled": False}):
            a = pad_file(material, settings(False, **extra), "a")[0]
            b = pad_file(material, dict(copy.deepcopy(bare), **extra), "b")[0]
            text = open(a, encoding="utf-8").read()
            assert text == open(b, encoding="utf-8").read()
            assert "<g" not in text and "evenodd" not in text, f"{material}: xTool shapes with the mode off"
            assert material == "adhesive_ring" or "<text" in text
    assert DEFAULT_SETTINGS["xtool_mode"] is False, "off by default"
check("off (the default): no groups, no solid shapes, live text as always", off_changes_nothing)


def gcode_does_not_know_it():
    a, b = os.path.join(OUT, "a.gcode"), os.path.join(OUT, "b.gcode")
    for material in MATERIALS:
        placed = se.nest_pads(PADS, material, 260, 220, settings())
        ge.generate_gcode_from_placed(placed, material, 260, 220, a, 3.5, settings())
        ge.generate_gcode_from_placed(placed, material, 260, 220, b, 3.5, settings(False))
        with open(a) as fa, open(b) as fb:
            assert fa.read() == fb.read(), material
check("G-code is the same with the mode on", gcode_does_not_know_it)


def not_in_a_sizing_preset():
    assert "xtool_mode" not in SIZING_PRESET_KEYS, "loading a sizing preset would switch the mode off"
check("the mode is no part of a sizing preset", not_in_a_sizing_preset)


def words_translated():
    for lang in ("es", "de", "fr", "it"):
        tr = gettext.translation("saxshop", os.path.join(REPO, "locale"), languages=[lang])
        assert tr.gettext(NOTE) not in (NOTE, ""), lang
        # The buttons' names stay as xTool Studio's English shows them, so they can be found.
        for name in ("xTool Studio", "Ungroup", "Nest", "Cut"):
            assert name in tr.gettext(NOTE), (lang, name, tr.gettext(NOTE))
        assert tr.gettext("xTool Compatibility Mode") not in ("xTool Compatibility Mode", ""), lang
check("the menu tick and the Done line are translated in all four languages", words_translated)


# ------------------------------------------------------------------- GUI
def gui():
    import tkinter as tk
    try:
        root = tk.Tk()
    except tk.TclError as e:
        print(f"  (GUI checks skipped: no display: {e})")
        return
    root.withdraw()
    import config
    import main as main_mod
    app = main_mod.PadSVGGeneratorApp(root)
    boxes = []

    main_mod.filedialog.asksaveasfilename = lambda **k: os.path.join(OUT, k.get("initialfile") or "out.svg")
    main_mod.filedialog.askdirectory = lambda **k: OUT
    for name in ("showinfo", "showwarning", "showerror"):
        setattr(main_mod.messagebox, name, lambda title, msg, _n=name, **k: boxes.append((_n, str(msg))))
    app._show_kerf_instructions = lambda name: None

    def menu(bar, label):
        """The Options menu of a menu bar and the index of an entry in it."""
        cascade = next(bar.nametowidget(bar.entrycget(i, "menu")) for i in range(bar.index("end") + 1)
                       if bar.type(i) == "cascade" and bar.entrycget(i, "label") == "Options")
        at = [i for i in range(cascade.index("end") + 1)
              if cascade.type(i) != "separator" and cascade.entrycget(i, "label") == label]
        assert len(at) == 1, f"{label}: {len(at)} entries"
        return cascade, at[0]

    def the_tick():
        pad, i = menu(app.pad_menu, "xTool Compatibility Mode")
        tool, j = menu(app.tooling_menu, "xTool Compatibility Mode")
        assert pad.type(i) == tool.type(j) == "checkbutton"
        assert app.xtool_mode_var.get() is False and app.settings["xtool_mode"] is False
        pad.invoke(i)
        assert app.settings["xtool_mode"] is True and config.load_settings()["xtool_mode"] is True, "not saved"
        tool.invoke(j)      # the same tick, seen from the other tab
        assert app.settings["xtool_mode"] is False and config.load_settings()["xtool_mode"] is False
    check("Options > xTool Compatibility Mode: one tick on both tabs, saved at the click", the_tick)

    def pad_form():
        app.settings["units"] = "mm"
        app.settings["show_engraving_warning"] = False
        app.preview_var.set(False)
        app.scrap_mode_var.set(False)
        app.pad_entry.delete("1.0", tk.END)
        app.pad_entry.insert("1.0", "20 x 3\n30 x 2")
        for entry, value in ((app.width_entry, "200"), (app.height_entry, "150"), (app.filename_entry, "xt")):
            entry.delete(0, tk.END)
            entry.insert(0, value)
        for m, v in app.material_vars.items():
            v.set(m == "felt")

    def crescent_form():
        app.crescent_list.clear()
        app.crescent_tonehole_var.set("43")
        app.crescent_percent_var.set("20")
        app.crescent_thickness_var.set("2.0")

    def die_form():
        app.die_scrap_var.set(False)
        app.die_units_var.set("mm")
        app.die_width_var.set("300")
        app.die_height_var.set("300")
        app.die_size_entry.delete("1.0", tk.END)
        app.die_size_entry.insert("1.0", "30, 42")
        app.holder_units_var.set("mm")
        app.holder_width_var.set("300")
        app.holder_height_var.set("300")
        app.holder_variant_var.set("small")

    def said(fn):
        del boxes[:]
        fn()
        root.update()
        assert [b[0] for b in boxes] == ["showinfo"], boxes
        return boxes[0][1]

    def set_mode(on):
        app.xtool_mode_var.set(on)
        app._on_xtool_mode_changed()

    def the_done_boxes():
        pad_form()
        die_form()
        crescent_form()
        svg = (app.on_generate_svg, app._on_generate_die_svg, app._on_generate_holder_svg, app._on_generate_crescent_svg)
        for on in (True, False):
            set_mode(on)
            for fn in svg:
                msg = said(fn)
                assert msg.endswith("\n\n" + NOTE) is on and msg.count(NOTE) == int(on), (fn.__name__, on, msg)
        set_mode(True)
        assert NOTE not in said(lambda: app._generate_crescent("stl")), "an STL is printed, not cut"
        assert NOTE not in said(app._on_generate_die_gcode), "G-code is not for xTool Studio"
        # What the button wrote is an xTool file.
        said(app.on_generate_svg)
        parts = read(os.path.join(OUT, "xt_felt.svg"))[1]
        assert len(parts) == 5 and all(tag(p) == "g" for p in parts), [tag(p) for p in parts]
        for p in parts:
            one_pad(p)
    check("the Done box says what to do in xTool Studio, on SVGs only and with the mode on only", the_done_boxes)

    def an_import_sets_the_tick():
        app.settings["xtool_mode"] = True
        app.xtool_mode_var.set(False)
        app.refresh_widgets_from_settings()
        assert app.xtool_mode_var.get() is True
        set_mode(False)
    check("importing settings from a folder sets the tick", an_import_sets_the_tick)

    root.destroy()


gui()
print(f"\n{sum(results)}/{len(results)} passed")
sys.exit(0 if results and all(results) else 1)
