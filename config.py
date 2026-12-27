import os
import sys
import json
import copy
import shutil
import ssl
import logging
import logging.handlers
# NOTE: tkinter is imported lazily inside the functions that show dialogs.
# This file is imported by the pure engines (svg_engine, gcode_engine), which
# must stay importable in headless environments (tests, CI) without tkinter.


def get_dart_settings_for_size(pad_size, settings):
    """Return dart settings dict for the given pad size, or None if no stars.

    In universal mode: returns global dart settings if darts_enabled and pad_size < threshold.
    In range mode: finds matching range (min_size <= pad_size <= max_size), returns it or None.
    """
    if not settings.get("darts_enabled", True):
        return None

    mode = settings.get("dart_range_mode", "universal")

    if mode == "range":
        for r in settings.get("dart_ranges", []):
            if r["min_size"] <= pad_size <= r["max_size"]:
                return r
        return None
    else:  # universal
        threshold = settings.get("dart_threshold", 18.0)
        if pad_size < threshold:
            return {
                "overwrap": settings.get("dart_overwrap", 0.5),
                "wrap_bonus": settings.get("dart_wrap_bonus", 0.75),
                "frequency_multiplier": settings.get("dart_frequency_multiplier", 1.0),
                "shape_factor": settings.get("dart_shape_factor", 0.5),
                "engraving_on": settings.get("dart_engraving_on", True),
                "engraving_loc": settings.get("dart_engraving_loc", {"mode": "from_outside", "value": 2.5}),
            }
        return None


def get_sizing_for_size(pad_size, settings):
    """Return sizing dict for the given pad size.

    In range mode: finds matching range, or falls back to universal.
    In universal mode: returns the global sizing settings.
    """
    if settings.get("sizing_range_mode", "universal") == "range":
        for r in settings.get("sizing_ranges", []):
            if r["min_size"] <= pad_size <= r["max_size"]:
                return r
    return {
        "felt_offset": settings.get("felt_offset", 0.75),
        "card_to_felt_offset": settings.get("card_to_felt_offset", 0.5),
        "leather_wrap_multiplier": settings.get("leather_wrap_multiplier", 1.0),
        "min_hole_size": settings.get("min_hole_size", 16.5),
        "felt_thickness": settings.get("felt_thickness", 3.175),
        "felt_thickness_unit": settings.get("felt_thickness_unit", "mm"),
    }


def get_engraving_settings_for_size(pad_size, settings):
    """Return engraving on/off and font sizes for the given pad size.

    In range mode: finds matching range, or falls back to universal.
    In universal mode: returns the global engraving settings.
    """
    if settings.get("engraving_settings_range_mode", "universal") == "range":
        for r in settings.get("engraving_settings_ranges", []):
            if r["min_size"] <= pad_size <= r["max_size"]:
                return r
    return {
        "engraving_on": settings.get("engraving_on", True),
        "engraving_font_size": settings.get("engraving_font_size", {
            "felt": 3.0, "card": 3.0, "leather": 3.0, "exact_size": 3.0
        }),
    }


def get_engraving_placement_for_size(pad_size, settings):
    """Return engraving placement (location per material) for the given pad size.

    In range mode: finds matching range, or falls back to universal.
    In universal mode: returns the global engraving location settings.
    """
    if settings.get("engraving_placement_range_mode", "universal") == "range":
        for r in settings.get("engraving_placement_ranges", []):
            if r["min_size"] <= pad_size <= r["max_size"]:
                return r
    return {
        "engraving_location": settings.get("engraving_location", DEFAULT_SETTINGS.get("engraving_location")),
    }


def get_ssl_context():
    """An SSL context that verifies the server, for the three "Import Matt's..."
    downloads from stohrermusic.com.

    certifi's bundle first: every build ships it (the Intel Mac build since
    2026-11-10; a frozen interpreter's OpenSSL looks for its bundle at the
    build machine's path, which a user's Mac does not have, and Python on
    macOS never reads the Keychain), then the system's default certificates.
    If neither yields a certificate authority to verify against, raise: the
    callers show their download-failed message with the reason. Until
    2026-11-10 a third step turned verification off (check_hostname False,
    CERT_NONE) when the default certificates could not be loaded, which
    silently defeated HTTPS for those downloads. No code path may return an
    unverified context: tools/test_tls_context.py gates it, and the frozen-
    build probe (--selftest) checks the shipped bundle through
    assert_tls_ready().
    """
    log = logging.getLogger(__name__)
    try:
        import certifi
        ctx = ssl.create_default_context(cafile=certifi.where())
        if ctx.get_ca_certs():
            return ctx
        log.warning("certifi's certificate bundle at %s holds no certificates; trying the system's",
                    certifi.where())
    except ImportError:
        pass
    except OSError as e:  # ssl.SSLError is an OSError: a bundle that is missing or unreadable
        log.warning("certifi's certificate bundle could not be used: %s", e)
    ctx = ssl.create_default_context()  # loads the system's default certificates
    if not ctx.get_ca_certs():
        raise OSError("no certificate authorities are available to verify the server's certificate")
    return ctx


def assert_tls_ready():
    """The frozen-build probe's TLS check, with no network: the context the
    web data imports use verifies the server and has certificate authorities
    loaded. Returns how many. On the Intel Mac build this is the only check
    that certifi's bundle was packed and is found (nobody here has one)."""
    ctx = get_ssl_context()
    if ctx.verify_mode != ssl.CERT_REQUIRED or not ctx.check_hostname:
        raise AssertionError("the web-import SSL context does not verify the server")
    n_ca = len(ctx.get_ca_certs())
    if n_ca == 0:
        raise AssertionError("the web-import SSL context has no certificate authorities")
    return n_ca

# ==========================================
# PLATFORM-SPECIFIC CONFIG DIRECTORY
# ==========================================

APP_NAME = "StohrerSaxShopCompanion"


def rescan_input_devices():
    """Have PortAudio look for audio devices again. It lists them once, when
    it is initialised, so a microphone plugged in after the app started was
    not offered until a restart (Matt, 2026-11-12: "my usb mic is plugged in
    ... but the ssc (exe) shows only the built in mic").

    Only with no stream open: every stream is invalid afterwards, and every
    device index may have changed (main._rescan_audio_devices stops and
    restarts the engines round it). True when it was done."""
    try:
        import sounddevice as sd
        sd._terminate()
        sd._initialize()
        return True
    except Exception as e:
        logging.getLogger("ssc.audio").warning("audio device rescan failed: %s", e)
        return False


def set_input_device(settings, index, devices=None):
    """Store the user's choice of input device: its index and, since the
    index moves when devices come and go, its name. None is the system
    default."""
    name = None
    if index is not None:
        for i, n in (get_input_devices() if devices is None else devices):
            if i == index:
                name = n
                break
    settings["audio_input_device"] = index
    settings["audio_input_device_name"] = name


def input_device_for(settings, devices=None):
    """The index to open for the user's chosen input device, or None for the
    system default.

    The device is found by its saved name, wherever it is in the list now,
    and the saved index is brought up to date. A named device that is not
    connected gives None (the system default) and the choice is kept for
    when it is back. A profile with an index and no name (before
    2026-11-12) keeps its index and adopts the name found there."""
    index = settings.get("audio_input_device")
    if index is None:
        return None
    name = settings.get("audio_input_device_name")
    if devices is None:
        devices = get_input_devices()
    if name:
        for i, n in devices:
            if n == name:
                settings["audio_input_device"] = i
                return i
        return None
    for i, n in devices:
        if i == index:
            settings["audio_input_device_name"] = n
            break
    return index


def get_input_devices():
    """Return list of (device_index, device_name) for usable audio input devices.

    Filters out:
    - Bluetooth headsets (too low sample rate for audio analysis)
    - Windows sound mapper duplicates
    - Devices that can't do 44100 Hz
    """
    try:
        import sounddevice as sd
        devices = []
        seen_names = set()
        for i, d in enumerate(sd.query_devices()):
            if d['max_input_channels'] <= 0:
                continue

            name = d['name']
            name_lower = name.lower()

            # Skip Bluetooth headsets (HSP/HFP = 16kHz, useless for analysis)
            if 'bluetooth' in name_lower or 'hands-free' in name_lower:
                continue
            if 'bthhfenum' in name_lower:
                continue

            # Skip Windows sound mapper duplicates
            if 'sound mapper' in name_lower:
                continue
            if 'primary sound' in name_lower:
                continue

            # Skip if sample rate too low
            if d.get('default_samplerate', 0) < 44100:
                continue

            # Deduplicate (same device from different host APIs)
            # Normalize by taking just the meaningful part of the name
            clean_name = name.strip()
            # Windows often appends truncated driver names — dedupe on first 30 chars
            dedup_key = clean_name[:30].strip()
            if dedup_key in seen_names:
                continue
            seen_names.add(dedup_key)

            devices.append((i, clean_name))
        return devices
    except Exception:
        return []
APP_VERSION = "3.01"

def _detect_build_date():
    # In a PyInstaller-frozen build, the exe's mtime is the build time —
    # preserved across zip/installer copies on all three platforms.
    # Falls back to the manual date when running from source.
    manual = "2026-11-26"
    if getattr(sys, 'frozen', False):
        try:
            import datetime
            mtime = os.path.getmtime(sys.executable)
            return datetime.date.fromtimestamp(mtime).isoformat()
        except Exception:
            pass
    return manual

APP_BUILD_DATE = _detect_build_date()

def get_config_dir():
    """
    Returns the platform-appropriate config directory.
    - Windows: %APPDATA%/StohrerSaxShopCompanion/
    - macOS: ~/Library/Application Support/StohrerSaxShopCompanion/
    - Linux: ~/.config/StohrerSaxShopCompanion/ (respects XDG_CONFIG_HOME)

    SAXSHOP_CONFIG_DIR overrides all of the above. It exists for tests and
    CI: a suite can point the app at a prepared profile (e.g. toner
    unlocked) without touching the user's real settings. Must be set
    before config is imported, since the file paths are module constants.
    """
    override = os.environ.get('SAXSHOP_CONFIG_DIR')
    if override:
        return override
    if sys.platform == 'win32':
        base = os.environ.get('APPDATA', os.path.expanduser('~'))
        config_dir = os.path.join(base, APP_NAME)
    elif sys.platform == 'darwin':
        config_dir = os.path.join(os.path.expanduser('~'), 'Library', 'Application Support', APP_NAME)
    else:  # Linux and other Unix-like
        base = os.environ.get('XDG_CONFIG_HOME', os.path.join(os.path.expanduser('~'), '.config'))
        config_dir = os.path.join(base, APP_NAME)

    return config_dir


def ensure_config_dir():
    """Create the config directory if it doesn't exist."""
    config_dir = get_config_dir()
    if not os.path.exists(config_dir):
        os.makedirs(config_dir, exist_ok=True)
    return config_dir


LOG_FILE = None  # Set by setup_logging()

# The app logs WARNING and up, except these loggers, which log INFO: the
# laser streamer, the camera module, the machine/calibration UI and the
# startup line naming every library version. Their INFO lines are the
# diagnostics for "the laser / camera did something odd on a machine we
# can't see" -- and until 2026-10-15 every one of them was silently
# dropped, because only the root level was set (a logger with no level of
# its own inherits WARNING). A child logger's own level is what filters
# it; the root handler then writes whatever reaches it.
INFO_LOGGERS = ("falcon_sender", "camera_capture", "ssc.machine",
                "ssc.startup")
LOG_MAX_BYTES = 2_000_000


def setup_logging():
    """Set up file logging for error diagnostics.

    Log file goes in the config directory. Rotates at LOG_MAX_BYTES, keeps
    1 backup. Returns the log file path.
    """
    global LOG_FILE
    config_dir = ensure_config_dir()
    LOG_FILE = os.path.join(config_dir, "app.log")

    logger = logging.getLogger()
    logger.setLevel(logging.WARNING)
    for name in INFO_LOGGERS:
        logging.getLogger(name).setLevel(logging.INFO)

    # Rotating file handler, 1 backup. 2 MB holds a whole camera
    # calibration session plus a few dozen laser jobs.
    handler = logging.handlers.RotatingFileHandler(
        LOG_FILE, maxBytes=LOG_MAX_BYTES, backupCount=1, encoding='utf-8')
    handler.setFormatter(logging.Formatter(
        '%(asctime)s [%(levelname)s] %(message)s', datefmt='%Y-%m-%d %H:%M:%S'))
    logger.addHandler(handler)

    # Log app startup at WARNING level so it always appears
    logging.warning("App starting — version %s", APP_VERSION)
    return LOG_FILE


# (label, import name, distribution name) for log_runtime_versions.
_VERSIONED_LIBS = (
    ("numpy", "numpy", "numpy"),
    ("Pillow", "PIL", "Pillow"),
    ("OpenCV", "cv2", "opencv-python"),
    ("sounddevice", "sounddevice", "sounddevice"),
    ("pyserial", "serial", "pyserial"),
    ("svgwrite", "svgwrite", "svgwrite"),
    ("tuner_render", "tuner_render", "tuner_render"),
)


def runtime_versions():
    """Python, OS and library versions this copy of the app is running.

    A library already imported reports its own ``__version__`` (in a
    frozen build that is the bundled copy, which is the point); one not
    imported yet is read from its installed metadata WITHOUT importing it,
    so startup doesn't pay for OpenCV. PyInstaller doesn't always bundle
    that metadata, so a library the app hasn't loaded can show "not
    loaded" in a frozen build -- camera_capture logs OpenCV's version
    itself when it imports it."""
    import platform
    out = {
        "python": platform.python_version(),
        "os": platform.platform(),
        "frozen": bool(getattr(sys, "frozen", False)),
    }
    try:
        import tkinter
        out["Tk"] = str(tkinter.TkVersion)
    except Exception:
        out["Tk"] = "unavailable"
    for label, module, dist in _VERSIONED_LIBS:
        mod = sys.modules.get(module)
        ver = getattr(mod, "__version__", None) if mod is not None else None
        if ver is None:
            try:
                from importlib.metadata import version
                ver = version(dist)
            except Exception:
                ver = "not loaded" if mod is None else "unknown version"
        out[label] = str(ver)
    return out


def log_runtime_versions(root=None):
    """One INFO line in app.log naming every version (see runtime_versions).
    Before v2.86 the only way to learn which OpenCV a release bundled was
    its CI build log -- and those expire."""
    v = runtime_versions()
    if root is not None:
        try:
            v["Tk"] = str(root.tk.call("info", "patchlevel"))
        except Exception:
            pass
    logging.getLogger("ssc.startup").info(
        "runtime: %s", ", ".join(f"{k} {val}" for k, val in v.items()))


def get_log_file():
    """Return the path to the log file."""
    return LOG_FILE


def migrate_legacy_files():
    """
    Migrate config files from old location (CWD) to new platform-specific location.
    This preserves backward compatibility for existing users.
    """
    config_dir = ensure_config_dir()
    legacy_files = [
        "pad_presets.json",
        "key_height_library.json",
        "app_settings.json",
        "screw_specs.json",
        "tone_profiles.json",
        "toner_data.json",
    ]

    migrated = []
    for filename in legacy_files:
        legacy_path = os.path.join(os.getcwd(), filename)
        new_path = os.path.join(config_dir, filename)

        # Only migrate if legacy file exists and new file doesn't
        if os.path.exists(legacy_path) and not os.path.exists(new_path):
            try:
                shutil.copy2(legacy_path, new_path)
                migrated.append(filename)
            except Exception as e:
                print(f"Warning: Could not migrate {filename}: {e}")

    if migrated:
        print(f"Migrated config files to {config_dir}: {', '.join(migrated)}")

    return migrated


# Run migration on module load
_migrated_files = migrate_legacy_files()


def find_config_files_in_directory(directory):
    """Returns list of config filenames found in the specified directory."""
    config_files = [
        "app_settings.json",
        "pad_presets.json",
        "sizing_presets.json",
        "key_height_library.json",
        "screw_specs.json",
        "toner_data.json",
        "tone_profiles.json",
    ]
    found = []
    for filename in config_files:
        if os.path.exists(os.path.join(directory, filename)):
            found.append(filename)
    return found


def import_config_files(source_dir, filenames):
    """Copy specified config files from source_dir to the app's config directory."""
    config_dir = ensure_config_dir()
    for filename in filenames:
        src = os.path.join(source_dir, filename)
        dst = os.path.join(config_dir, filename)
        shutil.copy2(src, dst)


# ==========================================
# CONSTANTS & FILE PATHS
# ==========================================

_CONFIG_DIR = get_config_dir()
PAD_PRESET_FILE = os.path.join(_CONFIG_DIR, "pad_presets.json")
KEY_PRESET_FILE = os.path.join(_CONFIG_DIR, "key_height_library.json")
SETTINGS_FILE = os.path.join(_CONFIG_DIR, "app_settings.json")
SCREW_SPECS_FILE = os.path.join(_CONFIG_DIR, "screw_specs.json")
TONER_DATA_FILE = os.path.join(_CONFIG_DIR, "toner_data.json")
SIZING_PRESET_FILE = os.path.join(_CONFIG_DIR, "sizing_presets.json")
GCODE_PRESET_FILE = os.path.join(_CONFIG_DIR, "gcode_presets.json")
JOB_HISTORY_FILE = os.path.join(_CONFIG_DIR, "job_history.json")

# How many past jobs to keep. Each entry is small (a pad list plus a
# handful of scalars), so a few hundred costs well under a megabyte and
# covers a busy shop for a long time.
JOB_HISTORY_LIMIT = 300

# Settings keys captured by a sizing-rules preset (everything in the
# Options > Sizing Rules dialog).
SIZING_PRESET_KEYS = (
    # Sizing
    "units", "felt_offset", "card_to_felt_offset", "leather_wrap_multiplier",
    "min_hole_size", "felt_thickness", "felt_thickness_unit",
    "sizing_range_mode", "sizing_ranges",
    # Darts
    "darts_enabled", "dart_range_mode", "dart_threshold", "dart_overwrap",
    "dart_wrap_bonus", "dart_frequency_multiplier", "dart_shape_factor",
    "dart_ranges", "dart_engraving_on",
    # Engraving
    "engraving_on", "engraving_font_size",
    "engraving_settings_range_mode", "engraving_settings_ranges",
    "engraving_location",
    "engraving_placement_range_mode", "engraving_placement_ranges",
    "darted_out_from_valley",
    # Labeled zones (lives in this dialog). Only the three user-facing
    # fields — gutter / border / label font are global tuning constants
    # with no UI, so they aren't part of a preset.
    "zone_labels_enabled", "zone_label_min_size", "zone_label_max_size",
    # Export compatibility (lives in this dialog)
    "compatibility_mode",
    # Leather locator marks (lives in this dialog)
    "locator_marks_enabled", "locator_marks_min_size", "locator_marks_max_size",
    "locator_marks_style", "locator_marks_dashed",
    # Adhesive rings (lives in this dialog)
    "adhesive_ring_enabled", "adhesive_ring_trim_mm",
)


def settings_to_sizing_preset(settings):
    """Pull just the sizing-preset keys out of a full settings dict.

    Used to bootstrap a Default preset on first run when the preset
    library is empty, so we can guarantee at least one preset exists.
    """
    out = {}
    for key in SIZING_PRESET_KEYS:
        if key in settings:
            out[key] = copy.deepcopy(settings[key])
    return out


def normalize_sizing_preset(preset):
    """Fill in any SIZING_PRESET_KEYS a stored preset predates.

    Presets are compared by exact value against a form snapshot to name the
    active one, so every time a key is ADDED to SIZING_PRESET_KEYS, every
    already-saved preset would stop matching and the dropdown would go
    blank. Backfilling from DEFAULT_SETTINGS is also the right meaning: a
    preset saved before a feature existed should read as that feature's
    default (e.g. labeled zones off).

    Unknown extra keys are dropped, so a preset written by a newer version
    doesn't poison comparison on an older one.
    """
    out = {}
    for key in SIZING_PRESET_KEYS:
        if key in preset:
            out[key] = copy.deepcopy(preset[key])
        elif key in DEFAULT_SETTINGS:
            out[key] = copy.deepcopy(DEFAULT_SETTINGS[key])
    return out


# Settings keys captured by a per-material G-code preset (one material's
# block inside settings["gcode_settings"]).
GCODE_PRESET_KEYS = (
    "engraving_mode",
    "engraving_speed", "engraving_power", "engraving_passes",
    "filled_engraving_speed", "filled_engraving_power", "filled_engraving_passes",
    "filled_line_spacing",
    "hole_speed", "hole_power", "hole_passes",
    "cut_speed", "cut_power", "cut_passes",
    "kerf_width",
    "air_assist_engraving", "air_assist_filled_engraving",
    "air_assist_hole", "air_assist_cut",
)

# All materials a G-code preset can be saved/loaded for. Top-level keys
# in gcode_presets.json. Kept in sync with DEFAULT_SETTINGS["gcode_settings"].
GCODE_PRESET_MATERIALS = ("felt", "card", "leather", "acrylic", "basswood",
                          "adhesive_ring", "cork")

# The materials the Tooling tab works in (its G-code settings dialog, and
# the Tonehole Crescent and Die Organizer material choices). Cork is a
# Tooling material only: it is not offered on the Pad Maker.
TOOLING_GCODE_MATERIALS = ("acrylic", "basswood", "cork")

# Materials that are only ever cut: no engraving and no center hole, so
# their gcode_settings block (and their presets) carry just the cut keys.
# The adhesive ring's number is traced on its cut layer, at the cut
# settings, which is why it has no engraving block of its own.
GCODE_CUT_ONLY_MATERIALS = ("adhesive_ring",)
GCODE_CUT_ONLY_KEYS = (
    "cut_speed", "cut_power", "cut_passes", "kerf_width", "air_assist_cut",
)


def presets_in_file(data, is_preset):
    """The presets a preset file holds, by name. An export is flat; a copy of the program's own
    library file has the libraries around them, and those come out as the export writes them,
    "[library] name". What is not a preset is left out; a file with none raises TypeError."""
    found = {}
    for name, value in data.items() if isinstance(data, dict) else ():
        if is_preset(value):
            found[name] = value
        elif isinstance(value, dict):
            found.update({f"[{name}] {inner}": v for inner, v in value.items() if is_preset(v)})
    if data and not found:
        raise TypeError("File is not a valid preset dictionary.")
    return found


def file_name_part(text):
    """`text` as part of a file name: what the system does not allow in one becomes "-". Windows took
    "Bari: low" as an empty file called "Bari" and a stream nobody sees, and "a/b" is a folder."""
    bad = '<>:"/\\|?*' if sys.platform == "win32" else "/"
    return "".join("-" if c in bad or ord(c) < 32 else c for c in text)


def unusable_laser_operations(mat_settings, operations=("engraving", "filled_engraving", "hole", "cut")):
    """The operations of a material's G-code settings whose numbers no laser can run: a speed of 0
    or less (written as F0 or F-100, which stops the job with an error) or a power outside 0-100."""
    bad = []
    for op in operations:
        if f"{op}_speed" not in mat_settings:       # adhesive rings are only cut
            continue
        try:
            fine = float(mat_settings[f"{op}_speed"]) > 0 and 0 <= float(mat_settings.get(f"{op}_power", 0)) <= 100
        except (TypeError, ValueError):
            fine = False
        if not fine:
            bad.append(op)
    return bad


def engraving_is_set(speed, power):
    """True when an engraving speed and power are usable.

    0 for either means "not set": cork ships that way on purpose, because
    nobody has an engraving value for it and Matt wanted no guess in there
    (2026-11-09). A generator must never write a zero feed (Grbl rejects
    F0) or trace an engraving at S0, so the Tooling generators that
    engrave with the chosen material (crescent list numbers, kerf test
    labels, Speed & Power IDs) skip the engraving when this is False, still
    write the cuts, and the tab tells the user (ENGRAVING_NOT_SET notices
    in tooling_tab.py). Anything that isn't a number counts as not set.
    """
    try:
        return float(speed) > 0 and float(power) > 0
    except (TypeError, ValueError):
        return False


def gcode_preset_keys_for(material):
    """The G-code preset keys one material's block holds."""
    if material in GCODE_CUT_ONLY_MATERIALS:
        return GCODE_CUT_ONLY_KEYS
    return GCODE_PRESET_KEYS

# Sane ceiling for the framing S value: 30 = 3%. Framing is a positioning
# preview, not a cut — anything approaching real engraving power would mark
# the material the user is trying to line up. The ceiling is enforced when
# the value is READ, not just in the dialog, so a config written under an
# older, higher cap can't quietly frame at a marking power.
FRAMING_POWER_S_MAX = 30


def get_framing_power_s(material, settings):
    """Grbl S value to frame with for this material (0-1000 scale).

    Falls back to the global ``laser_framing_power_s`` for materials with
    no entry (e.g. 'exact_size', which the per-material dict doesn't
    cover) and for configs written before the dict existed. The result is
    always clamped to 0..FRAMING_POWER_S_MAX.
    """
    fallback = settings.get("laser_framing_power_s", 10)
    by_mat = settings.get("laser_framing_power_by_material")
    if not isinstance(by_mat, dict):
        value = fallback
    else:
        try:
            value = int(by_mat.get(material, fallback))
        except (TypeError, ValueError):
            value = fallback
    try:
        return max(0, min(int(value), FRAMING_POWER_S_MAX))
    except (TypeError, ValueError):
        return min(10, FRAMING_POWER_S_MAX)


def migrate_analyzer_tab(settings):
    """The Analyzer tab is on by default since 2026-11-10 (it was the Toner, hidden
    until the beta terms were accepted). Run once per settings file, at startup:
    a user who never unlocked the toner had its tab forced hidden, so for them the
    new default applies; a user who had unlocked it and hid it chose that, and
    keeps it. The terms (`toner_unlocked`) go on gating the Harmonics switch.
    Returns True when it ran. Nothing is written here: the flag reaches the disk
    with the next regular save (on exit, Feature Set, a dialog's OK), so building
    the app, `--selftest`, `--tour` and the suites write nothing (the first version
    saved at once and `test_adhesive_ring_upgrade` caught it)."""
    if settings.get("analyzer_tab_shown_v3"):
        return False
    visible = settings.setdefault("visible_tabs", {})
    if not settings.get("toner_unlocked") and visible.get("Toner") is False:
        visible["Toner"] = True
    settings["analyzer_tab_shown_v3"] = True
    return True


def material_settings_to_gcode_preset(mat_settings):
    """Pull just the G-code preset keys out of one material's settings block."""
    out = {}
    for key in GCODE_PRESET_KEYS:
        if key in mat_settings:
            out[key] = copy.deepcopy(mat_settings[key])
    return out


def settings_to_gcode_presets(settings):
    """Bootstrap a 'Default' preset per material from current gcode_settings.

    Returns the nested {material: {"Default": data}} shape expected by
    load_presets / save_presets. Used on first run when gcode_presets.json
    is empty so every material always has at least one preset.
    """
    gcode = settings.get("gcode_settings", {})
    out = {}
    for mat in GCODE_PRESET_MATERIALS:
        if mat in gcode:
            out[mat] = {"Default": material_settings_to_gcode_preset(gcode[mat])}
    return out

# Auto-migrate old filename → new
_old_toner_file = os.path.join(_CONFIG_DIR, "tone_profiles.json")
if os.path.exists(_old_toner_file) and not os.path.exists(TONER_DATA_FILE):
    try:
        os.rename(_old_toner_file, TONER_DATA_FILE)
    except OSError:
        # Rename can fail on Windows if AV/sync tools hold the file.
        # Fall back to copying — leaving the old file behind is fine,
        # losing the library to a silently-failed migration is not.
        try:
            shutil.copy2(_old_toner_file, TONER_DATA_FILE)
        except OSError as e:
            # Runs at import, before setup_logging(): this reaches stderr,
            # not app.log, but it is no longer silent.
            logging.getLogger(__name__).warning(
                "could not move the tone library from %s to %s; the old file is left in place: %s",
                _old_toner_file, TONER_DATA_FILE, e)

COOL_BLUE = "#E0F7FA"
COOL_GREEN = "#E8F5E9"

LIGHTBURN_COLORS = [
    ("00 - Black", "#000000"), ("01 - Blue", "#0000FF"), ("02 - Red", "#FF0000"),
    ("03 - Green", "#00E000"), ("04 - Yellow", "#D0D000"), ("05 - Orange", "#FF8000"),
    ("06 - Cyan", "#00E0E0"), ("07 - Magenta", "#FF00FF"), ("08 - Light Gray", "#B4B4B4"),
    ("09 - Dark Blue", "#0000A0"), ("10 - Dark Red", "#A00000"), ("11 - Dark Green", "#00A000"),
    ("12 - Dark Yellow", "#A0A000"), ("13 - Brown", "#C08000"), ("14 - Light Blue", "#00A0FF"),
    ("15 - Dark Magenta", "#A000A0"), ("16 - Gray", "#808080"), ("17 - Periwinkle", "#7D87B9"),
    ("18 - Rose", "#BB7784"), ("19 - Cornflower", "#4A6FE3"), ("20 - Cerise", "#D33F6A"),
    ("21 - Light Green", "#8CD78C"), ("22 - Tan", "#F0B98D"), ("23 - Pink", "#F6C4E1"),
    ("24 - Lavender", "#FA9ED4"), ("25 - Purple", "#500A78"), ("26 - Ochre", "#B45A00"),
    ("27 - Teal", "#004754"), ("28 - Mint", "#86FA88"), ("29 - Pale Yellow", "#FFDB66")
]

ALL_KEY_HEIGHT_FIELDS = [
    "B", "F", "Palm F", "Palm E", "Palm Eb", "Palm D", 
    "G", "D", "Low C", "Low B", "Low Bb"
]

def get_resonance_messages():
    """Return the list of motivational easter-egg strings.

    Returned by a function (not a module-level list) so each call resolves
    against the *current* translation catalog. This matters if/when the
    catalog ever gets reloaded after import — module-level constants would
    bake the source-language strings on first import.
    """
    return [
        _("Resonance added!"), _("Pad resonance increased!"), _("More resonance now!"),
        _("Timbral focus enhanced!"), _("Harmonic alignment optimized!"), _("Acoustic reflection matrix calibrated!"),
        _("Core vibrations synchronized!"), _("Nodal points stabilized!"), _("Overtone series enriched!"),
        _("Sonic clarity has been improved!"), _("Relacquer devaluation reversed!"), _("Heavy mass screws ain't SHIT!"),
        _("Now you don't even have to fit the neck!"), _("Let's call this the ULTRAhaul!"), _("Now safe to use hot glue!"),
        _("Look at me! I am the resonator now!")
    ]

# ==========================================
# DEFAULT SETTINGS
# ==========================================

DEFAULT_SETTINGS = {
    "language": "en",  # UI language code: en, es, de, fr, it (see i18n.LANGUAGE_NAMES)
    "units": "in",
    "felt_offset": 0.75,
    "card_to_felt_offset": 2.0,
    "leather_wrap_multiplier": 1.00,
    "sheet_width": "13.5",
    "sheet_height": "10",
    "hole_option": "3.5mm",
    "custom_hole_size": "4.0",
    "min_hole_size": 16.5,
    "felt_thickness": 3.175,
    "felt_thickness_unit": "mm",
    "engraving_on": True,
    "show_engraving_warning": True,
    # The "more than one G-code file on the SD card" question (main._sd_card_ok);
    # False once the user ticks "Don't show this message again".
    "show_sd_card_warning": True,
    "last_output_dir": "",
    "resonance_clicks": 0, 
    "compatibility_mode": False,
    # Options > xTool Compatibility Mode: every SVG written for xTool Studio
    # (svg_engine, "XTOOL STUDIO MODE"). Not part of a sizing preset: it says
    # which laser the shop has, and loading a preset must not turn it off.
    "xtool_mode": False,
    
    # DART / STAR SETTINGS
    "darts_enabled": True,
    "dart_threshold": 18.0,
    "dart_overwrap": 0.5,
    "dart_wrap_bonus": 0.75,
    "dart_frequency_multiplier": 1.0,
    "dart_shape_factor": 0.5,  # 0.0 = Triangle, 0.5 = Sine, 1.0 = Square
    "dart_shape_v2": True,  # marks the new triangle/sine/square spectrum (legacy=False/missing)

    "dart_engraving_on": True,
    "dart_engraving_loc": {"mode": "from_outside", "value": 2.5},

    # DART RANGE MODE: "universal" uses global settings above, "range" uses per-size ranges
    "dart_range_mode": "universal",
    "dart_ranges": [],  # list of {"min_size", "max_size", "overwrap", "wrap_bonus", "frequency_multiplier", "shape_factor", "engraving_on", "engraving_loc"}

    # SIZING RANGE MODE
    "sizing_range_mode": "universal",
    "sizing_ranges": [],  # list of {"min_size", "max_size", "felt_offset", "card_to_felt_offset", "leather_wrap_multiplier", "min_hole_size", "felt_thickness", "felt_thickness_unit"}

    # ENGRAVING SETTINGS RANGE MODE
    "engraving_settings_range_mode": "universal",
    "engraving_settings_ranges": [],  # list of {"min_size", "max_size", "engraving_on", "engraving_font_size": {material: size}}

    # ENGRAVING PLACEMENT RANGE MODE
    "engraving_placement_range_mode": "universal",
    "engraving_placement_ranges": [],  # list of {"min_size", "max_size", "engraving_location": {material: {mode, value}}}
    # Darted leather: measure the "out" placement from the dart valley
    # (the star's inner radius) instead of the cut edge, so one value keeps
    # the label just inside the valley at every size. Off = cut edge, as
    # before 2026-10-26. Matt's own preset turns it on.
    "darted_out_from_valley": False,

    # LABELED ZONES — group same-size small pads into a bordered, labeled
    # block on the sheet so they can be told apart when picking parts off
    # the laser. Small pads either come off blank (the font gate in the
    # engines drops the engraving) or carry a number that's unreadable —
    # buried in the darts on leather, or simply too small on card/felt.
    # The zone label lives on the WASTE, not on the part, which is the only
    # option for small leather: its center is the sealing surface and must
    # not be marked. Costs sheet area, so it's opt-in.
    "zone_labels_enabled": False,
    "zone_label_min_size": 7.0,   # inclusive, pad size in mm
    "zone_label_max_size": 12.5,  # inclusive, pad size in mm
    "zone_gutter_mm": 1.0,        # edge-to-edge gap between discs inside a zone
    # Locator marks on leather (feature request, 2026-10-06): engraved
    # guides that show where the felt sits, for centering it on a pad that
    # has no center hole. They go on the side the felt touches, so the
    # leather is cut flesh-side up when they're used. Opt-in; the default
    # range covers the pads that get no hole under the default sizing
    # (min_hole_size 16.5).
    "locator_marks_enabled": False,
    "locator_marks_min_size": 7.0,    # inclusive, pad size in mm
    "locator_marks_max_size": 16.0,   # inclusive, pad size in mm
    "locator_marks_style": "lines",   # "lines" | "circle" | "both"
    "locator_marks_dashed": False,
    # ADHESIVE RINGS (beta, Matt 2026-11-05): a ring of double-sided tape
    # per pad, for sticking a thin silicone wrap to the back of the card.
    # A fifth Pad Maker material, off and invisible until enabled here.
    # Outer diameter = the card disc; ring width = the back wrap the
    # leather disc gets for that size, plus this trim. The wrap is a
    # nominal figure tuned on real pads, not a measured overlap on the
    # card back, hence the trim (mm, either sign). Geometry lives in
    # svg_engine.adhesive_ring_geometry.
    # The Sizing Rules dialog calls the trim "Wrap clearance" (the key
    # keeps its name, like the dart_ keys behind "Darts"). Same number,
    # same sign: mm of ring width per side. Matt, 2026-11-05: "I think of
    # negative clearance as being inside and hidden, positive clearance as
    # being extra ring material"; "I want negative numbers to be reducing
    # the ring size (increasing ID) and positive numbers to be increasing
    # ring size (shrinking ID)".
    "adhesive_ring_enabled": False,
    "adhesive_ring_trim_mm": 0.0,
    # Gap from the outermost disc edge to the engraved border, both sheet
    # types. 1.0 visually crowded the outer discs, which is what prompted
    # the larger value.
    "zone_border_mm": 1.5,
    "zone_label_font_mm": 2.5,    # engraved zone label height
    # Extra clearance used when testing a group's discs against a traced
    # outline, on top of the nester's own spacing. Polygon path only.
    "zone_edge_margin_mm": 1.5,
    # Gap between neighbouring group boxes, both sheet types. Matched to
    # the disc gutter: each box already carries zone_border_mm of white
    # space inside it, so the boxes read as separate without a moat
    # between them. This was 6.0 when each size got a full-width band and
    # the gap had to separate strips rather than boxes.
    "zone_group_gap_mm": 1.0,

    # EDGE BIAS - direction to bias circle packing toward
    # "center" (no bias), "n", "ne", "e", "se", "s", "sw", "w", "nw"
    "edge_bias": "center",

    # CARD PAPER SIZE SETTINGS
    "card_use_paper_size": False,  # When True, card uses standard paper size instead of sheet dimensions
    "card_paper_size": "letter",   # "letter" (8.5x11 in) or "a4" (210x297 mm)

    # G-CODE OUTPUT SETTINGS
    "gcode_output_enabled": False,  # When True, generate G-code files alongside SVGs
    "gcode_settings": {
        "felt": {
            "engraving_mode": "line",          # "line" or "filled"
            "engraving_speed": 1200,           # mm/min (line mode)
            "engraving_power": 8,              # percent (line mode)
            "engraving_passes": 1,             # repeat count (line mode)
            "filled_engraving_speed": 1200,    # mm/min ("filled" mode)
            "filled_engraving_power": 8,       # percent ("filled" mode)
            "filled_engraving_passes": 1,      # repeat count ("filled" mode)
            "filled_line_spacing": 0.15,       # mm between scan lines
            "hole_speed": 300,
            "hole_power": 35,
            "hole_passes": 1,
            "cut_speed": 600,
            "cut_power": 60,
            "cut_passes": 1,
            "kerf_width": 0.5,
            "air_assist_engraving": True,
            "air_assist_filled_engraving": True,
            "air_assist_hole": True,
            "air_assist_cut": True,
        },
        "card": {
            "engraving_mode": "line",
            "engraving_speed": 1500,
            "engraving_power": 10,
            "engraving_passes": 1,
            "filled_engraving_speed": 1200,
            "filled_engraving_power": 15,
            "filled_engraving_passes": 1,
            "filled_line_spacing": 0.15,
            "hole_speed": 400,
            "hole_power": 22.5,
            "hole_passes": 1,
            "cut_speed": 1500,
            "cut_power": 50,
            "cut_passes": 1,
            "kerf_width": 0.2,
            "air_assist_engraving": True,
            "air_assist_filled_engraving": True,
            "air_assist_hole": True,
            "air_assist_cut": True,
        },
        "leather": {
            "engraving_mode": "line",
            "engraving_speed": 2200,
            "engraving_power": 5,
            "engraving_passes": 1,
            "filled_engraving_speed": 1800,
            "filled_engraving_power": 8,
            "filled_engraving_passes": 1,
            "filled_line_spacing": 0.15,
            "hole_speed": 300,
            "hole_power": 30,
            "hole_passes": 1,
            "cut_speed": 1200,
            "cut_power": 75,
            "cut_passes": 1,
            "kerf_width": 0.3,
            "air_assist_engraving": True,
            "air_assist_filled_engraving": True,
            "air_assist_hole": True,
            "air_assist_cut": True,
        },
        "acrylic": {
            "engraving_mode": "filled",
            "engraving_speed": 4000,
            "engraving_power": 26,
            "engraving_passes": 1,
            "filled_engraving_speed": 4000,
            "filled_engraving_power": 26,
            "filled_engraving_passes": 1,
            "filled_line_spacing": 0.15,
            "hole_speed": 180,
            "hole_power": 100,
            "hole_passes": 1,
            "cut_speed": 180,
            "cut_power": 100,
            "cut_passes": 1,
            "kerf_width": 0.15,
            "air_assist_engraving": True,
            "air_assist_filled_engraving": True,
            "air_assist_hole": True,
            "air_assist_cut": True,
        },
        # Basswood is the calibration-card material (ChArUco pattern
        # engraved on a 12×12 blank) and a common tooling-prototype
        # material for die organizers. Defaults below are tuned for
        # the Falcon2 Pro 40W on 3mm basswood; the calibration-card
        # engrave reads from this entry, so a user can tune their
        # machine here once and the result carries to camera cal.
        "basswood": {
            "engraving_mode": "filled",
            "engraving_speed": 6000,
            "engraving_power": 25,
            "engraving_passes": 1,
            "filled_engraving_speed": 6000,
            "filled_engraving_power": 25,
            "filled_engraving_passes": 1,
            "filled_line_spacing": 0.15,
            "hole_speed": 850,
            "hole_power": 100,
            "hole_passes": 1,
            "cut_speed": 850,
            "cut_power": 100,
            "cut_passes": 1,
            "kerf_width": 0.2,
            "air_assist_engraving": True,
            "air_assist_filled_engraving": True,
            "air_assist_hole": True,
            "air_assist_cut": True,
        },
        # Adhesive rings (double-sided tape). Cut-only: the ring's number
        # is traced on the cut layer at these settings, so there is no
        # engraving or hole block (config.GCODE_CUT_ONLY_MATERIALS).
        # A STARTING POINT, NOT A TESTED VALUE (Matt, 2026-11-05). Nobody
        # has cut this material with the app yet and no published figure
        # fits. The numbers are a straight scale from the one diode data
        # point found (a 20 W diode cutting 1.5-3 mm silicone sheet at
        # 60-75 %, 200-300 mm/min) down to a 0.5 mm (0.020 in) sheet on a
        # 40 W diode: about 0.72 J per mm of cut, i.e. 18 W at 25 mm/s.
        # No margin on energy, on purpose ("that could roast it"): a cut
        # that doesn't go through can be run again, a roasted part can't.
        # Kerf is the card default. The dialog and the user guide say the
        # same and point at Tooling > Speed & Power Test.
        "adhesive_ring": {
            "cut_speed": 1500,
            "cut_power": 45,
            "cut_passes": 1,
            "kerf_width": 0.2,
            "air_assist_cut": True,
        },
        # Cork (Matt, 2026-11-09: "tonehole crescents are usually cork. we
        # do not have that as a material yet"). A Tooling material only: it
        # is in the Tooling settings dialog, the Kerf Test, the Speed &
        # Power Test, Framing Power and the Tonehole Crescent (its
        # default), and not on the Pad Maker.
        #
        # THE CUT IS A TESTED VALUE: 1000 mm/min at 30 %, one pass, air on,
        # on 3/32 in (2.4 mm) sheet cork on a 40 W Falcon. It is what Matt
        # cut a 43 mm, 20 % crescent with on 2026-10-14 (his file
        # crescent_43mm_20pct.gcode: one layer, "Cut @ 1000 mm/min, 30%
        # power", M4, M8), in his words "it was perfect for 3/32 cork".
        # About 0.30 J per mm of cut per mm of thickness. Holes use the
        # same values.
        #
        # THE KERF IS NOT MEASURED. 0.0 reproduces that crescent: its path
        # encloses 290.45 mm2 and 20 % of a 43 mm tonehole is 290.44 mm2,
        # so it was cut on the design line with no compensation. Measure
        # it with Tooling > Kerf Test before trusting a size.
        #
        # THE ENGRAVING IS NOT SET, on purpose. Matt: "leave the engraving
        # setting for cork at 0/0. don't want a guess in there." 0 means
        # "not set" (engraving_is_set above): the generators skip the
        # engraving and say so. Find a value with Tooling > Speed & Power
        # Test. No text may call the kerf or the engraving tested.
        "cork": {
            "engraving_mode": "line",
            "engraving_speed": 0,
            "engraving_power": 0,
            "engraving_passes": 1,
            "filled_engraving_speed": 0,
            "filled_engraving_power": 0,
            "filled_engraving_passes": 1,
            "filled_line_spacing": 0.15,
            "hole_speed": 1000,
            "hole_power": 30,
            "hole_passes": 1,
            "cut_speed": 1000,
            "cut_power": 30,
            "cut_passes": 1,
            "kerf_width": 0.0,
            "air_assist_engraving": True,
            "air_assist_filled_engraving": True,
            "air_assist_hole": True,
            "air_assist_cut": True,
        },
    },

    # TUNER SETTINGS
    "tuner_settings": {
        "stripe_color": "#00FF00",
        "reference_pitch": 440.0,
        "transposition": "C",        # C, Eb, Bb, F
        "sensitivity": 50,           # 0-100
        "waveform": "pure",          # pure or rich
        "fps": "60",                 # 60, 90, or 120
        "ring_brightness": 100,      # Per-ring brightness effect 0-100 (0=uniform, 100=full)
        "overall_brightness": 80,    # Overall brightness 0-100
        "octave_boost": 50,          # Dominant octave ring boost 0-100 (0=off, 50=1.5x, 100=2.0x)
        "faceplate_color": "#1A1A1A",  # Background/faceplate color
        "show_fps": False,             # Show FPS counter on tuner display
    },

    # TONER SETTINGS (Tone Analyzer)
    "toner_settings": {
        "reference_pitch": 440.0,
        "sensitivity": 50,
        "fps": "30",
        "view_mode": "spectrum",  # "spectrum" or "bars"
        "scale_mode": "linear",   # "linear" or "db"
        "gauge_bias": {"richness": 0, "warmth": 0},
        "sax_type": "Alto",
        "concert_pitch": False,
        "chart_low_notes_left": True,   # the intonation chart: low notes on the left (Matt's default), or flipped
        "harmonics_on": False,          # the HARMONICS switch where it was left; counts only with toner_unlocked
        "tuner_on": False,              # the TUNER switch (the needle meter beside the chart) where it was left
        "analysis_descriptors": {
            "richness": True,
            "warmth": True,
            "even_odd": False,
            "rolloff_shape": False,
        },
    },
    "visible_preset_fields": {
        "serial": False,
        "reed": True,
        "ligature": False,
        "mic_position": False,
        "room": False,
        "preamp": False,
        "notes": True,
    },

    # TOOLING SETTINGS (Die Inserts & Die Holders)
    "tooling_settings": {
        "sheet_width": "12",
        "sheet_height": "12",
        "engrave_ring": True,
        "engrave_cutout": True,
        "engraving_mode": "filled",
        "step_size": "0.5",
        "ring_font_size": 3.5,
        "cutout_font_size": 3.5,
        "ring_engraving_location": "centered",   # "centered" or "from_outside"
        "ring_engraving_offset": 0.0,             # mm offset (used with from_outside)
        "holder_layer_count": 6,                  # 5 (2x pin) or 6 (3x pin)
        "holder_sheet_width": "12",
        "holder_sheet_height": "12",
        # Tonehole Crescent (curve is the 0-100 slider; 75 = inner edge
        # matches the tonehole's curve, see svg_engine.CRESCENT_CURVE_STANDARD)
        "crescent_tonehole_d": "40",
        "crescent_percent": "10",
        "crescent_curve": 75.0,
        "crescent_thickness": "2.0",
        "crescent_qty": "1",
        "crescent_list": [],     # [{"tonehole_d", "percent", "curve", "qty"}, ...]
        # The Die Organizer's material and sheet, and the Tonehole Crescent's
        # material: written by the Tooling tab since 2026-11-09 but never
        # declared here, so load_settings dropped them on every start (found
        # by the settings-key gate, 2026-11-10). "" for the sheet means "not
        # set": the tab then sizes it from the app's units, as before.
        "organizer_material": "basswood",
        "organizer_sheet_width": "",
        "organizer_sheet_height": "",
        "organizer_sheet_units": "",
        "crescent_material": "cork",
        # Feeds & Speeds Tester
        "feeds_speeds_tester": {
            "material": "Felt",
            "disc_diameter_mm": 20.0,
            # Center hole diameter (mm). 0 = solid disc (the historical
            # behavior). > 0 turns each test piece into a washer/ring — used
            # for shim stock (e.g. flute padding shims). Must stay < disc dia.
            "inner_diameter_mm": 0.0,
            "speed_value": 180,
            "speed_sweep": True,
            "speed_start": 80, "speed_end": 280, "speed_stops": 4,
            "power_value": 60,
            "power_sweep": True,
            "power_start": 30, "power_end": 90, "power_stops": 4,
            "passes_value": 1,
            "passes_sweep": False,
            "passes_start": 1, "passes_end": 3, "passes_stops": 3,
            "engraving_on": True,
            # Engraving feed/power for the disc ID labels. Pre-filled from
            # the selected material's defaults when "Apply material defaults"
            # is clicked; user can edit freely. The whole point of the tool
            # is the user may not know their cut settings yet — engraving
            # is more forgiving, but they should still see and tweak it.
            "eng_speed_value": 1200,
            "eng_power_value": 10,
            "air_assist": True,
            # When True, every disc in the matrix is duplicated — one with
            # air on, one with air off — so the user can compare edge quality
            # side-by-side. Doubles the disc count.
            "also_test_no_air": False,
            # Show the layout preview before the save-file dialog opens.
            # Defaults on because the disc count can balloon with many
            # sweep stops and users want to eyeball it before committing.
            "show_preview": True,
            "sheet_w": "4", "sheet_h": "6", "sheet_unit": "in",
            "filename": "speed_power_test",
        },
    },

    # FILLED ENGRAVING OPTIONS
    "filled_overscan_enabled": False,  # Extend scan lines beyond character edges for consistent power
    "filled_overscan_mm": 1.5,        # Distance in mm to extend on each side

    # GLOBAL G-CODE OPTIONS
    "gcode_return_speed": 1000,  # mm/min for return-to-home move (0 = rapid G0)
    "gcode_cut_grouping": "layer",  # "layer" (all engravings, then holes, then cuts) or "pad" (all ops per pad)

    # SD CARD SETTINGS
    "sd_card_path": "",  # Last used SD card path for "Send to SD Card" feature
    "eject_sd_after_gcode": False,  # Auto-eject removable drive after G-code export

    # LASER DIRECT-CUT SETTINGS (v3.0+)
    # Streamed directly to a Grbl controller over USB. Falcon-specific
    # bits (auto-detect heuristics, ChArUco card defaults) live in
    # falcon_sender.py / camera_capture.py; the settings below are
    # generic to any Grbl-compatible laser.
    #
    # Serial-port override is still "falcon_*" — auto-detection targets
    # the Falcon's VID/PID; if a future user runs another Grbl laser,
    # they'll set the port directly here and bypass detection.
    "falcon_serial_port_override": None,
    # Framing runs the outline at very low power so you can see where the
    # head will go without marking the material. How low is "visible but
    # harmless" depends entirely on the material — 1% reads fine on card
    # but is invisible on dark leather. laser_framing_power_s is the
    # fallback for anything not listed (and for legacy configs); the
    # per-material dict overrides it. Both are Grbl S values on the 0-1000
    # scale, so 10 = 1%. Framing always uses M4 dynamic power regardless
    # of the value — see generate_polygon_framing_gcode.
    "laser_framing_power_s": 10,    # Grbl S value during framing (0-1000)
    "laser_framing_power_by_material": {
        "felt": 10, "card": 10, "leather": 10, "acrylic": 10, "basswood": 10,
        "adhesive_ring": 10, "cork": 10,
    },
    "laser_framing_feed": 2000,     # mm/min during framing
    # Bed dimensions in machine-mm — defaults match the Creality Falcon2
    # Pro 40W. Override here for other Grbl-compatible lasers.
    "laser_bed_x_max": 400.0,
    "laser_bed_y_max": 415.0,
    # Seed-move feedrate for AUTO Frame & Cut (drives head from home
    # corner to scrap's known machine position). G1 at this rate
    # instead of G0 rapid so a stray object in the path doesn't crash
    # at full speed. 4000 mm/min ≈ 67 mm/s — fast enough not to feel
    # sluggish, slow enough to stop on contact.
    "laser_seed_feed": 4000,
    # Safety margin: shrink camera-captured polygons by this many mm
    # on every edge before nesting. Camera measurement is least
    # accurate at the edges of its view, so insetting prevents pads
    # from being placed where a chunk of leather might actually be
    # missing relative to what the camera reported.
    "camera_polygon_inset_mm": 3.0,
    # Options > Machine: home the laser and park it at the back left of the
    # bed before the shape dialog uses the camera. Off by default: nobody's
    # machine starts moving by itself after an update.
    "camera_move_laser_aside": False,
    # Bias applied to Otsu's auto-threshold in scrap-outline detection
    # (CameraCaptureDialog slider). 0 = use Otsu as-is. Positive =
    # less sensitive (raise threshold), negative = more sensitive.
    # Persisted so the user's lighting preference survives restarts.
    "camera_detection_threshold_bias": 0,
    # Invert-colors flag for scrap detection. False (default) assumes
    # scrap is brighter than the bed (leather on honeycomb). True
    # selects THRESH_BINARY_INV — for dark scrap on a light surface.
    "camera_detection_invert": False,
    # Last successful calibration-card engrave offset (machine-mm,
    # [X, Y]). Persisted so a closed/reopened calibration dialog skips
    # straight to the capture phase against the existing engraved card
    # instead of re-engraving. Cleared on Calibrate & Save (calibration
    # done) or on "Engrave new card" (user starts fresh).
    "camera_calibration_engrave_offset_mm": None,
    # (dot_calibration_engrave_offset_mm removed along with the dot-cal
    # feature — load_settings silently ignores it if your old settings
    # file still has it.)
    # (frame_cut_try_auto removed when the AUTO-frame mode was stripped —
    # if your settings file still has the key, load_settings silently
    # ignores it.)
    # Persisted camera index — set after a successful camera
    # calibration so future runs skip the enumeration / find-Falcon
    # heuristic and open the known-working camera directly. None =
    # auto-detect on each open (find_falcon_camera_index → fall back
    # to last enumerated).
    "camera_index_override": None,
    # The Pad Maker's "Live camera preview" tick. Saved by _save_checkbox since
    # v2.5 but never declared here, so load_settings dropped it on every start
    # (found by the settings-key gate, 2026-11-10).
    "show_live_camera": False,
    # Draw / Capture Shape grid size, in the corresponding unit.
    # Defaults match a Falcon2 Pro 40W's 15.75 × 15.75 in / 400 × 415
    # mm bed with a small margin. Override here for larger machines —
    # the grid will display at the chosen size and camera-captured
    # polygons larger than the grid would otherwise be silently
    # vertex-clamped to the grid bounds.
    "polygon_draw_grid_size_in": 17,
    "polygon_draw_grid_size_cm": 43,

    # TUTORIAL FLAGS
    "seen_polygon_tutorial": False,
    # The version whose Welcome window this install has already seen
    # (main.maybe_show_welcome). It shows once on the first launch of each
    # version, new install or update: "" here means never, so an existing
    # user gets it once after updating to the first version that has it.
    "welcomed_version": "",
    "seen_kerf_test_tutorial": False,
    "seen_calibration_tutorial": False,

    # AUDIO INPUT
    "audio_input_device": None,  # None = system default, or device index
    # The chosen device's name as get_input_devices lists it. The index moves
    # when a microphone is plugged in or out; the name is what is looked up
    # (input_device_for). None with the system default, and in a profile from
    # before 2026-11-12, which adopts the name of its index on first use.
    "audio_input_device_name": None,
    "capture_threshold": 50,     # 0-100, how loud a signal must be to trigger capture
    "toner_record_wav": True,    # Record WAV audio during toner capture sessions
    "toner_recording_dir": "",   # Directory for WAV recordings (empty = Music/StohrerSaxShopCompanion)
    "toner_wav_reanalyze": True,   # Reprocess WAV offline for max analysis accuracy
    "toner_wav_auto_delete": False,  # Delete WAV after reanalysis

    # VISIBLE SAX TYPES (for toner sax selector)
    "visible_sax_types": None,  # None = all types, or list of type names

    # TONER ACCESS
    "toner_unlocked": False,            # the harmonics side's one-time terms were accepted (gates the Harmonics switch)
    "analyzer_tab_shown_v3": False,     # the one-time migration below has run (the Analyzer tab default-on, 2026-11-10)
    "toner_sandbox_enabled": False,  # Show sandbox checkbox when creating presets

    # EXPERIMENTAL FEATURES — opt-in via Feature Set dialog. Off by
    # default since the underlying integrations (direct Falcon serial,
    # auto-framing, etc) are still maturing.
    # When True, Pad Maker > Options > Machine cascade appears with
    # Home / Test Connection / Clear Errors / Reset Falcon / Camera
    # Calibration / Inset Margin. Change requires app restart.
    "experimental_machine_menu": False,

    # NESTING PREVIEW
    "show_preview": False,
    "seen_preview_tutorial": False,

    # LAST USED LIBRARIES
    "last_pad_library": "My Presets",
    "last_key_library": "My Presets",

    # SETTINGS-DIALOG TOOLTIPS (Feature Set toggle, default on)
    "tooltips_enabled": True,

    # VISIBLE TABS (Feature Set)
    "visible_tabs": {
        "Key Height Library": True,
        "Serial Lookup": True,
        "Screw Specs": True,
        "Tooling": True,
        "Tuner": True,
        "Toner": True,      # the Analyzer tab (its settings key keeps the old name); default-on since 2026-11-10
    },

    "key_layout": {
        "show_serial": False,
        "large_notes": False,
        "show_B": True,
        "show_F": True,
        "show_Palm_F": False,
        "show_Palm_E": False,
        "show_Palm_Eb": False,
        "show_Palm_D": False,
        "show_G": False,
        "show_D": False,
        "show_Low_C": True,
        "show_Low_B": False,
        "show_Low_Bb": False
    },

    "engraving_font_size": {
        "felt": 3.0,
        "card": 3.0,
        "leather": 3.0,
        "exact_size": 3.0
    },
    "engraving_location": {
        "felt": {"mode": "from_inside", "value": 4.0},
        "card": {"mode": "from_inside", "value": 4.0},
        "leather": {"mode": "from_outside", "value": 1.0},
        "darted_leather": {"mode": "from_outside", "value": 2.5},
        "exact_size": {"mode": "from_inside", "value": 4.0}
    },
    "layer_colors": {
        'felt_outline': '#000000',
        'felt_center_hole': '#0000A0',
        'felt_engraving': '#A00000',
        'card_outline': '#0000FF',
        'card_center_hole': '#00A0FF',
        'card_engraving': '#A000A0',
        'leather_outline': '#FF0000',
        'leather_center_hole': '#00E000',
        'leather_engraving': '#FF8000',
        'exact_size_outline': '#D0D000',
        'exact_size_center_hole': '#A0A000',
        'exact_size_engraving': '#BB7784',
        'leather_locator': '#00E0E0',
        'adhesive_ring_cut': '#FF00FF',
        'die_outer_cut': '#FF0000',
        'die_inner_cut': '#0000FF',
        'die_engraving': '#00E000',
        'die_cutout_engraving': '#FF8000',
        'die_holder_cut': '#FF0000',
        'die_holder_hole': '#0000FF',
    }
}

# ==========================================
# IO FUNCTIONS
# ==========================================

def read_json(path):
    """The JSON in a file: read as UTF-8 (with or without a byte order mark),
    and when it is not UTF-8, in the system's encoding, as every file was read
    until 2026-11-13.

    This app writes its JSON as plain ASCII, which reads the same either way.
    A file another program wrote, or a person edited and saved, is usually
    UTF-8; read in the Windows system encoding, a name with an accent came in
    garbled ("S\u00e9rie" as "S\u00c3\u00a9rie") and a Japanese one as noise. Every JSON
    file the app loads or imports goes through here. Raises what open() and
    json.load() raise."""
    with open(path, 'rb') as f:
        raw = f.read()
    try:
        text = raw.decode('utf-8-sig')
    except UnicodeDecodeError:
        import locale
        text = raw.decode(locale.getpreferredencoding(False))
    return json.loads(text)


def load_settings():
    if os.path.exists(SETTINGS_FILE):
        try:
            loaded_settings = read_json(SETTINGS_FILE)
            settings = copy.deepcopy(DEFAULT_SETTINGS)

            # Deep copy key_layout to avoid shared references
            if "key_layout" not in loaded_settings:
                loaded_settings["key_layout"] = settings["key_layout"].copy()

            # Merge loaded settings into default structure
            for key, default_value in DEFAULT_SETTINGS.items():
                if key in loaded_settings:
                    if isinstance(default_value, dict):
                        # Only merge if loaded value is also a dict; otherwise keep default
                        if not isinstance(loaded_settings[key], dict):
                            continue
                        settings[key] = {}
                        for sub_key, sub_default in default_value.items():
                            if isinstance(sub_default, dict) and isinstance(loaded_settings[key].get(sub_key), dict):
                                # Two-level deep merge (e.g. gcode_settings.felt).
                                # Filter nulls so old configs can't smuggle None
                                # past the defaults (same rule as top level).
                                settings[key][sub_key] = sub_default.copy()
                                settings[key][sub_key].update(
                                    {k: v for k, v in loaded_settings[key][sub_key].items() if v is not None})
                            elif sub_key in loaded_settings[key] and loaded_settings[key][sub_key] is not None:
                                settings[key][sub_key] = loaded_settings[key][sub_key]
                            else:
                                settings[key][sub_key] = sub_default if not isinstance(sub_default, dict) else sub_default.copy()
                    else:
                        # Don't replace defaults with None — old configs may have nulls
                        if loaded_settings[key] is not None:
                            settings[key] = loaded_settings[key]

            # Validate layer_colors: old versions used LightBurn codes (C10, C15)
            # instead of hex colors. Replace any non-hex values with defaults.
            if "layer_colors" in settings and isinstance(settings["layer_colors"], dict):
                default_colors = DEFAULT_SETTINGS["layer_colors"]
                for key, val in settings["layer_colors"].items():
                    if not isinstance(val, str) or not val.startswith("#"):
                        settings["layer_colors"][key] = default_colors.get(key, "#000000")

            # Migrate dart_shape_factor from the old sine→square spectrum
            # (0.0=sine, 1.0=square) to the new triangle→sine→square one
            # (0.0=triangle, 0.5=sine, 1.0=square). Old value v maps to
            # 0.5 + 0.5*v. Run once, gated on dart_shape_v2.
            if not loaded_settings.get("dart_shape_v2"):
                if "dart_shape_factor" in loaded_settings:
                    try:
                        old_v = float(loaded_settings["dart_shape_factor"])
                        settings["dart_shape_factor"] = 0.5 + 0.5 * max(0.0, min(1.0, old_v))
                    except (TypeError, ValueError):
                        pass
                for r in settings.get("dart_ranges", []):
                    if "shape_factor" in r:
                        try:
                            old_v = float(r["shape_factor"])
                            r["shape_factor"] = 0.5 + 0.5 * max(0.0, min(1.0, old_v))
                        except (TypeError, ValueError):
                            pass
                settings["dart_shape_v2"] = True

            # Validation at the door (settings_schema.py, 2026-11-10): a value of
            # the wrong type or outside its declared values goes back to its
            # default, logged once with the key, the value and the file. After
            # the merge and the migrations above, which stay as they were. It
            # must never cost a user their file: a fault in the check itself is
            # logged and the merged values are used as they are.
            try:
                from settings_schema import validate_settings
                for path, bad, field in validate_settings(settings, DEFAULT_SETTINGS):
                    logging.getLogger("ssc.settings").warning(
                        "%s: %s was %.80r, not %s; the default is used",
                        SETTINGS_FILE, path, bad, field.describe())
            except Exception:
                logging.getLogger("ssc.settings").exception(
                    "settings validation failed; the loaded values are used as they are")

            return settings
        except (json.JSONDecodeError, TypeError, KeyError, AttributeError, ValueError):
            _preserve_corrupt_file(SETTINGS_FILE)
            return copy.deepcopy(DEFAULT_SETTINGS)
    return copy.deepcopy(DEFAULT_SETTINGS)

def _write_json_atomic(path, data):
    """Write JSON via a temp file + atomic replace.

    A plain open(path, 'w') truncates the target first, so a crash or
    power loss mid-dump destroys the existing file. Writing to a sibling
    temp file and os.replace()-ing it in means the target is always
    either the old version or the complete new one.
    """
    tmp_path = path + ".tmp"
    with open(tmp_path, 'w') as f:
        json.dump(data, f, indent=2)
    os.replace(tmp_path, path)

# The files found damaged while loading: {name: the name of its copy, or None if none
# could be made}. The app tells the user at launch (main.report_damaged_files).
damaged_files = {}


def _preserve_corrupt_file(path):
    """Keep a copy of an unparseable config file before defaults take over.

    Without this, the next save would permanently overwrite data that
    might be hand-recoverable (e.g. a truncated preset library). An earlier
    copy is never overwritten: different damage gets a copy of its own.
    """
    name = os.path.basename(path)
    damaged_files[name] = None
    try:
        with open(path, 'rb') as f:
            raw = f.read()
        backup, n = path + ".corrupt.bak", 1
        while os.path.exists(backup):
            with open(backup, 'rb') as f:
                if f.read() == raw:
                    break
            n += 1
            backup = f"{path}.{n}.corrupt.bak"
        else:
            shutil.copy2(path, backup)
            logging.getLogger(__name__).warning(
                "Could not parse %s — copy preserved at %s", path, backup)
        damaged_files[name] = os.path.basename(backup)
    except OSError as e:
        logging.getLogger(__name__).warning(
            "could not keep a copy of the unreadable %s before defaults replace it: %s", path, e)

def save_settings(settings):
    try:
        _write_json_atomic(SETTINGS_FILE, settings)
    except Exception as e:
        from tkinter import messagebox
        messagebox.showerror(_("Error Saving Settings"), _("Could not save settings:\n{e}").format(e=e))

def load_presets(file_path, preset_type_name="Preset"):
    data = {}
    if os.path.exists(file_path):
        try:
            data = read_json(file_path)
            if not isinstance(data, dict):
                raise TypeError("not a preset library")
        except (ValueError, TypeError):     # no JSON, or bytes no text has (both are ValueErrors)
            _preserve_corrupt_file(file_path)
            data = {}

    # Migration logic for old flat files (legacy support): each preset a line of text
    if any(isinstance(v, str) for v in data.values()) and not any(isinstance(v, dict) for v in data.values()):
        print(f"Migrating old {preset_type_name} file...")
        new_data = {"My Presets": data}
        if save_presets(new_data, file_path):
            from tkinter import messagebox
            messagebox.showinfo(
                _("Library Updated"),
                _("Your existing {preset_type_name} sets have been moved into a new library called 'My Presets'.").format(preset_type_name=preset_type_name),
            )
            return new_data
        else:
            return {}

    # A library that is none (a number, a list) is left out; the others still load.
    if not all(isinstance(v, dict) for v in data.values()):
        _preserve_corrupt_file(file_path)
        data = {k: v for k, v in data.items() if isinstance(v, dict)}

    return data

def save_presets(presets, file_path):
    try:
        _write_json_atomic(file_path, presets)
        return True
    except Exception as e:
        from tkinter import messagebox
        messagebox.showerror(_("Error Saving Preset"), str(e))
        return False


# ==========================================
# JOB HISTORY
# ==========================================
# A log of pad jobs that reached an output stage — SVG written, G-code
# written, or streamed to the laser. Purely a record: nothing in the
# generation path reads it back, so a failure here must never take a
# cut job down with it (every entry point swallows its errors and logs).

def load_job_history():
    """Return the job history as a list, newest first. Never raises."""
    if not os.path.exists(JOB_HISTORY_FILE):
        return []
    try:
        data = read_json(JOB_HISTORY_FILE)
    except (json.JSONDecodeError, TypeError, ValueError, OSError):
        _preserve_corrupt_file(JOB_HISTORY_FILE)
        return []

    # Stored as {"version": 1, "jobs": [...]} so the file can grow
    # metadata later; tolerate a bare list too.
    if isinstance(data, dict):
        data = data.get("jobs", [])
    if not isinstance(data, list):
        return []
    return [j for j in data if isinstance(j, dict)]


def save_job_history(jobs):
    """Persist the job history (trimmed to JOB_HISTORY_LIMIT). Returns bool.

    Unlike save_presets() this stays silent on failure — history is a
    convenience log, and a modal error box in the middle of a laser run
    would be worse than the lost entry.
    """
    try:
        _write_json_atomic(JOB_HISTORY_FILE, {
            "version": 1,
            "jobs": list(jobs)[:JOB_HISTORY_LIMIT],
        })
        return True
    except Exception:
        logging.getLogger(__name__).exception("Could not save job history")
        return False


def append_job_history(entry):
    """Add one job to the front of the history. Returns the trimmed list."""
    jobs = load_job_history()
    jobs.insert(0, entry)
    del jobs[JOB_HISTORY_LIMIT:]
    save_job_history(jobs)
    return jobs
