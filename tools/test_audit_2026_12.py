"""Gates for the bugs the December 2026 audit found by pressing every button and fixed. Each check
fails on the code as it was (commit 0fe63cc, version 3.01) and says in its name what went wrong
for the user. The two in the laser's run dialog are in test_framing_loop_handoff.

The app is built once, on an isolated profile (SAXSHOP_CONFIG_DIR); message boxes and file dialogs
through box_guard; no serial port, camera or audio stream is opened (the Analyzer is never started).
Self-skips without a display; the Analyzer's checks also without the audio libraries.

    python tools/test_audit_2026_12.py [words from a check's name]
"""
import json
import os
import sys
import tempfile
import time
import tkinter as tk
import traceback
from tkinter import filedialog, simpledialog, ttk

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "tools"))
_PROFILE = tempfile.mkdtemp(prefix="ssc-audit-2026-12-")
os.environ["SAXSHOP_CONFIG_DIR"] = _PROFILE
with open(os.path.join(_PROFILE, "app_settings.json"), "w", encoding="utf-8") as _f:
    json.dump({"toner_record_wav": False, "seen_calibration_tutorial": True}, _f)

import box_guard  # noqa: E402
guard = box_guard.install()

from i18n import init_translation  # noqa: E402
init_translation("en")

import config  # noqa: E402
import ui_dialogs  # noqa: E402

results = []
root = app = None
REAL = {}               # the app's own methods main() stands in for
TMP = tempfile.mkdtemp(prefix="ssc-audit-2026-12-files-")


def check(name, fn):
    if len(sys.argv) > 1 and not all(w.lower() in name.lower() for w in sys.argv[1:]):
        return
    try:
        if fn() is False:
            raise AssertionError("returned False")
        box_guard.settle()
        print(f"  PASS  {name}")
        results.append(True)
    except Exception as e:
        print(f"  FAIL  {name}: {type(e).__name__}: {e}{box_guard.reset()}")
        traceback.print_exc()
        results.append(False)
    finally:
        guard.shown.clear()
        for w in root.winfo_children() if root else ():
            if isinstance(w, tk.Toplevel):
                w.destroy()


def walk(w):
    yield w
    for c in w.winfo_children():
        yield from walk(c)


def button(top, text):
    """The button with this text, in this window."""
    found = [w for w in walk(top) if w.winfo_class() in ("Button", "TButton") and str(w.cget("text")) == text]
    assert found, f"no button {text!r}"
    return found[0]


def window(title):
    """The one open window with this title."""
    found = [w for w in walk(root) if isinstance(w, tk.Toplevel) and w.title() == title]
    assert found, f"no window {title!r}"
    return found[-1]


def boxes(kind=None):
    """The titles of the message boxes shown in this check so far."""
    return [t for k, t, _m in guard.shown if kind in (None, k)]


class standing_in:
    """obj.name is `value` inside the with, and what it was after."""

    def __init__(self, obj, name, value):
        self.obj, self.name, self.value = obj, name, value

    def __enter__(self):
        self.old = getattr(self.obj, self.name)
        setattr(self.obj, self.name, self.value)

    def __exit__(self, *exc):
        setattr(self.obj, self.name, self.old)


# ---------------------------------------------------------------------------
# The Analyzer
# ---------------------------------------------------------------------------
def capture(note="A#3", hz=233.08):
    return {"note": note, "fundamental_freq": hz, "harmonics_db": [0.0, -3.0, -6.0, -10.0, -14.0],
            "harmonic_cents": [0.0] * 5, "timestamp": "2026-12-01 10:00:00", "n_frames": 30, "method": "free",
            "signal_level": 0.5, "spectral_centroid": 900.0}


def tone_preset(**extra):
    return {"horn_type": "Alto", "horn_make": "Yamaha", "horn_model": "62", "serial": "", "player": "P",
            "mouthpiece": "S80", "reed": "", "ligature": "", "mic_position": "", "room": "", "preamp": "",
            "mic_type": "condenser", "mic_model": "AT2020", "notes": "", "created": "2026-12-01", "sessions": [], **extra}


def fresh_analyzer(**presets):
    """The Analyzer with these presets in My Presets, nothing loaded and no run."""
    app._toner_presets.clear()
    app._toner_presets["My Presets"] = {n.replace("_", " "): p for n, p in presets.items()}
    app._toner_capture_state = None
    app._toner_active_library = app._toner_active_preset = app._toner_active_session = None
    app._toner_compare_runs = []
    app._toner_update_preset_label()


def unsaved_run():
    app._toner_active_session = {"date": "2026-12-26 10:00:00", "horn_type": "Alto", "captures": [capture(), capture("C4", 261.63)]}


def the_summary_keeps_a_run_kept_for_now():
    fresh_analyzer()
    unsaved_run()
    app._toner_show_coverage_summary()
    button(window("Capture Summary"), "Done").invoke()
    assert app._toner_has_unsaved_run(), "Done on the summary threw the run away"
    # a run that belongs to a preset is on disk: Done lets go of it, as before
    fresh_analyzer(Alto_A=tone_preset())
    app._toner_active_library, app._toner_active_preset = "My Presets", "Alto A"
    unsaved_run()
    with standing_in(app, "_toner_notes_dialog", lambda *a, **k: None):
        app._toner_show_coverage_summary()
        button(window("Capture Summary"), "Done").invoke()
    assert app._toner_active_session is None


def a_new_preset_asks_about_an_unsaved_run():
    for what in ("New Preset...", "Mutate..."):
        for answer in ("keep", "discard"):
            fresh_analyzer(Alto_A=tone_preset())
            unsaved_run()
            app._toner_open_preset_dialog()
            app._preset_listbox.selection_set(0)
            app._toner_on_preset_selected()
            asked = []
            with standing_in(app, "_toner_ask_unsaved_run", lambda reason: asked.append(reason) or answer):
                if answer == "discard":
                    guard.expect("Discard run", answer=True)
                button(window("Preset Library"), what).invoke()
            assert asked, f"{what} did not ask where the unsaved run goes"
            forms = [w.title() for w in walk(root) if isinstance(w, tk.Toplevel) and w.title() != "Preset Library"]
            if answer == "keep":
                assert app._toner_has_unsaved_run() and not forms, (what, forms)
            else:
                assert forms, f"{what}: the form did not open after the run was discarded"
                [w.destroy() for w in root.winfo_children() if isinstance(w, tk.Toplevel)]


def the_library_waits_while_a_capture_runs():
    takes_away = ("Load", "Capture", "Record first", "New Preset...", "Mutate...", "Delete", "Import Audio File...")
    fresh_analyzer(Alto_A=tone_preset(), Alto_B=tone_preset())
    app._toner_load_preset("My Presets", "Alto A")
    app._toner_open_preset_dialog()
    app._preset_listbox.selection_set(1)
    app._toner_on_preset_selected()
    lib = window("Preset Library")

    def states():
        return {t: str(button(lib, t).cget("state")) for t in takes_away + ("Close",)}
    assert set(states().values()) == {"normal"}, states()
    app._toner_toggle_capture()                 # the strip's Capture, the library still open behind it
    assert app._toner_capture_state is not None
    during = states()
    app._toner_library_close()
    app._toner_open_preset_dialog()             # and opened while it runs
    lib = window("Preset Library")
    app._preset_listbox.selection_set(1)
    app._toner_on_preset_selected()
    opened = states()
    app._toner_stop_capture()
    after = states()
    for s in (during, opened):
        assert all(s[t] == "disabled" for t in takes_away) and s["Close"] == "normal", s
    assert set(after.values()) == {"normal"}, after


def no_sound_input_is_said_on_the_chart():
    fresh_analyzer()
    app.notebook.select(app.toner_tab_frame)            # app._toner_start is stood in for by main()
    root.update()

    def said():
        app._toner_draw_chart()
        cv = app._toner_chart_canvas
        return [cv.itemcget(i, "text") for i in cv.find_withtag("chart") if cv.type(i) == "text"]
    engine = app._toner_engine
    try:
        assert not app._toner_harmonics_on() and not app._toner_spectrum_canvas.winfo_viewable()
        with standing_in(engine, "start", lambda device=None, **k: (False, "no input device")):
            REAL["_toner_start"]()
        assert "Audio error: no input device" in said(), said()
        app._toner_show_stream_error("The stream stopped")      # and one that dies later, with its way back
        assert {"The stream stopped", "Click here to retry"} <= set(said()), said()
        with standing_in(engine, "start", lambda device=None, **k: (True, None)), \
                standing_in(app, "_toner_animate", lambda: None), \
                standing_in(app, "_toner_start", REAL["_toner_start"]):
            app._toner_retry()
        app._toner_stop()
        assert not [t for t in said() if "stopped" in t or "error" in t.lower()], said()
    finally:
        app._toner_error_state = None
        app.notebook.select(app.pad_tab)
        root.update()


def a_guided_note_goes_on_after_another_tab():
    fresh_analyzer()
    engine = app._toner_engine
    with standing_in(app, "_toner_animate", lambda: None), standing_in(engine, "synthetic_hz", 220.0):
        try:
            for state, kept in (("calibration", True), (None, False)):
                app._toner_capture_state = None
                REAL["_toner_start"]()
                engine._samples_in = 10 * 44100          # ten seconds into the run, a note just begun
                app._toner_capture_state = state
                app._toner_stop()                        # the Tuner tab and back
                REAL["_toner_start"]()
                assert (engine.audio_time_s >= 10.0) is kept, (state, engine.audio_time_s)
        finally:
            app._toner_capture_state = None
            app._toner_stop()


def accents_reach_the_exported_picture():
    import io
    import intonation_chart as C
    from PIL import Image

    def ink(text):
        prim = {"kind": "text", "x": 100, "y": 20, "text": text, "color": C.TEXT, "anchor": "center", "size": C.FONT_PX}
        return Image.open(io.BytesIO(C.render_png([prim], 200, 40, 2))).convert("L").tobytes()
    blank = ink(" ")
    for a, b in (("Ren\u00e9", "Ren\u00fc"), ("M\u00fcller", "M\u00e9ller"), ("A \u2014 B", "A \u00df B")):
        assert ink(a) != blank and ink(a) != ink(b), f"{a!r} and {b!r} are drawn alike: boxes for letters"
    # a text with none is drawn by the same font as ever, to the pixel
    with standing_in(C, "_SYSTEM_FONTS", ()):
        plain = ink("Alto A")
    assert ink("Alto A") == plain


DEVICES = [(3, "Built-in Microphone"), (7, "USB Audio")]


def with_two_microphones(open_dialog, title, use):
    """Open a settings dialog on a computer with these two sound inputs, and use(its window)."""
    app.settings["audio_input_device"], app.settings["audio_input_device_name"] = None, ""
    with standing_in(config, "get_input_devices", lambda *a, **k: list(DEVICES)), \
            standing_in(app, "_rescan_audio_devices", lambda: True):
        config.set_input_device(app.settings, 7, DEVICES)
        open_dialog()
        use(window(title))


def the_analyzer_settings_keep_the_microphone_picked():
    def use(dlg):
        lb = [w for w in walk(dlg) if isinstance(w, tk.Listbox)][0]
        lb.selection_clear(0, "end")
        lb.selection_set(1)
        entry = [w for w in walk(dlg) if w.winfo_class() == "Entry"][0]
        entry.selection_range(0, "end")                 # the pitch field, marked to type over
        root.update()
        assert lb.curselection() == (1,), f"the pick is gone: {lb.curselection()}"
        button(dlg, "OK").invoke()
        assert config.input_device_for(app.settings, DEVICES) == 3, app.settings["audio_input_device_name"]
    with_two_microphones(app._toner_open_settings, "Analyzer Settings", use)


def the_tuner_settings_show_the_microphone_in_use():
    import gc

    def use(dlg):
        gc.collect()
        root.update()
        shown = [w.get() for w in walk(dlg) if isinstance(w, ttk.Combobox)]
        assert "USB Audio" in shown, shown
    with_two_microphones(app._tuner_open_settings, "Tuner Settings", use)


def an_import_is_what_the_program_goes_on_with():
    folder = tempfile.mkdtemp(dir=TMP)
    config_dir = config.get_config_dir()
    settings = {"tooling_settings": {"sheet_width": "17", "holder_layer_count": 5}, "units": "mm",
                "tuner_settings": {"reference_pitch": 443.0, "sensitivity": 71}, "toner_settings": {"sax_type": "Baritone"}}
    tones = {"Old Library": {"Bari": tone_preset(horn_type="Baritone", sessions=[{"date": "2026-11-01 09:00:00", "captures": [capture()]}])}}
    for name, data in (("app_settings.json", settings), ("toner_data.json", tones)):
        with open(os.path.join(folder, name), "w", encoding="utf-8") as f:
            json.dump(data, f)
    guard.expect("Confirm Import", answer=True)
    with standing_in(filedialog, "askdirectory", lambda **k: folder):
        app.on_import_settings_folder()
    assert boxes() == ["Confirm Import", "Import Complete"], guard.shown
    root.update()
    # what leaving the program would write
    with standing_in(root, "destroy", lambda: None):
        app.on_exit()
    with open(os.path.join(config_dir, "app_settings.json"), encoding="utf-8") as f:
        after = json.load(f)
    seen = (after["tooling_settings"]["sheet_width"], after["tooling_settings"]["holder_layer_count"],
            after["tuner_settings"]["reference_pitch"], after["tuner_settings"]["sensitivity"], after["toner_settings"]["sax_type"])
    assert seen == ("17", 5, 443.0, 71, "Baritone"), f"the imported settings were replaced: {seen}"
    assert app.die_width_var.get() == "17", app.die_width_var.get()
    # and a capture's save after it keeps the imported tones
    app._toner_presets.setdefault("My Presets", {})["New"] = tone_preset()
    app._toner_active_library, app._toner_active_preset = "My Presets", "New"
    app._toner_active_session = {"date": "2026-12-26 11:00:00", "captures": [capture()]}
    app._toner_save_active_session()
    with open(os.path.join(config_dir, "toner_data.json"), encoding="utf-8") as f:
        on_disk = json.load(f)
    assert "Old Library" in on_disk and on_disk["Old Library"]["Bari"]["sessions"], f"the imported tones are gone: {list(on_disk)}"
    app._toner_active_library = app._toner_active_preset = app._toner_active_session = None


def a_refused_export_leaves_the_file_there_alone():
    path = os.path.join(TMP, "plate.gcode")
    kerfs = {m: app.settings["gcode_settings"][m].get("kerf_width") for m in ("basswood", "cork")}
    try:
        for m in kerfs:
            app.settings["gcode_settings"][m]["kerf_width"] = 30.0          # wider than the parts: refused
        app.crescent_list[:] = []
        for handler in (app._on_generate_organizer_gcode, app._on_generate_crescent_gcode):
            with open(path, "w", encoding="utf-8") as f:
                f.write("the user's file")
            with standing_in(filedialog, "asksaveasfilename", lambda **k: path):
                handler()
            assert boxes("showerror") == ["Invalid Input"], (handler.__name__, guard.shown)
            guard.shown.clear()
            assert os.path.exists(path), f"{handler.__name__} deleted the file it was to replace"
            with open(path, encoding="utf-8") as f:
                assert f.read() == "the user's file", handler.__name__
            os.remove(path)
            with standing_in(filedialog, "asksaveasfilename", lambda **k: path):
                handler()
            guard.shown.clear()
            assert not os.path.exists(path), "a refused export left a file behind"
    finally:
        for m, k in kerfs.items():
            app.settings["gcode_settings"][m]["kerf_width"] = k


class WebFile:
    """What urlopen gives back for a file on the website."""

    def __init__(self, data):
        self.data = json.dumps(data).encode("utf-8")

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        pass

    def read(self):
        return self.data


def matts_key_heights_leave_the_users_own_alone():
    import urllib.request
    before = dict(app.key_presets)
    try:
        app.key_presets["Matt's Library"] = {"My own Buescher": {"heights": {}}, "Mark VI": {"heights": {"old": "1"}}}
        guard.expect("Overwrite Existing?", answer=True)
        with standing_in(urllib.request, "urlopen", lambda *a, **k: WebFile({"M": {"Mark VI": {"heights": {"new": "2"}}}})):
            app.on_import_matts_key_heights()
        lib = app.key_presets["Matt's Library"]
        assert set(lib) == {"My own Buescher", "Mark VI"}, f"the user's own set is gone: {list(lib)}"
        assert lib["Mark VI"]["heights"] == {"new": "2"}, lib
    finally:
        app.key_presets.clear()
        app.key_presets.update(before)
        config.save_presets(app.key_presets, config.KEY_PRESET_FILE)


def open_sizing_rules(**settings):
    """The Sizing Rules window on the app's settings with these changed: (its object, its window)."""
    app.settings.update(settings)
    made = []

    class Window(ui_dialogs.OptionsWindow):
        def __init__(self, *a, **k):
            made.append(self)
            super().__init__(*a, **k)
    import main
    with standing_in(main, "OptionsWindow", Window):
        app.open_options_window()
    return made[0]


A_RANGE = {"min_size": 5.0, "max_size": 20.0, "felt_offset": 0.75, "card_to_felt_offset": 0.5, "leather_wrap_multiplier": 1.0,
           "min_hole_size": 16.5, "felt_thickness": 3.175, "felt_thickness_unit": "mm"}


def a_blank_range_field_is_said_in_words():
    raised = []
    w = open_sizing_rules(sizing_range_mode="range", sizing_ranges=[dict(A_RANGE)])
    with standing_in(root, "report_callback_exception", lambda *e: raised.append(e[1])):
        for typed in ("", "7,5", "abc"):
            for add, var in ((w._add_sizing_range, w.sizing_range_min_var), (w._add_range, w.range_min_var),
                             (w._add_eng_settings_range, w.eng_settings_range_min_var),
                             (w._add_eng_placement_range, w.eng_placement_range_min_var), (w._update_sizing_range, w.sizing_range_min_var)):
                var._tk.globalsetvar(var._name, typed)
                try:
                    add()
                except tk.TclError as e:
                    raise AssertionError(f"{typed!r} in a range field: the app's Unexpected Error box ({e})") from None
                assert boxes() == ["Invalid value"], (typed, add.__name__, guard.shown)
                guard.shown.clear()
    assert len(w.sizing_ranges) == 1


def a_range_changed_without_update_is_asked_about():
    editors = (("sizing", "sizing_range_felt_offset_var", "sizing_ranges", "felt_offset", 1.25),
               ("dart", "range_overwrap_var", "dart_ranges", "overwrap", 0.8))
    dart = {"min_size": 5.0, "max_size": 20.0, "overwrap": 0.5, "wrap_bonus": 0.75, "frequency_multiplier": 1.0,
            "shape_factor": 0.5, "engraving_on": True}
    for which, field, key, name, typed in editors:
        for answer in (True, False, None):
            before = {"sizing": 0.75, "dart": 0.5}[which]
            w = open_sizing_rules(sizing_range_mode="range", sizing_ranges=[dict(A_RANGE)], dart_range_mode="range",
                                  dart_ranges=[dict(dart)], darts_enabled=True)
            assert not w._is_dirty(), "a window nobody touched"
            getattr(w, field).set(typed)
            guard.expect("Range not updated", answer=answer)
            if answer:
                guard.expect("Save changes as a preset?", answer=False)      # its No goes back to the window
            w.on_apply()
            asked = boxes("askyesnocancel")
            assert asked == ["Range not updated"], f"{which}: Apply dropped the edit without a word ({guard.shown})"
            assert getattr(w, key)[0][name] == (typed if answer else before), (which, answer, getattr(w, key))
            assert w.top.winfo_exists() == (answer is not False), (which, answer)     # left out: nothing changed, applied
            guard.shown.clear()
            if w.top.winfo_exists():
                w.top.destroy()


def open_gcode_settings():
    """The Pad Maker's G-code Settings window: its object."""
    made = []

    class Window(ui_dialogs.GcodeSettingsWindow):
        def __init__(self, *a, **k):
            made.append(self)
            super().__init__(*a, **k)
    import main
    with standing_in(main, "GcodeSettingsWindow", Window):
        app.open_gcode_settings_window()
    return made[0]


def pad_job(pads="18.0 x 2", material="felt", folder=None):
    """The Pad Maker filled in with an ordinary job on a 12 x 12 inch sheet."""
    app.settings["units"] = "in"
    app.scrap_mode_var.set(False)
    app.preview_var.set(False)
    for name, var in app.material_vars.items():
        var.set(name == material)
    for entry, text in ((app.width_entry, "12"), (app.height_entry, "12"), (app.filename_entry, "job")):
        entry.delete(0, "end")
        entry.insert(0, text)
    app.pad_entry.delete("1.0", "end")
    app.pad_entry.insert("1.0", pads)
    app.hole_var.set("No center holes")
    return folder or tempfile.mkdtemp(dir=TMP)


def numbers_no_laser_can_run_are_refused():
    import copy
    keep = copy.deepcopy(app.settings["gcode_settings"])
    cases = (("cut", "speed", 0), ("cut", "speed", -100), ("cut", "power", 150), ("hole", "speed", 0), ("cut", "power", -5),
             ("engraving", "speed", -1))
    for op, what, value in cases:
        w = open_gcode_settings()
        w.vars["felt"][op][what].set(value)
        w._on_apply_clicked()
        assert boxes() == ["Invalid Input"], f"{op} {what} {value} was taken ({guard.shown})"
        assert app.settings["gcode_settings"] == keep and w.top.winfo_exists()
        guard.shown.clear()
        w.top.destroy()
    w = open_gcode_settings()                                   # an engraving at 0 means "not set" and stays allowed
    w.vars["felt"]["engraving"]["speed"].set(0)
    guard.expect("Unsaved changes", answer=False)
    w._on_apply_clicked()
    assert app.settings["gcode_settings"]["felt"]["engraving_speed"] == 0 and not w.top.winfo_exists()
    app.settings["gcode_settings"] = keep
    w = open_gcode_settings()
    w.return_speed_var.set(0)
    w._on_apply_clicked()
    assert boxes("showerror") == ["Invalid Input"], guard.shown


def a_job_with_such_numbers_writes_no_file():
    import copy
    keep = copy.deepcopy(app.settings["gcode_settings"])
    try:
        for key, value in (("cut_speed", 0), ("cut_speed", -100), ("engraving_speed", 0)):       # saved by 3.01 or by hand
            folder = pad_job()
            app.settings["gcode_settings"] = copy.deepcopy(keep)
            app.settings["gcode_settings"]["felt"].update({"engraving_mode": "line", key: value})
            with standing_in(filedialog, "askdirectory", lambda **k: folder):
                app.on_generate_gcode()
            text = "".join(open(os.path.join(folder, f), encoding="utf-8").read() for f in os.listdir(folder))
            assert boxes() == ["Invalid Input"] and not text, (key, value, guard.shown, [ln for ln in text.split("\n") if "F0" in ln or "F-" in ln][:2])
            guard.shown.clear()
    finally:
        app.settings["gcode_settings"] = keep
    app.kerf_use_existing_var.set(False)
    for speed, power in (("0", "50"), ("-20", "50"), ("300", "500")):
        app.kerf_speed_var.set(speed)
        app.kerf_power_var.set(power)
        with standing_in(filedialog, "asksaveasfilename", lambda **k: ""):
            app._on_generate_kerf_gcode()
        assert boxes() == ["Invalid Input"], (speed, power, guard.shown)
        guard.shown.clear()
    app.kerf_use_existing_var.set(True)
    from gcode_engine import generate_gcode_footer
    assert not [ln for ln in generate_gcode_footer(return_speed=0) + generate_gcode_footer(return_speed=-5) if "F0" in ln or "F-" in ln]


def files_in(folder):
    return {f: os.path.getsize(os.path.join(folder, f)) for f in sorted(os.listdir(folder))}


def die_sheet_300_mm():
    for var, value in ((app.die_units_var, "mm"), (app.die_width_var, "300"), (app.die_height_var, "300")):
        var.set(value)


def a_file_name_with_a_colon_or_slash_still_gives_the_file():
    die_sheet_300_mm()
    names = ["a/b"] + (["Bari: low", "what?", "..\\up"] if sys.platform == "win32" else [])
    for name in names:
        for generate, ext in ((app.on_generate_svg, "svg"), (app.on_generate_gcode, "gcode")):
            folder = pad_job()
            app.filename_entry.delete(0, "end")
            app.filename_entry.insert(0, name)
            with standing_in(filedialog, "askdirectory", lambda **k: folder):
                generate()
            made = files_in(folder)
            assert boxes("showerror") == [], (name, guard.shown)
            shown = app.filename_entry.get()
            assert list(made) == [f"{shown}_felt.{ext}"] and made[f"{shown}_felt.{ext}"] > 500, f"{name!r} gave {made}"
            guard.shown.clear()
        # the Tooling tab's names go to the save dialog as a suggestion, which fails on such a name
        app.die_filename_var.set(name)
        app.die_size_entry.delete("1.0", "end")
        app.die_size_entry.insert("1.0", "18")
        asked = []
        with standing_in(filedialog, "asksaveasfilename", lambda **k: asked.append(k["initialfile"]) or ""):
            app._on_generate_die_svg()
        assert asked and not set(asked[0]) & set("/" if sys.platform != "win32" else '<>:"/\\|?*'), (name, asked, guard.shown)


def an_svg_scrap_after_frame_and_cut_asks_for_its_folder():
    folder = pad_job(pads="18.0 x 3")
    app.scrap_mode_var.set(True)
    here = files_in(os.getcwd())
    try:
        app._start_scrap_session([{"size": 18.0, "qty": 3}], "felt", "", 0)      # as Frame & Cut starts one: no folder
        with standing_in(filedialog, "askdirectory", lambda **k: folder):
            app.on_generate_svg()
        assert not boxes("showerror"), guard.shown
        assert files_in(os.getcwd()).keys() == here.keys(), "the scrap's file went into the program's own folder"
        assert list(files_in(folder)) == ["job_felt_scrap1.svg"], (files_in(folder), guard.shown)
    finally:
        app._clear_scrap_session()
        app.scrap_mode_var.set(False)


def a_center_hole_bigger_than_the_pad_is_refused():
    def run(hole, generate, material="felt"):
        folder = pad_job(material=material)
        app.hole_var.set("Custom")
        app.custom_hole_entry.config(state="normal")
        app.custom_hole_entry.delete(0, "end")
        app.custom_hole_entry.insert(0, hole)
        with standing_in(filedialog, "askdirectory", lambda **k: folder):
            generate()
        return list(files_in(folder))
    try:
        for generate in (app.on_generate_svg, app.on_generate_gcode):
            for material in ("felt", "card"):
                made = run("35", generate, material)
                assert not made and boxes() == ["Error"], f"a 35 mm hole in an 18 mm {material} disc was written: {made} {guard.shown}"
                guard.shown.clear()
            assert len(run("5", generate)) == 1 and not boxes("showerror"), guard.shown          # an ordinary custom hole
            guard.shown.clear()
    finally:
        app.hole_var.set("No center holes")


def die_sizes_that_cannot_be_read_or_made_are_said():
    die_sheet_300_mm()
    folder = tempfile.mkdtemp(dir=TMP)
    path = os.path.join(folder, "dies.svg")

    def run(text, generate):
        app.die_scrap_var.set(False)
        app.die_size_entry.delete("1.0", "end")
        app.die_size_entry.insert("1.0", text)
        if os.path.exists(path):
            os.remove(path)
        with standing_in(filedialog, "asksaveasfilename", lambda **k: path):
            generate()
        shown = boxes()
        guard.shown.clear()
        return shown, os.path.exists(path)
    for generate in (app._on_generate_die_svg, app._on_generate_die_gcode):
        for text in ("18mm, 20", "10-12-14, 20", "nan, 20", "1-inf, 20"):
            guard.expect("Some sizes skipped", answer=False)
            shown, made = run(text, generate)
            assert shown == ["Some sizes skipped"] and not made, (text, shown, made)
        guard.expect("Some sizes skipped", answer=True)
        shown, made = run("18mm, 20", generate)
        assert made and shown == ["Some sizes skipped", "Done"], (shown, made)
        for text in ("75", "0", "18, 70"):
            shown, made = run(text, generate)
            assert shown == ["Error"] and not made, (text, shown, made)
        assert run("18, 19.5-20.5, 42", generate) == (["Done"], True)                       # an ordinary list


def a_key_height_set_can_be_saved_on_a_new_install():
    keep = {k: dict(v) for k, v in app.key_presets.items()}
    try:
        app.key_presets.clear()
        app.update_key_library_dropdown()
        for field, text in (("make", "Conn"), ("model", "New Wonder"), ("size", "Alto")):
            app.key_field_vars[field].set(text)
        answers = iter(["My Conn", "My Presets"])
        with standing_in(simpledialog, "askstring", lambda *a, **k: next(answers)):
            app.on_save_key_preset()
        assert boxes() == ["Preset Saved"], guard.shown
        assert app.key_presets["My Presets"]["My Conn"]["make"] == "Conn"
        assert app.key_library_var.get() == "My Presets" and list(app.key_preset_menu["values"]) == ["My Conn"]
    finally:
        app.key_presets.clear()
        app.key_presets.update(keep)
        config.save_presets(app.key_presets, config.KEY_PRESET_FILE)
        app.update_key_library_dropdown()


def a_height_with_a_comma_is_converted_too():
    from library_features import convert_height
    assert convert_height("3,5", "mm", "in") == convert_height("3.5", "mm", "in") == "0.1378"
    assert convert_height("0,25", "in", "mm") == "6.35" and convert_height("open", "mm", "in") == "open"
    assert convert_height("3,5", "mm", "mm") == "3,5"


def import_file(run, data):
    """What `run` (an import from a file) offers when the file holds `data`: the names in its window,
    all of them then imported into the library My Presets; [] when it refuses the file."""
    path = os.path.join(tempfile.mkdtemp(dir=TMP), "import.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f)

    class Target:
        def __init__(self, *a):
            pass

        def get_target_library(self):
            return "My Presets"
    offered = []
    import library_features
    import main
    with standing_in(filedialog, "askopenfilename", lambda **k: path), standing_in(main, "ImportTargetWindow", Target), \
            standing_in(library_features, "ImportTargetWindow", Target):
        run()
    for w in root.winfo_children():
        if isinstance(w, ui_dialogs.ImportPresetsWindow):
            offered = sorted(w.vars)
            w.import_selected()
    return offered


def a_whole_library_file_imports_its_presets():
    alto, flute = {"pads": "18.0 x 2\n", "notes": "mine"}, "7.0 x 4\n"
    heights = {"make": "Conn", "model": "M", "size": "Alto", "units": "mm", "heights": {"low_b": "3.0"}}
    for run, presets, good in ((app.on_import_pad_presets, app.pad_presets, {"Alto": alto, "Old": flute}),
                               (app.on_import_key_sets, app.key_presets, {"Conn 1": heights})):
        keep = {k: dict(v) for k, v in presets.items()}
        try:
            for wrap, names in ((False, sorted(good)), (True, sorted(f"[Horns] {n}" for n in good))):
                presets.clear()
                assert import_file(run, {"Horns": good} if wrap else good) == names, "the file's presets are not what is offered"
                assert presets["My Presets"] == good, presets
                assert boxes("showerror") == []
                guard.shown.clear()
            for data in ({"a": 5, "b": [1]}, {"a": {"b": 5}}, {"felt_offset": 0.75, "zones": {"on": True}}):
                presets.clear()
                assert import_file(run, data) == [] and boxes() == ["Import Error"], (data, guard.shown)
                assert not any(presets.values()), presets
                guard.shown.clear()
            assert import_file(run, {**good, "junk": 7}) == sorted(good)                # one bad entry does not cost the rest
            guard.shown.clear()
        finally:
            presets.clear()
            presets.update(keep)
            config.save_presets(presets, config.PAD_PRESET_FILE if presets is app.pad_presets else config.KEY_PRESET_FILE)
            app.update_pad_library_dropdown()
            app.update_key_library_dropdown()


def only_tone_presets_are_imported_as_such():
    import copy
    import toner_tab
    keep = copy.deepcopy(app._toner_presets)
    good = tone_preset()

    def run(data):
        path = os.path.join(tempfile.mkdtemp(dir=TMP), "import.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f)
        app._toner_presets.clear()
        with standing_in(filedialog, "askopenfilename", lambda **k: path), \
                standing_in(toner_tab, "save_tone_presets", lambda *a, **k: True):
            app._toner_import_presets()
        shown = boxes()
        guard.shown.clear()
        return shown, {lib: sorted(p) for lib, p in app._toner_presets.items()}
    try:
        for data in ({"a": {"b": 5}}, {"My Presets": {"Alto": {"pads": "18.0 x 2", "notes": ""}}}, {"a": 1},
                     {"format": "x", "format_version": 1, "libraries": {"L": {"P": [1]}}}):
            assert run(data) == (["Invalid Format"], {}), (data, app._toner_presets)
        assert run({"Horns": {"One": good}}) == (["Import Complete"], {"Horns": ["One"]})
        assert run({"One": good}) == (["Import Complete"], {"Imported": ["One"]})
        assert run({"Horns": {"One": good, "junk": 3}}) == (["Import Complete"], {"Horns": ["One"]})
    finally:
        app._toner_presets.clear()
        app._toner_presets.update(keep)


def the_center_button_says_ctr_at_start_when_it_is():
    keep = app.edge_bias_var.get()
    if hasattr(app, "_last_center_mode"):                                               # as when the program has just started
        del app._last_center_mode
    try:
        app.edge_bias_var.set("center")
        app._update_edge_bias_display()
        assert app._edge_bias_buttons["center"].cget("text") == "ctr", app._edge_bias_buttons["center"].cget("text")
        app._set_edge_bias("nw")
        assert app._edge_bias_buttons["center"].cget("text") == "ctr"                    # a direction leaves the label
        app._set_edge_bias("off")
        assert app._edge_bias_buttons["center"].cget("text") == "off"
    finally:
        app._set_edge_bias(keep)


def a_pad_preset_named_load_can_be_deleted():
    app.pad_presets.setdefault("My Presets", {})["Loaner alto"] = {"pads": "18.0 x 2", "notes": ""}
    app.pad_presets["My Presets"]["Load test"] = {"pads": "18.0 x 2", "notes": ""}
    app.update_pad_library_dropdown()
    app.pad_library_var.set("My Presets")
    app.on_pad_library_selected()
    app.pad_preset_var.set("Load test")
    guard.expect("Delete Pad Preset", answer=True)
    app.on_delete_pad_preset()
    assert "Load test" not in app.pad_presets["My Presets"], "still there"
    guard.shown.clear()
    app.on_delete_pad_preset()                                                          # nothing picked: said, nothing deleted
    assert boxes() == ["Delete Error"] and "Loaner alto" in app.pad_presets["My Presets"], guard.shown
    del app.pad_presets["My Presets"]["Loaner alto"]
    config.save_presets(app.pad_presets, config.PAD_PRESET_FILE)


class Question(tk.Toplevel):
    """Stands in for a window opened from another: takes the grab, and is closed with this answer."""
    answer = None

    def __init__(self, parent, *a, **k):
        super().__init__(parent)
        self.update()
        self.grab_set()
        self.result = type(self).answer
        self.destroy()


def the_main_window_stays_out_of_reach():
    w = open_gcode_settings()
    w.gcode_presets["felt"] = {"Mine": w._capture_material_to_dict("felt")}
    w._refresh_gcode_preset_combo("felt", select="Mine")
    w.top.update()
    assert root.grab_current() == w.top
    with standing_in(ui_dialogs, "SaveSizingPresetDialog", Question):
        for Question.answer in (None, {"name": "Second"}):
            w._on_save_gcode_preset("felt")
            assert root.grab_current() == w.top, "Save as preset let the main window go"
    for answer in (None, "Third"):
        with standing_in(simpledialog, "askstring", lambda *a, **k: (Question(w.top), answer)[1]):
            w._on_rename_gcode_preset("felt")
        assert root.grab_current() == w.top, "Rename let the main window go"
    w.top.destroy()
    position = tk.Toplevel(root)                                                        # the laser's position window
    position.update()
    position.grab_set()
    with standing_in(ui_dialogs, "LidClosedDialog", Question):
        Question.answer = False
        assert ui_dialogs.FalconRunDialog._remind_lid_closed(position) is False
    assert root.grab_current() == position, "No on the lid question let the main window go"


def deleting_the_loaded_preset_unloads_it():
    fresh_analyzer(Conn=tone_preset(sessions=[{"date": "2026-12-01 10:00:00", "horn_type": "Alto", "captures": [capture()]}]))
    app.notebook.select(app.toner_tab_frame)            # the chart is drawn while it is on the page
    root.update()
    app._toner_load_preset("My Presets", "Conn")
    app._toner_draw_chart()

    def texts():
        c = app._toner_chart_canvas
        return [c.itemcget(i, "text") for i in c.find_all() if c.type(i) == "text"]
    assert app._toner_preset_label.cget("text") == "Conn" and "Conn" in texts(), texts()
    app._toner_open_preset_dialog()
    app._preset_listbox.selection_set(0)
    app._toner_on_preset_selected()
    guard.expect("Delete Preset", answer=True)
    app._toner_delete_preset()
    assert app._toner_preset_label.cget("text") == "no preset", app._toner_preset_label.cget("text")
    deadline = time.monotonic() + 5
    while "Conn" in texts() and time.monotonic() < deadline:
        root.update()
        time.sleep(0.02)
    assert "Conn" not in texts(), "the chart still shows the deleted preset"
    app.notebook.select(0)


def a_mutated_preset_keeps_the_fields_settings_hides():
    source = tone_preset(serial="12345", reed="Java 3", ligature="Rovner", room="shop", mic_position="bell", preamp="Focusrite",
                         notes="n", key_heights=None)
    fresh_analyzer(Conn=source)
    keep = app.settings.get("visible_preset_fields")
    app.settings["visible_preset_fields"] = {k: False for k in ("serial", "reed", "ligature", "room", "mic_position", "preamp", "notes")}
    try:
        app._toner_open_preset_dialog()
        rows = app._preset_listbox.get(0, "end")
        app._preset_listbox.selection_set(next(i for i, text in enumerate(rows) if "Conn" in text))
        app._toner_on_preset_selected()
        app._toner_mutate_preset()
        dlg = window("Mutate Preset")
        entries = [w for w in walk(dlg) if w.winfo_class() == "Entry"]
        next(w for w in entries if not w.get()).insert(0, "Conn other mouthpiece")
        next(w for w in entries if w.get() == "S80").delete(0, "end")
        next(w for w in entries if not w.get()).insert(0, "Link 6")
        button(dlg, "Save as New").invoke()
        made = app._toner_presets["My Presets"]["Conn other mouthpiece"]
        assert made["mouthpiece"] == "Link 6" and made["sessions"] == []
        lost = [k for k in ("serial", "reed", "ligature", "room", "mic_position", "preamp") if made[k] != source[k]]
        assert not lost, f"lost: {lost}"
    finally:
        app.settings["visible_preset_fields"] = keep if keep is not None else dict(config.DEFAULT_SETTINGS["visible_preset_fields"])


def a_damaged_file_does_not_replace_the_users_library():
    mine = {"My Presets": {"Alto": {"pads": "18.0 x 2", "notes": ""}}}
    config.save_presets(mine, config.PAD_PRESET_FILE)
    for data in (b'{"My Presets": {"Al', b"", b"[1, 2]"):
        folder = tempfile.mkdtemp(dir=TMP)
        with open(os.path.join(folder, "pad_presets.json"), "wb") as f:
            f.write(data)
        guard.expect("Confirm Import", answer=True)            # asked on the program as it was, which then copied the file
        with standing_in(filedialog, "askdirectory", lambda **k: folder):
            app.on_import_settings_folder()
        guard.reset()
        assert config.read_json(config.PAD_PRESET_FILE) == mine, f"the good library is gone ({data!r}, {guard.shown})"
        assert boxes() == ["Import Error"], guard.shown
        guard.shown.clear()


def capture_stays_on_the_page_with_a_preset_loaded():
    fresh_analyzer(**{"Selmer_Mark_VI_tenor_1965": tone_preset(mic_model="Audio-Technica AT2020")})
    if root.state() == "zoomed":
        return

    def width_settles():        # the window goes back to its own width a moment after the tab is left
        deadline = time.monotonic() + 5
        while (getattr(app, "_analyzer_restore", None) or {}).get("outcome") == "pending" and time.monotonic() < deadline:
            root.update()
            time.sleep(0.02)
        return root.winfo_width()
    app.notebook.select(0)
    root.update()
    before = width_settles()
    app.notebook.select(app.toner_tab_frame)
    root.update()
    app._toner_load_preset("My Presets", "Selmer Mark VI tenor 1965")

    def seen():
        root.update()
        b = app._toner_capture_btn
        return b.winfo_ismapped() and b.winfo_rootx() + b.winfo_width() <= root.winfo_rootx() + root.winfo_width()
    deadline = time.monotonic() + 5
    while not seen() and time.monotonic() < deadline:
        time.sleep(0.02)
    assert seen(), f"no Capture button on the page: window {root.winfo_width()} px, the strip needs {app._analyzer_strip_need_px()}"
    app._toner_unload_preset()
    app.notebook.select(0)
    root.update()
    after = width_settles()
    assert after == before, f"the window stayed at {after}, it was {before}"


def an_import_counts_only_real_conflicts():
    keep = {k: dict(v) for k, v in app.pad_presets.items()}
    try:
        app.pad_presets.clear()
        file = {"[Horns] Alto": {"pads": "18.0 x 2", "notes": ""}, "[Horns] Tenor": {"pads": "20.0 x 2", "notes": ""}}
        for renamed in (0, 2):                          # as the program exports them; then once more over themselves
            import_file(app.on_import_pad_presets, file)
            said = [args[-1] for args in guard.shown if args[1] == "Import Successful"]
            assert said and f"Renamed due to conflicts: {renamed} " in said[0], (renamed, said)
            guard.shown.clear()
        assert sorted(app.pad_presets["My Presets"]) == ["Alto", "Alto*", "Tenor", "Tenor*"]
    finally:
        app.pad_presets.clear()
        app.pad_presets.update(keep)
        config.save_presets(app.pad_presets, config.PAD_PRESET_FILE)
        app.update_pad_library_dropdown()


def the_fill_density_stays_where_it_was_put():
    keep = app.settings["gcode_settings"]["felt"]["filled_line_spacing"]
    try:
        for place in (25, 77, 68):
            app.settings["gcode_settings"]["felt"]["filled_line_spacing"] = round(0.3 - place / 100 * 0.22, 3)     # as saved
            w = open_gcode_settings()
            got = w.vars["felt"]["fill_density"].get()
            w.top.destroy()
            root.update()
            assert got == place, f"saved at {place}, comes back at {got}"
    finally:
        app.settings["gcode_settings"]["felt"]["filled_line_spacing"] = keep


def every_preset_field_tick_is_remembered():
    fields = ("serial", "reed", "ligature", "mic_position", "room", "preamp", "notes")     # the ticks in Analyzer Settings
    keep = config.load_settings()
    try:
        for on in (True, False):
            config.save_settings({**keep, "visible_preset_fields": dict.fromkeys(fields, on)})
            got = config.load_settings()["visible_preset_fields"]
            assert got == dict.fromkeys(fields, on), got
    finally:
        config.save_settings(keep)


def the_group_table_stands_under_its_headings():
    run = {"date": "2026-12-26 10:00:00", "horn_type": "Alto", "captures": [capture(), capture("C4", 261.63)]}
    fresh_analyzer(One=tone_preset(sessions=[run]), Two=tone_preset(sessions=[run]))
    app._toner_show_group_report([(n, p) for n, p in app._toner_presets["My Presets"].items()])
    top = [w for w in root.winfo_children() if isinstance(w, tk.Toplevel)][-1]
    root.update()

    def labels(w):
        for c in w.winfo_children():
            if isinstance(c, tk.Label):
                yield c
            yield from labels(c)
    middle = {}
    for c in labels(top):
        middle.setdefault(c.cget("text"), []).append(c.winfo_rootx() + c.winfo_width() / 2)
    heads = [middle[h][0] for h in ("Sess", "Caps", "Notes", "Cmpx", "Warm")]
    below = next(c.winfo_rooty() for c in labels(top) if c.cget("text") == "Warm")
    rows = [c for c in labels(top) if c.winfo_rooty() > below and c.cget("text").endswith("%")]
    top_row = min(c.winfo_rooty() for c in rows)
    cells = sorted(c.winfo_rootx() + c.winfo_width() / 2 for c in rows if c.winfo_rooty() == top_row)
    top.destroy()
    assert len(cells) == 2 and abs(cells[0] - heads[3]) < 3 and abs(cells[1] - heads[4]) < 3, (heads, cells)


def a_finished_scrap_session_forgets_what_it_cut():
    first, second = "18.0 x 4\n25.0 x 2", "18.0 x 5\n30.0 x 1"      # one horn's list, then the next horn's
    folder = pad_job(first)
    app.scrap_mode_var.set(True)
    keep_ask, keep_preview = filedialog.askdirectory, app.preview_var.get()
    filedialog.askdirectory = lambda **k: folder
    placed = []
    keep_record, app._record_job = app._record_job, lambda *a, **k: placed.append(k.get("placed_count"))

    def type_in(text):
        app.pad_entry.delete("1.0", "end")
        app.pad_entry.insert("1.0", text)

    def frame_and_cut():                        # the scrap half of Frame & Cut; no machine, the cut taken as complete
        pads = app.parse_pad_list(app.pad_entry.get("1.0", "end"))
        out = app._scrap_begin_partial(pads, 0, "felt", 304.8, 304.8, None, ask_save_dir=False)
        if out is not None:
            placed.append(len(out[0]))
            app._frame_cut_scrap_advance(len(out[0]), out[1])
    try:
        for how in (app.on_generate_svg, app.on_generate_gcode, frame_and_cut):
            placed.clear()
            type_in(first)
            how()
            assert placed == [6] and boxes() == ["Session Complete!"], (how, placed, guard.shown)
            assert not app.scrap_session["active"] and app.scrap_remaining_window is None, how
            # what is in the window stays: the tick, the list, the material (free to change again)
            assert app.scrap_mode_var.get() and app.pad_entry.get("1.0", "end").strip() == first, how
            assert app.material_vars["felt"].get() and str(app.material_checkboxes["card"].cget("state")) == "normal", how
            type_in(second)
            how()
            assert placed == [6, 6], f"the next horn's 6 pads: {placed[1:]} were cut ({how})"
            guard.shown.clear()
        # a list with nothing left in it, typed before the session was finished, ends it too
        for how in (app.on_generate_svg, app.on_generate_gcode, frame_and_cut):
            app._start_scrap_session(app.parse_pad_list("18.0 x 9"), "felt", folder, 0)
            app.scrap_session.update(done={18.0: 5}, scrap_count=1)
            type_in("18.0 x 3")
            placed.clear()
            how()
            assert placed == [] and boxes() == ["Session Complete"] and not app.scrap_session["active"], (how, guard.shown)
            guard.shown.clear()
            how()
            assert placed == [3], (how, placed)
            guard.shown.clear()
    finally:
        filedialog.askdirectory, app._record_job = keep_ask, keep_record
        app.preview_var.set(keep_preview)
        guard.shown.clear()
        app._clear_scrap_session()
        app.scrap_mode_var.set(False)


def a_damaged_preset_file_is_kept_and_named():
    good = {"My Presets": {"Alto": {"pads": "18.0 x 4", "notes": ""}}}
    text = json.dumps(good).encode()
    damage = {"a bad character": text.replace(b"Alto", b"Al\x81to"), "cut short": text[:30], "blanked": bytes(200), "empty": b"",
              "another kind": b"[1, 2, 3]"}
    path = os.path.join(tempfile.mkdtemp(dir=TMP), "pad_presets.json")
    kept = []
    config.damaged_files.clear()
    for what, raw in damage.items():
        for _again in range(2):                             # the same damage at the next launch makes no second copy
            with open(path, "wb") as f:
                f.write(raw)
            assert config.load_presets(path) == {}, what
        copy = config.damaged_files.pop("pad_presets.json")
        with open(os.path.join(os.path.dirname(path), copy), "rb") as f:
            assert f.read() == raw, f"{what}: the copy is not the damaged file"
        kept.append(copy)
        assert len(set(kept)) == len(kept) == len(os.listdir(os.path.dirname(path))) - 1, (what, kept)
    # one library that is none: the other still loads
    with open(path, "w") as f:
        json.dump({**good, "Old": 5}, f)
    assert config.load_presets(path) == good and config.damaged_files.pop("pad_presets.json")
    with open(path, "w") as f:
        json.dump({"My Presets": 5}, f)                     # no library, and no old flat file either
    assert config.load_presets(path) == {} and config.damaged_files.pop("pad_presets.json") and boxes() == [], guard.shown
    with open(path, "wb") as f:
        f.write(text)
    assert config.load_presets(path) == good and not config.damaged_files      # a good file: nothing to say
    with open(path, "w") as f:
        json.dump({"Alto": "18.0 x 4"}, f)                  # an old flat file still moves into My Presets
    assert config.load_presets(path) == {"My Presets": {"Alto": "18.0 x 4"}} and boxes() == ["Library Updated"], guard.shown
    assert not config.damaged_files
    guard.shown.clear()


def the_user_is_told_which_file_is_damaged():
    config.damaged_files.clear()
    app.report_damaged_files()
    assert guard.shown == [], "a box with nothing damaged"
    config.damaged_files.update({"pad_presets.json": "pad_presets.json.corrupt.bak", "screw_specs.json": "screw_specs.json.corrupt.bak"})
    app.report_damaged_files()
    (_kind, title, text), = guard.shown
    assert title == "Damaged File" and "pad_presets.json" in text and "screw_specs.json" in text and ".corrupt.bak" in text, text
    app.report_damaged_files()
    assert len(guard.shown) == 1, "told twice"
    guard.shown.clear()
    config.damaged_files["pad_presets.json"] = None         # no copy could be made: none is promised
    app.report_damaged_files()
    assert ".corrupt.bak" not in guard.shown[0][2], guard.shown


def the_kerf_steps_give_the_number_the_program_needs():
    import copy
    import re
    from gcode_engine import generate_gcode_from_placed, generate_kerf_test_gcode
    s = copy.deepcopy(config.DEFAULT_SETTINGS)
    path = os.path.join(tempfile.mkdtemp(dir=TMP), "cut.gcode")

    def circles():
        """The diameters of the round cuts in the file, smallest first."""
        found = []
        with open(path) as f:
            for stroke in re.split(r"^G0 .*$", f.read().split("; return to origin")[0], flags=re.M):
                pts = [(float(x), float(y)) for x, y in re.findall(r"^G1 X(-?[\d.]+)Y(-?[\d.]+)", stroke, re.M)]
                wide, tall = (max(v) - min(v) if v else 0 for v in (list(p[0] for p in pts), list(p[1] for p in pts)))
                if len(pts) > 30 and abs(wide - tall) < 0.05:
                    found.append(round(wide, 2))
        return sorted(found)
    beam = 0.4                                              # what this laser burns away
    generate_kerf_test_gcode("Felt", path, s, 600, 65, 2000, 20)
    assert circles() == [10.0, 20.0, 30.0], circles()       # the test is cut on the line itself
    hole, disc = 30 + beam, 30 - beam
    kerf = (hole - disc) / 2                                # as the steps say
    s["gcode_settings"]["felt"]["kerf_width"] = kerf
    generate_gcode_from_placed([(30.0, 40, 40, (30.0 - s["felt_offset"]) / 2)], "felt", 80, 80, path, 3.5, s)
    small, big = circles()
    want = 30.0 - s["felt_offset"]
    assert abs(big - beam - want) < 0.02 and abs(small + beam - 3.5) < 0.02, (big - beam, want, small + beam)

    app.settings["seen_kerf_test_tutorial"] = False
    app._show_kerf_instructions("Felt")
    said = [str(w.cget("text")) for w in walk(window("Kerf Test — Felt")) if w.winfo_class() == "Label"]
    assert any("÷ 2" in t and "hole ID" in t for t in said), said
    assert not any("full kerf" in t for t in said), said


def the_kerf_steps_fit_their_window_in_every_language():
    app.settings["seen_kerf_test_tutorial"] = False
    try:
        for lang in ("en", "de", "fr", "es", "it"):
            init_translation(lang)
            app._show_kerf_instructions(_("Felt"))
            dlg = window(_("Kerf Test — {material_name}").format(material_name=_("Felt")))
            for _i in range(200):                           # the window manager gives the size a moment later
                dlg.update()
                if dlg.winfo_width() >= dlg.winfo_reqwidth() and dlg.winfo_height() >= dlg.winfo_reqheight():
                    break
                time.sleep(0.01)
            has, needs = (dlg.winfo_width(), dlg.winfo_height()), (dlg.winfo_reqwidth(), dlg.winfo_reqheight())
            assert has[0] >= needs[0] and has[1] >= needs[1], f"{lang}: the window is {has}, its text needs {needs}"
            dlg.destroy()
    finally:
        init_translation("en")


def main():
    global root, app
    try:
        root = tk.Tk()
    except tk.TclError as e:
        print(f"Skipping: no display available ({e})")
        return 0
    from main import PadSVGGeneratorApp
    root.geometry("+0+0")
    app = PadSVGGeneratorApp(root)
    for name in ("_toner_start", "_tuner_start"):       # selecting a tab opens no microphone here
        REAL[name] = getattr(app, name, None)
        setattr(app, name, lambda: None)
    app._toner_mic_checked = True                       # nor asks which one this is
    root.update()
    print("The December 2026 audit's fixes")
    print("=" * 60)
    if getattr(app, "_toner_engine", None) is not None:
        check("Analyzer: 'Keep for now', then Done on the summary, keeps the run (it was thrown away)",
              the_summary_keeps_a_run_kept_for_now)
        check('Analyzer: New Preset and Mutate ask where an unsaved run goes first (they dropped it)',
              a_new_preset_asks_about_an_unsaved_run)
        check('Analyzer: Load, Delete and the like wait while a capture runs (the rest of the take was lost)',
              the_library_waits_while_a_capture_runs)
        check('Analyzer: a sound input that does not open is said on the chart (it was drawn on a hidden view only)',
              no_sound_input_is_said_on_the_chart)
        check('Analyzer: a guided note goes on after a look at another tab (it waited as long again as the run had lasted)',
              a_guided_note_goes_on_after_another_tab)
        check('Analyzer: accented names are readable on the exported PNG chart (each letter was a box)',
              accents_reach_the_exported_picture)
        check('Analyzer Settings: the microphone picked stays picked while another field is edited',
              the_analyzer_settings_keep_the_microphone_picked)
        check('Tuner Settings: the Input Device box shows the microphone in use (it was always blank)',
              the_tuner_settings_show_the_microphone_in_use)
        check('Import Settings from Folder: the imported tone library and Tooling settings are kept (the old ones replaced them)',
              an_import_is_what_the_program_goes_on_with)
        check('Analyzer: Import presets refuses a file with no tone preset in it (its contents were added as presets)',
              only_tone_presets_are_imported_as_such)
        check('Analyzer: deleting the loaded preset takes it off the chart and the strip (both went on showing it)',
              deleting_the_loaded_preset_unloads_it)
        check('Analyzer: Mutate copies the fields Settings hides too (serial, reed, room and the rest came out empty)',
              a_mutated_preset_keeps_the_fields_settings_hides)
        check("Analyzer: Capture stays on the page once a preset is loaded (it fell off at the window's own size)",
              capture_stays_on_the_page_with_a_preset_loaded)
        check("Harmonic Analysis: the Group Average table's numbers stand under their own headings",
              the_group_table_stands_under_its_headings)
    else:
        print("  the Analyzer's checks skipped: no audio libraries here")
    check('Tooling: a refused G-code export leaves the file it was to replace alone (it deleted it)',
          a_refused_export_leaves_the_file_there_alone)
    check("Import Matt's Key Heights: a set of the user's own in that library stays (Overwrite removed it)",
          matts_key_heights_leave_the_users_own_alone)
    check('Sizing Rules: a blank or mistyped range field is said in words (it was an Unexpected Error)',
          a_blank_range_field_is_said_in_words)
    check('Sizing Rules: a range changed without pressing Update is asked about (Apply dropped the change)',
          a_range_changed_without_update_is_asked_about)
    check('G-code Settings: a speed of 0 or less and a power outside 0-100 are refused (they went into the file)',
          numbers_no_laser_can_run_are_refused)
    check('G-code: a job whose saved speed is 0 or less writes no file (it wrote F0, which stops the laser)',
          a_job_with_such_numbers_writes_no_file)
    check('Pad Maker and Tooling: a file name with a colon or a slash still gives the file (it gave an empty one, or an error)',
          a_file_name_with_a_colon_or_slash_still_gives_the_file)
    check('Scrap Mode: Generate SVG in a session Frame & Cut began asks for a folder (Something went wrong, or a stray file)',
          an_svg_scrap_after_frame_and_cut_asks_for_its_folder)
    check('Pad Maker: a center hole bigger than the pad is refused (it was cut, with no pad left)',
          a_center_hole_bigger_than_the_pad_is_refused)
    check('Die Inserts: a size that cannot be read or made is said (18mm was left out silently, 75 cut a hole larger than its ring)',
          die_sizes_that_cannot_be_read_or_made_are_said)
    check('Key Heights: Save as Set works on a new install (there was no library to pick, so it never saved)',
          a_key_height_set_can_be_saved_on_a_new_install)
    check('Key Heights: a height typed 3,5 is converted between mm and inches (it stayed 3,5 and became inches)',
          a_height_with_a_comma_is_converted_too)
    check('Import presets: a whole-library file gives its presets and a file with none is refused (a blank preset was added)',
          a_whole_library_file_imports_its_presets)
    check('Edge Bias: the center button reads ctr after a restart when center is what is set (it read off)',
          the_center_button_says_ctr_at_start_when_it_is)
    check('Pad presets: one whose name starts with Load can be deleted (it only said to load a set)',
          a_pad_preset_named_load_can_be_deleted)
    check('G-code Settings and the lid question: the main window stays out of reach after Save, Rename or No (it came back to life)',
          the_main_window_stays_out_of_reach)
    check("Import Settings from Folder: a damaged file does not replace the user's good one (the library was lost)",
          a_damaged_file_does_not_replace_the_users_library)
    check('Import presets: only real conflicts are counted as renamed (every preset of an export was)',
          an_import_counts_only_real_conflicts)
    check('G-code Settings: the fill density slider comes back where it was put (it slipped a step each time)',
          the_fill_density_stays_where_it_was_put)
    check("Analyzer Settings: every preset field's tick is remembered (Mic Position was forgotten on closing)",
          every_preset_field_tick_is_remembered)
    check("Scrap Mode: a finished session forgets what it cut, so the next horn's list is cut whole (SVG, G-code, Frame & Cut)",
          a_finished_scrap_session_forgets_what_it_cut)
    check('Damaged preset files: the program opens, a copy of each kind of damage is kept, the good libraries load',
          a_damaged_preset_file_is_kept_and_named)
    check('Damaged preset files: one message at launch names them (none without damage)',
          the_user_is_told_which_file_is_damaged)
    check('Kerf Test: the steps give the kerf the program needs, (hole - disc) / 2, so a disc comes out at size',
          the_kerf_steps_give_the_number_the_program_needs)
    check('Kerf Test: the steps are not cut off in any language',
          the_kerf_steps_fit_their_window_in_every_language)
    print("=" * 60)
    print(f"{sum(results)}/{len(results)} passed")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
