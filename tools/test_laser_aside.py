"""Options > Machine > Move Laser Aside for Camera (Matt, 2026-12-27).

Before the shape dialog uses the camera the laser is homed and parked at the
back left of the bed, so the head is not in the picture and throws no shadow on
the material. What is pinned here:

  - falcon_sender.jog_and_wait on a simulated Grbl: there, refused, in alarm,
    never idle, no port
  - off by default; off, or with no laser, nothing is opened and nothing moves
  - it homes first every time, then moves along Y only, and lets the port go
  - a laser that fails in any way is said once and never stops the capture
  - the shape dialog asks before "Get from camera" and before the live overlay,
    once it worked not again, and has its grab back
  - parked there, Start Frame is off until the head is moved (a lap from the back leaves the bed)
  - the menu tick is saved, and greyed without a calibration

No real port or camera is touched. Run:
    python tools/test_laser_aside.py
"""
import json
import os
import sys
import tempfile
import threading
import time
import traceback
import types

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, REPO)
sys.path.insert(0, os.path.join(REPO, "tools"))

# Never the user's real settings folder (tools/test_config_isolation.py checks this).
PROFILE = os.environ["SAXSHOP_CONFIG_DIR"] = tempfile.mkdtemp(prefix="ssc-laser-aside-")

from i18n import init_translation  # noqa: E402
init_translation("en")

import box_guard  # noqa: E402
box_guard.install()

import tkinter as tk  # noqa: E402
from tkinter import messagebox  # noqa: E402

import config  # noqa: E402
import falcon_sender as fs  # noqa: E402
import machine_control as mc  # noqa: E402
import main as main_mod  # noqa: E402
import ui_dialogs  # noqa: E402

if not fs.HAS_PYSERIAL:
    # The Intel Mac build has no pyserial (and hides the machine). Nothing here opens a
    # port, so a stand-in for the module's exception is all the sender needs.
    fs.serial = types.SimpleNamespace(SerialException=OSError)
    fs.HAS_PYSERIAL = True

results = []


def check(name, fn):
    try:
        assert fn() is not False, "returned False"
        box_guard.settle()
        print(f"  PASS  {name}")
        results.append(True)
    except Exception as e:                      # noqa: BLE001 - the suite's reporter
        print(f"  FAIL  {name}: {e}{box_guard.reset()}")
        traceback.print_exc()
        results.append(False)


# ---- a Grbl that knows where it is -----------------------------------------------------------
class Grbl:
    """Answers `?`, `$X`, `$H` and `$J=G90G53...` like the Falcon does."""
    is_open = True

    def __init__(self, moves_for=0.3, y_max=415.0, alarm_on_jog=False, never_idle=False, home=b"ok\r\n"):
        self.pos, self.target, self.until = [120.0, 80.0], None, 0.0
        self.moves_for, self.y_max, self.alarm_on_jog, self.never_idle = moves_for, y_max, alarm_on_jog, never_idle
        self.home_answer, self.state, self.out, self.lines = home, "Idle", b"", []

    def reset_input_buffer(self):
        self.out = b""

    def write(self, data):
        if data == b"?":
            if self.target and time.monotonic() >= self.until:
                self.pos, self.target = self.target, None
            state = "Jog" if self.target or self.never_idle else self.state
            self.out += f"<{state}|MPos:{self.pos[0]:.3f},{self.pos[1]:.3f},0.000|FS:0,0>\r\n".encode()
            return len(data)
        line = data.decode("latin-1").strip()
        self.lines.append(line)
        if line == "$H":
            self.out += self.home_answer
            if self.home_answer.startswith(b"ok"):
                self.pos = [0.0, 0.0]
        elif line.startswith("$J="):
            y = float(line.split("Y")[1].split("F")[0])
            if self.alarm_on_jog:
                self.state = "Alarm:1"
            elif y > self.y_max:
                self.out += b"error:15\r\n"
            else:
                self.target, self.until = [self.pos[0], y], time.monotonic() + self.moves_for
        return len(data)

    def read(self, n=1):
        out, self.out = self.out[:n], self.out[n:]
        return out

    @property
    def in_waiting(self):
        return len(self.out)

    def close(self):
        self.is_open = False


def sender_on(grbl):
    s = fs.FalconSender(port="SIM")
    s._serial = grbl
    return s


def jog_and_wait_tells_there_from_not_there():
    g = Grbl(moves_for=0.5)
    t0 = time.monotonic()
    assert sender_on(g).jog_and_wait(y=410.0, feed=4000) == (True, "ok")
    assert time.monotonic() - t0 >= 0.5, "it did not wait for the head"
    assert g.lines == ["$J=G90G53Y410.0F4000"], g.lines
    assert sender_on(Grbl(y_max=300.0)).jog_and_wait(y=410.0) == (False, "the head did not move")
    assert sender_on(Grbl(alarm_on_jog=True)).jog_and_wait(y=410.0) == (False, "Alarm:1")
    assert sender_on(Grbl(never_idle=True)).jog_and_wait(y=410.0, timeout_s=0.6) == (False, "timeout")
    assert fs.FalconSender(port="SIM").jog_and_wait(y=410.0) == (False, "not connected")


print("\n=== falcon_sender.jog_and_wait ===")
check("jog_and_wait: waits for the head; a refused jog, an alarm, a head that never stops and no port are failures",
      jog_and_wait_tells_there_from_not_there)

# ---- the app ---------------------------------------------------------------------------------
with open(os.path.join(PROFILE, "app_settings.json"), "w", encoding="utf-8") as f:
    json.dump({"experimental_machine_menu": True, "seen_polygon_tutorial": True}, f)
main_mod.machine_supported = lambda: True
root = tk.Tk()
app = main_mod.PadSVGGeneratorApp(root)
root.update()

said = []
messagebox.showwarning = lambda title, msg, **k: said.append((title, msg, k.get("parent")))


class Sender(fs.FalconSender):
    """The real sender on a simulated Grbl instead of a serial port."""
    grbl, opened, closed = None, 0, 0

    def connect(self):
        assert threading.current_thread() is not threading.main_thread(), "the port was opened on the Tk thread"
        if Sender.grbl is None:
            raise OSError("port busy")
        Sender.opened += 1
        self._serial = Sender.grbl

    def disconnect(self):
        Sender.closed += 1
        self._serial = None


def in_loop(fn, limit_ms=8000):
    """fn() inside mainloop: the wait's after() needs it. Back as soon as fn returns."""
    out = {}

    def go():
        try:
            out["r"] = fn()
        except Exception as e:                  # noqa: BLE001 - raised again below
            out["e"] = e
        root.quit()
    root.after(0, go)
    late = root.after(limit_ms, root.quit)
    root.mainloop()
    root.after_cancel(late)
    if "e" in out:
        raise out["e"]
    assert "r" in out, "still waiting after the limit"
    return out["r"]


def move(grbl, on=True, port="SIM"):
    real, fs.FalconSender = fs.FalconSender, Sender
    Sender.grbl, Sender.opened, Sender.closed = grbl, 0, 0
    del said[:]
    app.settings["camera_move_laser_aside"], app.falcon_port = on, port
    app._falcon_homed_this_session = False
    try:
        return in_loop(lambda: app._move_laser_aside(root))
    finally:
        fs.FalconSender, app.falcon_port = real, None
        app.settings["camera_move_laser_aside"] = False


def off_or_no_laser_nothing_moves():
    assert config.DEFAULT_SETTINGS["camera_move_laser_aside"] is False, "a machine must not start moving after an update"
    for kw in ({"on": False}, {"port": None}):
        g = Grbl()
        assert move(g, **kw) is False
        assert Sender.opened == 0 and not g.lines and not said, (kw, g.lines, said)


def homes_then_goes_to_the_back_left():
    g = Grbl()
    assert move(g) is True
    assert g.lines == ["$X", "$H", "$J=G90G53Y410.0F4000"], g.lines
    assert g.pos == [0.0, 410.0] and app._falcon_homed_this_session is True and not said
    assert app._laser_parked_aside is True
    assert (Sender.opened, Sender.closed) == (1, 1) and getattr(app, "_homing_status_win", None) is None
    # Again, with the program sure of the position: the gantry may have been pushed by hand since.
    app._falcon_homed_this_session = True
    g = Grbl()
    assert move(g) is True and g.lines[1] == "$H", g.lines


def the_bed_size_is_the_settings():
    keep = app.settings["laser_bed_y_max"]
    app.settings["laser_bed_y_max"] = 300.0
    try:
        g = Grbl()
        assert move(g) is True and g.pos == [0.0, 300.0 - mc.LASER_ASIDE_MARGIN_MM], g.pos
    finally:
        app.settings["laser_bed_y_max"] = keep


def a_laser_that_fails_is_said_once():
    for grbl, homed, words in ((None, False, "port busy"), (Grbl(home=b"ALARM:9\r\n"), False, "ALARM:9"),
                               (Grbl(y_max=300.0), True, "the head did not move")):
        assert move(grbl) is False
        assert app._falcon_homed_this_session is homed, words
        assert len(said) == 1 and said[0][0] == "Laser Not Moved" and words in said[0][1], said
        assert Sender.closed == 1, "the port was left open"
        if words == "ALARM:9":
            assert not any(x.startswith("$J") for x in grbl.lines), "it moved without a home position"


print("\n=== main: _move_laser_aside ===")
check("off (the default) or no laser: no port opened, nothing moves, nothing said", off_or_no_laser_nothing_moves)
check("on: unlock, home, then along Y to 5 mm from the back; homed is remembered; it homes again every time",
      homes_then_goes_to_the_back_left)
check("the back is the settings' bed length", the_bed_size_is_the_settings)
check("no connection, a failed home, a refused move: said once, False, port closed, no move without a home",
      a_laser_that_fails_is_said_once)


# ---- the shape dialog ------------------------------------------------------------------------
class Shape(ui_dialogs.PolygonDrawWindow):
    drive = None

    def _camera_capture_available(self):
        return True

    def _resolve_camera_index(self):
        return 1

    def wait_window(self, *_a):                  # drive it, then close it, without a nested loop
        try:
            Shape.drive(self)
        finally:
            self.on_cancel()


def the_dialog_asks_before_the_camera():
    order = []
    answers = [False, True]

    def before(window):
        order.append("aside")
        taker = tk.Toplevel(window)              # the "moving" window takes the grab and goes
        taker.grab_set()
        taker.destroy()
        return answers.pop(0)

    class Capture:
        def __init__(self, parent, **_k):
            order.append("capture")
            assert parent.grab_current() is parent, "the shape window lost its grab"
            self.result_polygon_mm = None

    def drive(d):
        d.on_get_from_camera()                   # the laser failed: the capture goes on ...
        d.on_get_from_camera()                   # ... and the next one tries again
        d.on_get_from_camera()                   # out of the way now: not a third time
    real, ui_dialogs.CameraCaptureDialog = ui_dialogs.CameraCaptureDialog, Capture
    Shape.drive = drive
    try:
        Shape(root, settings=dict(app.settings), before_camera=before)
        assert order == ["aside", "capture", "aside", "capture", "capture"], order
        del order[:]
        Shape(root, settings=dict(app.settings))         # nobody to ask: as before
        assert order == ["capture"] * 3, order
    finally:
        ui_dialogs.CameraCaptureDialog = real


def the_overlay_asks_too():
    import camera_capture as cam
    order = []
    keep = cam.HAS_OPENCV, cam.load_calibration, cam.open_camera_or_fallback
    opened = threading.Event()

    def open_it(*_a, **_k):
        order.append("open")
        opened.set()
        raise RuntimeError("no camera in this test")
    cam.HAS_OPENCV, cam.load_calibration, cam.open_camera_or_fallback = True, lambda *_a: {"x": 1}, open_it

    def drive(d):
        d._show_camera_var.set(True)
        d._on_camera_overlay_toggle()
        assert opened.wait(5), "the overlay never opened the camera"
        until = time.monotonic() + 5
        while d._show_camera_var.get() and time.monotonic() < until:
            d.after(20, root.quit)
            root.mainloop()
    Shape.drive = drive
    try:
        Shape(root, settings=dict(app.settings), before_camera=lambda _w: order.append("aside") or True)
    finally:
        cam.HAS_OPENCV, cam.load_calibration, cam.open_camera_or_fallback = keep
    assert order == ["aside", "open"], order


def start_frame_waits_for_a_move():
    sent = []

    class Still:                                 # a connected laser that stands still
        def jog(self, **k):
            sent.append(k)

        def start_stream(self, _lines):          # nothing to stream: done at once, as the real one says
            root.after(20, lambda: self.on_done("complete"))

        def __getattr__(self, _name):
            return lambda *a, **k: None

    class Position(ui_dialogs.FalconRunDialog):
        def wait_window(self, *_a):
            try:
                root.after(300, root.quit)
                root.mainloop()
                seen.append(str(self._stop_btn.cget("state")))
                self._on_auto_locate_clicked() if self._auto_locate_target else self._on_jog_clicked(1, 0)
                seen.append(str(self._stop_btn.cget("state")))
            finally:
                self.destroy()
    for parked, target in ((True, None), (True, (75.0, 18.0)), (False, None)):
        seen = []
        del sent[:]
        Position(root, Still(), [], show_pause_resume=False, show_cut_button=False, stop_needs_confirm=False,
                 done_button_label="Start Frame", require_jog_first=parked, auto_locate_target=target, is_homed=True)
        assert seen == ["disabled" if parked else "normal", "normal"] and len(sent) == 1, (parked, target, seen, sent)


def main_hands_the_move_to_the_dialog():
    seen = {}

    class Fake:
        def __init__(self, _parent, **kw):
            seen.update(kw)

        def get_machine_polygon_mm(self):
            return None

        get_polygon = get_machine_polygon_mm
    real, main_mod.PolygonDrawWindow = main_mod.PolygonDrawWindow, Fake
    try:
        app.on_draw_custom_shape()
    finally:
        main_mod.PolygonDrawWindow = real
    assert seen["before_camera"] == app._move_laser_aside


def the_menu_tick():
    menu, i = app._machine_menu, app._machine_menu_indices["laser_aside"]
    assert menu.type(i) == "checkbutton" and menu.entrycget(i, "label") == "Move Laser Aside for Camera"
    has = app._camera_calibration_present
    try:
        for present, state in ((False, "disabled"), (True, "normal")):
            app._camera_calibration_present = lambda p=present: p
            app._refresh_machine_ui_state()
            assert menu.entrycget(i, "state") == state, (present, menu.entrycget(i, "state"))
        menu.invoke(i)
        assert config.load_settings()["camera_move_laser_aside"] is True, "the tick was not saved"
        menu.invoke(i)
        assert config.load_settings()["camera_move_laser_aside"] is False
    finally:
        app._camera_calibration_present = has


print("\n=== the shape dialog and the menu ===")
check("Get from camera: the laser first, again after a failure, never twice once it worked; the window keeps its grab",
      the_dialog_asks_before_the_camera)
check("the live overlay asks before it opens the camera", the_overlay_asks_too)
check("parked: Start Frame is off until an arrow or Auto Locate moved the head; otherwise lit at once",
      start_frame_waits_for_a_move)
check("Draw / Capture Shape hands the dialog the app's move", main_hands_the_move_to_the_dialog)
check("Options > Machine: a tick, greyed without a calibration, saved at once", the_menu_tick)

root.destroy()
print(f"\n{sum(results)} of {len(results)} checks passed")
sys.exit(0 if all(results) else 1)
