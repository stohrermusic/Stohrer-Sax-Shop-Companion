"""Grbl/Falcon G-code streamer over USB serial.

Built for the Creality Falcon2 Pro 40W (Grbl v1.1f firmware, USB-C @
115200 baud) and any other stock Grbl v1.1+ controller. Implements the
character-counting streaming protocol from the official Grbl docs so the
controller's 128-byte serial buffer stays full and the lookahead planner
doesn't stutter mid-raster.

pyserial is an optional dependency. The rest of the app degrades
gracefully when it's not installed.

Public API:
    auto_detect_falcon()       -> port str or None
    list_serial_ports()        -> list of port info dicts
    FalconSender(port, baud)
        connect() / disconnect()
        start_stream(lines)    -> begins streaming on a worker thread
        pause() / resume() / stop()
        jog(x, y, feed)
        send_realtime(byte)
        status                 -> dict, updated by status polls
        latest_error           -> last "error:N" line, if any
        latest_alarm           -> last "ALARM:N" line, if any

Callbacks (provided via constructor, invoked from the worker thread):
    on_status(status_dict)
    on_progress(line_index, total_lines)
    on_error(err_str)
    on_done(reason)            reason: "complete" | "stopped" | "error"

Threading model:
    All serial I/O is on a single worker thread. UI callers must marshal
    callback values back to the Tk main thread via root.after_idle() or
    similar — this module never touches Tk.
"""

from __future__ import annotations

import logging
import re
import threading

from threads import GcHeldRLock, gc_held, start_worker
import time
from collections import deque

log = logging.getLogger(__name__)

# Some callers poll: the calibration dialog's MPos readout connects, reads
# status and disconnects every ~300 ms. A message that can fire on every
# poll (port won't open, Grbl silent) goes through _log_throttled so a
# stuck port writes one line per LOG_REPEAT_S, not twelve thousand an hour.
LOG_REPEAT_S = 30.0
_log_last = {}  # key -> [monotonic time of last write, repeats suppressed]


def _log_throttled(level, key, msg, *args):
    now = time.monotonic()
    entry = _log_last.get(key)
    if entry is not None and now - entry[0] < LOG_REPEAT_S:
        entry[1] += 1
        return
    suppressed = entry[1] if entry is not None else 0
    _log_last[key] = [now, 0]
    if suppressed:
        msg += " (%d repeats in the last %.0fs not logged)"
        args = args + (suppressed, LOG_REPEAT_S)
    log.log(level, msg, *args)

try:
    import serial
    import serial.tools.list_ports
    HAS_PYSERIAL = True
except ImportError:  # pragma: no cover
    serial = None
    HAS_PYSERIAL = False


# =============================================================================
# Constants
# =============================================================================

DEFAULT_BAUD = 115200
GRBL_RX_BUFFER = 128          # bytes, fixed in Grbl firmware
STATUS_POLL_HZ = 4            # `?` polls per second during streaming
CONNECT_WAKEUP_DELAY_S = 1.5  # time to wait for Grbl banner after open
# Stall watchdog: when Grbl reports Idle continuously for this many
# seconds while we still have lines waiting on acks, the
# character-counting state has desynced — an `ok` was lost over USB.
# Grbl being Idle means its planner is empty AND its serial RX has
# been processed, so every line we sent has definitely executed. We
# can safely clear the in-flight queue and keep streaming.
STALL_TIMEOUT_S = 15.0
# After this many recoveries on a single stream, give up — the USB
# link is too unreliable to trust (probably a bad cable or hub).
MAX_STALL_RECOVERIES = 5

# Grbl real-time command bytes (single-byte, immediate, don't queue)
RT_STATUS = b'?'              # request status report
RT_FEED_HOLD = b'!'           # pause feed (laser keeps power; M9 to also kill it)
RT_CYCLE_START = b'~'         # resume from feed hold
RT_SOFT_RESET = b'\x18'       # Ctrl-X, clears planner + serial buffer
RT_SAFETY_DOOR = b'\x84'
RT_JOG_CANCEL = b'\x85'

# Falcon2 Pro 40W identifies as Espressif (ESP32-S3 onboard); older
# Falcons use CH340. Match by VID when possible to skip non-laser
# devices first; fall back to handshake on every port either way.
FALCON_VID_PID_HINTS = [
    (0x303A, 0x4001),  # Espressif ESP32-S3 (Falcon2 Pro 40W)
    (0x1A86, 0x7523),  # CH340
    (0x1A86, 0x55D4),  # CH9102
    (0x1A86, 0x7522),  # CH340N
]


# =============================================================================
# Helpers — port enumeration & auto-detect
# =============================================================================

def list_serial_ports():
    """Return a list of {device, description, hwid, vid, pid} dicts."""
    if not HAS_PYSERIAL:
        return []
    out = []
    for p in serial.tools.list_ports.comports():
        out.append({
            'device': p.device,
            'description': p.description or '',
            'hwid': p.hwid or '',
            'vid': p.vid,
            'pid': p.pid,
            'manufacturer': p.manufacturer or '',
        })
    return out


PROBE_ASK_TIMEOUT_S = 0.5     # how long "?" is given to answer before the reset is tried


def probe_grbl_port(port, baud=DEFAULT_BAUD, timeout_s=CONNECT_WAKEUP_DELAY_S,
                    ask_timeout_s=PROBE_ASK_TIMEOUT_S, settle_s=0.2, serial_factory=None):
    """Is there a Grbl controller on this port? Returns how it answered,
    'status' or 'banner', or None.

    Ask before resetting (2026-11-09, Matt: the laser may be plugged in
    while the app runs). After the port settles, the real-time status
    query ``?`` goes out, the same non-destructive first step connect()
    takes, and a Grbl status report (``<Idle|...>``, any state) is
    accepted as the answer: a laser that is alive, even one in the middle
    of an SD-card job, is recognised without being touched. Only when no
    status report comes back does the old path run, unchanged: the
    soft-reset ``\\x18`` (Ctrl-X) and the wait for the boot banner, which
    is what the Falcon2 Pro 40W's ESP32-S3 controller needs when it has
    booted silently. The reset is harmless to a non-Grbl device; pyserial
    just closes the port and we move on.

    `serial_factory` stands in for serial.Serial in tests; no real port is
    ever opened there.
    """
    if not HAS_PYSERIAL and serial_factory is None:
        return None
    opener = serial_factory or serial.Serial
    errors = (serial.SerialException, OSError) if HAS_PYSERIAL else (OSError,)
    try:
        s = opener(port, baud, timeout=0.2)
    except errors:
        return None
    try:
        # Give the port a moment to settle after enumeration and drain
        # whatever the OS buffered.
        time.sleep(settle_s)
        try:
            s.reset_input_buffer()
            s.write(RT_STATUS)
        except errors:
            return None
        deadline = time.monotonic() + ask_timeout_s
        buf = b''
        while time.monotonic() < deadline:
            chunk = s.read(256)
            if chunk:
                buf += chunk
                for line in buf.decode('ascii', 'replace').splitlines():
                    status = parse_status(line)
                    if status and status.get('state'):
                        return 'status'
        # Silent: kick the controller and listen for its boot banner.
        try:
            s.write(RT_SOFT_RESET)
        except errors:
            return None
        deadline = time.monotonic() + timeout_s
        buf = b''
        while time.monotonic() < deadline:
            chunk = s.read(256)
            if chunk:
                buf += chunk
                if b'Grbl' in buf:
                    return 'banner'
        return 'banner' if b'Grbl' in buf else None
    finally:
        try:
            s.close()
        except Exception:
            pass


def _probe_for_grbl(port, baud=DEFAULT_BAUD, timeout_s=CONNECT_WAKEUP_DELAY_S):
    """True when probe_grbl_port finds a Grbl controller on the port."""
    return probe_grbl_port(port, baud, timeout_s) is not None


# =============================================================================
# The laser watch: which ports to probe, and when. No Tk, no threads.
# =============================================================================

LIKELY_RETRY_S = 10.0         # a laser-looking port that has not answered is asked again this often
BLUETOOTH_MARKERS = ('bthenum', 'bluetooth')


def port_priority(p):
    """0 for a known Falcon VID:PID, 1 for a laser-looking description,
    2 for any other port (the order auto_detect_falcon has always used)."""
    if p.get('vid') and p.get('pid') and (p['vid'], p['pid']) in FALCON_VID_PID_HINTS:
        return 0
    desc = (p.get('description', '') + ' ' + p.get('hwid', '')).lower()
    if 'falcon' in desc or 'ch340' in desc or 'creality' in desc:
        return 1
    return 2


def port_looks_like_a_laser(p):
    return port_priority(p) < 2


def port_is_bluetooth(p):
    """Windows lists one as 'Standard Serial over Bluetooth link' with a
    BTHENUM hwid; macOS as /dev/cu.Bluetooth-Incoming-Port with 'n/a' for
    description and hwid, so the device path counts too."""
    desc = (p.get('device', '') + ' ' + p.get('description', '') + ' ' + p.get('hwid', '')).lower()
    return any(m in desc for m in BLUETOOTH_MARKERS)


class LaserWatch:
    """Decides which serial ports to probe for the laser, and when, from a
    list of the ports present and the time. Pure bookkeeping: whoever runs
    it lists the ports, probes what look() returns, reports each result
    with probed(), calls finish(), and acts on pop_events(). In the app
    that is a worker thread every couple of seconds (main.py); in the
    tests it is a loop with a fake clock.

    Rules (Matt, 2026-11-09: "is there a way for the ssc to be ok with a
    user plugging in the laser when the ssc is already running?"):
      - a port that has just appeared is probed at once;
      - a port that looks like a laser (known VID:PID, or falcon / ch340 /
        creality in its description) and has not answered is asked again
        every LIKELY_RETRY_S: the cable is in, the laser is switched off;
      - any other port is probed once per appearance and then left alone
        until it goes away and comes back, or the user asks;
      - a Bluetooth serial port is never probed on the watch's own account;
      - while a laser is known nothing is probed, so nothing can disturb a
        running cut;
      - when the known port is no longer listed the laser is 'lost', and
        the watch looks for it again;
      - a rescan (the user asked, or a connect failed) probes every port
        present, Bluetooth last, in priority order.
    Events: ('found', device, how, info), ('lost', device),
    ('silent', device, info) once per appearance, ('rescan', probed, found).
    """

    def __init__(self):
        self.known_port = None
        self.ports = {}             # device -> {'info', 'last_probe', 'probes'}
        self.rescan_wanted = False
        self._rescan = None         # {'previous': port, 'found': device or None, 'probed': n} while one runs
        self.events = []

    # ---- what to probe -----------------------------------------------------
    def look(self, ports, now):
        """Record which ports are present and return those to probe now,
        in priority order."""
        present = {p['device']: p for p in ports}
        for device in list(self.ports):
            if device not in present:
                del self.ports[device]
                if device == self.known_port:
                    self.known_port = None
                    self.events.append(('lost', device))
        for device, p in present.items():
            entry = self.ports.setdefault(device, {'info': p, 'last_probe': None, 'probes': 0})
            entry['info'] = p
        if self.rescan_wanted:
            self.rescan_wanted = False
            self._rescan = {'previous': self.known_port, 'found': None, 'probed': 0}
            self.known_port = None
            return self._ordered(present.values(), bluetooth_too=True)
        if self.known_port:
            return []
        due = []
        for device, entry in self.ports.items():
            p = entry['info']
            if port_is_bluetooth(p):
                continue
            if entry['last_probe'] is None:
                due.append(p)
            elif port_looks_like_a_laser(p) and now - entry['last_probe'] >= LIKELY_RETRY_S:
                due.append(p)
        return self._ordered(due, bluetooth_too=False)

    @staticmethod
    def _ordered(ports, bluetooth_too):
        ports = [p for p in ports if bluetooth_too or not port_is_bluetooth(p)]
        return sorted(ports, key=lambda p: (port_is_bluetooth(p), port_priority(p), p['device']))

    # ---- what the probes said ------------------------------------------------
    def probed(self, device, how, now):
        """`how` is probe_grbl_port's answer: 'status', 'banner' or None."""
        entry = self.ports.setdefault(device, {'info': {'device': device}, 'last_probe': None, 'probes': 0})
        entry['last_probe'] = now
        entry['probes'] += 1
        if self._rescan is not None:
            self._rescan['probed'] += 1
        if how:
            if self.known_port is None:
                self.known_port = device
                if self._rescan is not None:
                    self._rescan['found'] = device
                self.events.append(('found', device, how, dict(entry['info'])))
        elif entry['probes'] == 1:
            self.events.append(('silent', device, dict(entry['info'])))

    def finish(self):
        """End of one pass (and of a rescan, if one was running)."""
        if self._rescan is not None:
            r, self._rescan = self._rescan, None
            if r['found'] is None and r['previous'] and r['previous'] not in (e[1] for e in self.events if e[0] == 'lost'):
                self.events.append(('lost', r['previous']))
            self.events.append(('rescan', r['probed'], r['found']))

    def request_rescan(self):
        """The user asked, or a connect failed: the next look probes every port."""
        self.rescan_wanted = True

    def pop_events(self):
        events, self.events = self.events, []
        return events


def auto_detect_falcon():
    """Try to find a Grbl-speaking serial port. Returns the port device or None.

    Order:
      1. Any port matching a known Falcon VID:PID — probe that first.
      2. Any port whose description mentions Falcon / CH340 — probe next.
      3. Any remaining serial port — handshake-probe in order.
    """
    if not HAS_PYSERIAL:
        return None
    ports = list_serial_ports()
    if not ports:
        return None

    # Build a priority-ordered list of candidates without duplicates
    priority = []
    seen = set()

    def _add(p):
        if p['device'] not in seen:
            priority.append(p)
            seen.add(p['device'])

    for p in ports:
        if p['vid'] and p['pid'] and (p['vid'], p['pid']) in FALCON_VID_PID_HINTS:
            _add(p)
    for p in ports:
        desc = (p['description'] + ' ' + p['hwid']).lower()
        if 'falcon' in desc or 'ch340' in desc or 'creality' in desc:
            _add(p)
    for p in ports:
        _add(p)

    for p in priority:
        if _probe_for_grbl(p['device']):
            return p['device']
    return None


# =============================================================================
# Status report parsing
# =============================================================================

# Grbl 1.1 status reports look like:
#   <Idle|MPos:0.000,0.000,0.000|FS:0,0>
#   <Run|MPos:5.529,0.560,0.000|FS:200,0|Pn:S|Ov:100,100,100>
#   <Alarm|MPos:0.000,0.000,0.000|WCO:0.000,0.000,0.000>
_STATUS_RE = re.compile(r'<([^>]+)>')


def parse_status(line):
    """Parse a Grbl 1.1 status report string into a dict.

    Returns None if `line` is not a status report.
    """
    m = _STATUS_RE.search(line)
    if not m:
        return None
    fields = m.group(1).split('|')
    state = fields[0]
    out = {'state': state, 'raw': line.strip()}
    for f in fields[1:]:
        if ':' not in f:
            continue
        key, val = f.split(':', 1)
        if key in ('MPos', 'WPos'):
            try:
                xyz = [float(v) for v in val.split(',')]
                out[key.lower()] = xyz
            except ValueError:
                pass
        elif key == 'FS':
            try:
                fs = [float(v) for v in val.split(',')]
                out['feed'] = fs[0] if len(fs) > 0 else 0.0
                out['spindle'] = fs[1] if len(fs) > 1 else 0.0
            except ValueError:
                pass
        elif key == 'WCO':
            try:
                out['wco'] = [float(v) for v in val.split(',')]
            except ValueError:
                pass
        elif key == 'Pn':
            out['pins'] = val
        elif key == 'Ov':
            try:
                out['overrides'] = [int(v) for v in val.split(',')]
            except ValueError:
                pass
        else:
            out[key.lower()] = val
    return out


def _classify_stream(gcode_lines):
    """Tag a stream as framing / cut / jog-only / wake / other for logs.

    Strictly heuristic — looks for distinguishing comments and M-codes
    in the first ~30 lines. Wrong answer just produces a confusing tag
    in the log; never affects behavior.
    """
    if not gcode_lines:
        return "jog-only"
    head = [ln.strip() for ln in gcode_lines[:30]]
    blob = "\n".join(head).lower()
    if "framing pass" in blob or "framing rectangle" in blob:
        return "framing"
    if "m8" in blob or "engraving" in blob or "outer cut" in blob or "center hole" in blob:
        return "cut"
    if any(ln.startswith("g4 ") or ln == "g4" for ln in head):
        return "wake"
    return "other"


# =============================================================================
# Sender
# =============================================================================

class FalconSender:
    """Stream G-code to a Grbl controller over USB serial.

    Construct, connect, start_stream() with a list of G-code lines (each
    line without trailing newline). Callbacks are invoked from the worker
    thread — UI consumers should marshal to the Tk main thread.
    """

    def __init__(self, port=None, baud=DEFAULT_BAUD,
                  on_status=None, on_progress=None,
                  on_error=None, on_done=None,
                  on_alarm=None):
        if not HAS_PYSERIAL:
            raise RuntimeError("pyserial is not installed")
        self.port = port
        self.baud = baud
        self.on_status = on_status
        self.on_progress = on_progress
        self.on_error = on_error
        self.on_done = on_done
        self.on_alarm = on_alarm

        self._serial = None
        self._worker = None
        self._stop_flag = threading.Event()
        self._pause_flag = threading.Event()
        self._lock = GcHeldRLock()   # a holder has the collector off: see threads.py
        # Outstanding jogs whose ``ok`` Grbl hasn't yet returned. Each
        # ``$J=`` ack must be consumed BEFORE we treat any ``ok`` as a
        # stream-line ack — otherwise the character-counting protocol
        # over-counts and either terminates the stream early or leaves
        # the planner over-loaded. Read/written under self._lock.
        self._jogs_in_flight = 0

        self.status = {'state': 'Disconnected'}
        self.latest_error = None
        self.latest_alarm = None
        self._total_lines = 0
        self._sent_lines = 0

        # Diagnostics. Bug under investigation: after Frame & Cut framing,
        # the cut sometimes alarms before any material is touched. To
        # capture the timing and physical state at each stream boundary
        # we tag every stream with a session id, classify it (framing /
        # cut / jog-only / other), and log MPos + state at start, every
        # M-code, and the end. See app.log when reproducing.
        self._stream_session = 0
        self._stream_start_time = 0.0
        self._last_stream_end_time = 0.0
        self._last_stream_type = None

    # ------------------------------------------------------------------
    # Connection
    # ------------------------------------------------------------------

    def connect(self):
        """Open the serial port and confirm Grbl is responsive.

        Strategy: send ``?`` (real-time status query) and check for a
        ``<...>`` reply. Grbl responds to ``?`` in every state
        including Alarm, so this is a non-destructive liveness probe.
        Only if the probe gets nothing do we fall back to the heavier
        soft-reset (which DOES elicit the boot banner — but also
        puts the controller into Alarm state if homing is required,
        causing a continuous beep).
        """
        with self._lock:
            if self._serial is not None and self._serial.is_open:
                return
            try:
                self._serial = serial.Serial(self.port, self.baud,
                                             timeout=0.05)
            except Exception as e:
                _log_throttled(logging.WARNING, ('open', self.port, str(e)),
                               "connect %s: could not open the port: %s",
                               self.port, e)
                raise
            time.sleep(0.1)  # let port settle

            # Probe with ? — non-destructive
            try:
                self._serial.reset_input_buffer()
                self._serial.write(RT_STATUS)
            except (serial.SerialException, OSError) as e:
                _log_throttled(logging.WARNING, ('query', self.port, str(e)),
                               "connect %s: could not send the status query: %s",
                               self.port, e)
            time.sleep(0.2)
            try:
                buf = self._serial.read(self._serial.in_waiting or 256)
            except (serial.SerialException, OSError):
                buf = b''
            if b'<' in buf and b'>' in buf:
                # Grbl alive — done, no soft-reset needed
                self._serial.reset_input_buffer()
                self.status = {'state': 'Idle',
                                'raw': buf.decode('ascii', 'replace')}
                return

            # Probe failed — wait for the boot banner (Falcon sometimes
            # needs a beat after USB enumeration before it'll talk).
            deadline = time.monotonic() + CONNECT_WAKEUP_DELAY_S
            while time.monotonic() < deadline:
                chunk = self._serial.read(256)
                if chunk:
                    buf += chunk
                    if b'Grbl' in buf:
                        break

            # Last resort: soft-reset. This DOES wake the controller but
            # puts it back into Alarm if homing is required ($22=1).
            # Only get here on a really stuck connection.
            if b'Grbl' not in buf and (b'<' not in buf or b'>' not in buf):
                self._serial.write(RT_SOFT_RESET)
                time.sleep(CONNECT_WAKEUP_DELAY_S)
                buf += self._serial.read(self._serial.in_waiting or 256)
                _log_throttled(
                    logging.WARNING, ('reset', self.port),
                    "connect %s: no reply to '?' or a boot banner; sent a "
                    "soft-reset (Grbl may now be in Alarm); reply: %r",
                    self.port, buf[-160:])
            else:
                _log_throttled(
                    logging.INFO, ('banner', self.port),
                    "connect %s: no reply to '?'; woke after waiting for "
                    "the boot banner: %r", self.port, buf[-160:])
            self._serial.reset_input_buffer()
            self.status = {'state': 'Idle',
                            'raw': buf.decode('ascii', 'replace')}

    def disconnect(self):
        """Close the serial port. Stops any in-flight stream first."""
        self.stop()
        with self._lock:
            if self._serial is not None:
                try:
                    self._serial.close()
                except Exception:
                    pass
                self._serial = None
            self.status = {'state': 'Disconnected'}

    def is_connected(self):
        with self._lock:
            return self._serial is not None and self._serial.is_open

    # ------------------------------------------------------------------
    # Real-time commands
    # ------------------------------------------------------------------

    def send_realtime(self, byte):
        """Send a single real-time command byte. Doesn't queue.
        Returns True when the byte was written, False when there is no
        open port or the write failed (2026-11-10; the run dialog's
        Pause and Resume buttons follow the answer)."""
        with self._lock:
            if self._serial is None or not self._serial.is_open:
                return False
            try:
                self._serial.write(byte)
                return True
            except (serial.SerialException, OSError) as e:
                _log_throttled(logging.WARNING,
                               ('realtime', self.port, byte, str(e)),
                               "could not send real-time command %r to the "
                               "laser on %s: %s", byte, self.port, e)
                return False

    def pause(self):
        """Feed hold — pauses motion; laser stays in current state.
        Returns whether the byte went out."""
        self._pause_flag.set()
        return self.send_realtime(RT_FEED_HOLD)

    def resume(self):
        """Resume from feed hold. Returns whether the byte went out."""
        self._pause_flag.clear()
        return self.send_realtime(RT_CYCLE_START)

    def stop(self):
        """Emergency stop: soft-reset clears planner buffer and stops motion.

        The worker thread is signalled to exit. Safe to call from any thread.

        Only sends RT_SOFT_RESET when there's an active stream to stop.
        Without the guard, the soft-reset puts the Falcon into Alarm
        state every time disconnect() is called — including the
        connect-poll-disconnect cycle used by status polling — which
        produces a continuous beep.
        """
        self._stop_flag.set()
        self._pause_flag.clear()
        if self._worker is not None and self._worker.is_alive():
            log.info("stop: soft-reset sent to end stream #%d at line %d/%d",
                     self._stream_session, self._sent_lines,
                     self._total_lines)
            self.send_realtime(RT_SOFT_RESET)
            with gc_held():          # the Tk thread waits here: see threads.py
                self._worker.join(timeout=2.0)
        self._worker = None

    def unlock(self):
        """Send `$X` to clear an alarm state."""
        with self._lock:
            if self._serial is None:
                return
            try:
                self._serial.write(b'$X\n')
                log.info("unlock ($X) sent on %s", self.port)
            except (serial.SerialException, OSError) as e:
                log.warning("unlock ($X) on %s: write failed: %s",
                            self.port, e)

    def home(self, timeout_s=60.0):
        """Send ``$H`` and block until Grbl returns ``ok`` (homing done)
        or an ``error:N`` / ``ALARM:N`` arrives.

        Returns a ``(success, message)`` tuple. ``message`` is the raw
        Grbl response (e.g. ``"ok"`` or ``"error:5"``). Caller must
        ensure no stream is active — this races for reads with the
        worker thread.

        ``timeout_s`` covers the whole homing cycle. On a Falcon2 Pro
        40W with $130=400/$131=415, homing typically completes in 15-25
        seconds; 60s is comfortable headroom.
        """
        t0 = time.monotonic()
        ok, msg = self._home(timeout_s)
        log.log(logging.INFO if ok else logging.WARNING,
                "home ($H) on %s: %s after %.1fs", self.port, msg,
                time.monotonic() - t0)
        return ok, msg

    def _home(self, timeout_s):
        with self._lock:
            if self._serial is None or not self._serial.is_open:
                return (False, "not connected")
            try:
                self._serial.reset_input_buffer()
                self._serial.write(b'$H\n')
            except (serial.SerialException, OSError) as e:
                return (False, f"write failed: {e}")
            deadline = time.monotonic() + timeout_s
            buf = b''
            while time.monotonic() < deadline:
                try:
                    chunk = self._serial.read(self._serial.in_waiting or 1)
                except (serial.SerialException, OSError) as e:
                    return (False, f"read failed: {e}")
                if chunk:
                    buf += chunk
                    while b'\n' in buf:
                        line, buf = buf.split(b'\n', 1)
                        text = line.decode('ascii', 'replace').strip()
                        if not text:
                            continue
                        if text == 'ok':
                            return (True, 'ok')
                        if text.startswith('error:'):
                            self.latest_error = text
                            return (False, text)
                        if text.startswith('ALARM:'):
                            self.latest_alarm = text
                            return (False, text)
                else:
                    time.sleep(0.05)
            return (False, f"timeout after {timeout_s:.0f}s")

    def get_status(self, timeout=0.3):
        """Synchronous ``?`` query. Returns a parsed status dict or None.

        Caller must not invoke this during an active stream — the worker
        thread reads the port and will race for the response. Intended
        for between-job UIs (origin calibration, jog dialogs) where the
        sender is connected but idle.
        """
        with self._lock:
            if self._serial is None or not self._serial.is_open:
                return None
            try:
                self._serial.reset_input_buffer()
                self._serial.write(RT_STATUS)
            except (serial.SerialException, OSError):
                return None
            deadline = time.monotonic() + timeout
            buf = b''
            while time.monotonic() < deadline:
                try:
                    chunk = self._serial.read(256)
                except (serial.SerialException, OSError):
                    return None
                if chunk:
                    buf += chunk
                    if b'>' in buf and b'<' in buf:
                        break
            for line in buf.decode('ascii', 'replace').splitlines():
                line = line.strip()
                if line.startswith('<') and line.endswith('>'):
                    parsed = parse_status(line)
                    if parsed:
                        self.status = parsed
                        return parsed
            return None

    # ------------------------------------------------------------------
    # Jog
    # ------------------------------------------------------------------

    def jog_and_wait(self, x=None, y=None, feed=2000, timeout_s=30.0):
        """Jog to an absolute MACHINE position and block until the head is
        there. Returns ``(success, message)`` like ``home``; the same rule
        applies: no stream may be running.

        A refused jog (out of travel, say) leaves the controller Idle where
        it was, so an Idle head that is still not there after 2 s has failed.
        """
        if self.jog(x=x, y=y, feed=feed, machine=True) is False:
            return (False, "not connected")
        t0 = time.monotonic()
        while time.monotonic() - t0 < timeout_s:
            time.sleep(0.1)
            st = self.get_status() or {}
            state, pos = str(st.get('state') or ''), st.get('mpos')
            if state.startswith('Alarm'):
                return (False, state)
            if state.startswith('Idle'):
                if pos and all(want is None or abs(have - want) < 1.0
                               for have, want in zip(pos, (x, y))):
                    return (True, "ok")
                if time.monotonic() - t0 > 2.0:
                    return (False, "the head did not move")
        return (False, "timeout")

    def jog(self, x=None, y=None, z=None, feed=2000, relative=False,
            machine=False):
        """Send a jog command. Uses Grbl 1.1 `$J=` syntax (cancellable).

        Safe to call during streaming: the write is serialized with
        the streamer's writes via self._lock, and the jog's eventual
        ``ok`` from Grbl is consumed by the stream reader without
        being counted as a stream-line ack (see ``_jogs_in_flight``).
        Without that bookkeeping, a mid-stream jog corrupts the
        character-counting protocol and Grbl can return error:8.
        """
        parts = []
        if relative:
            parts.append('G91')
        else:
            parts.append('G90')
            if machine:
                # Absolute MACHINE coordinates, whatever G92/G54 offset
                # is in force (Try Auto Locate targets an MPos; a G92
                # left by the previous Frame & Cut would shift it).
                parts.append('G53')
        if x is not None:
            parts.append(f'X{x}')
        if y is not None:
            parts.append(f'Y{y}')
        if z is not None:
            parts.append(f'Z{z}')
        parts.append(f'F{feed}')
        cmd = '$J=' + ''.join(parts) + '\n'
        # Returns True when the jog was written, False when there is no port
        # or the write failed (2026-11-10): the run dialog unlocks Start
        # Frame only on a jog that went out.
        with self._lock:
            if self._serial is None:
                return False
            try:
                self._serial.write(cmd.encode('ascii'))
                self._jogs_in_flight += 1
                log.info("jog on %s: %s (state=%s, mpos=%s)", self.port,
                         cmd.strip(), (self.status or {}).get('state'),
                         (self.status or {}).get('mpos'))
                return True
            except (serial.SerialException, OSError) as e:
                # do NOT count an unack-able jog
                log.warning("jog on %s: write failed: %s", self.port, e)
                return False

    # ------------------------------------------------------------------
    # Streaming
    # ------------------------------------------------------------------

    def start_stream(self, gcode_lines):
        """Start streaming a list of G-code lines on a worker thread.

        Lines should be strings WITHOUT trailing newlines (the streamer
        appends `\\n`). Comment-only / blank lines are skipped in
        the streamer loop (Grbl doesn't ack them).
        """
        # Old worker may still be exiting after _notify_done — give it
        # a brief join window before refusing. Without this, fast
        # restart-stream loops (calibration framing) hit a race where
        # is_alive() is still True for milliseconds after the worker
        # has logically completed.
        if self._worker is not None and self._worker.is_alive():
            with gc_held():
                self._worker.join(timeout=0.5)
            if self._worker.is_alive():
                raise RuntimeError("A stream is already in progress")
        self._stop_flag.clear()
        self._pause_flag.clear()
        self._total_lines = len(gcode_lines)
        self._sent_lines = 0
        self.latest_error = None
        self.latest_alarm = None
        # Reset jog tracking AND drain the OS serial buffer so any
        # leftover bytes (typically a jog `ok` from between-stream
        # nudging — the framing-loop window is a common trigger) don't
        # bleed into this stream's character-counting state. Without the
        # drain, the new worker's first read consumes the orphan `ok`
        # and treats it as a stream-line ack; that's mostly harmless
        # (it inflates ack_count without popping sent_lengths) but can
        # confuse the buffer-fullness estimate in subtle race cases.
        with self._lock:
            self._jogs_in_flight = 0
            try:
                if self._serial is not None:
                    self._serial.reset_input_buffer()
            except (serial.SerialException, OSError) as e:
                log.warning("stream start: could not clear the serial input "
                            "buffer on %s: %s", self.port, e)
        # Log the first few lines of every stream so we have a trail
        # if Grbl errors out mid-stream and the user closes the dialog
        # before reading the failing-line label.
        preview = gcode_lines[:8]
        self._stream_session += 1
        self._stream_start_time = time.monotonic()
        stream_type = _classify_stream(gcode_lines)
        gap = (self._stream_start_time - self._last_stream_end_time
               if self._last_stream_end_time else 0.0)
        log.info(
            "stream #%d start: type=%s, lines=%d, gap_since_last=%.2fs, "
            "prev_type=%s, prev_state=%s, prev_mpos=%s; preview=%s",
            self._stream_session, stream_type, len(gcode_lines), gap,
            self._last_stream_type,
            (self.status or {}).get('state'),
            (self.status or {}).get('mpos'),
            preview,
        )
        self._last_stream_type = stream_type
        self._worker = start_worker(self._stream_worker, args=(list(gcode_lines),),
                                    name='FalconSender-stream')

    def is_streaming(self):
        return self._worker is not None and self._worker.is_alive()

    def _stream_worker(self, lines):
        """Run on the worker thread. Implements character-counting protocol.

        Sends as many lines as fit in Grbl's 128-byte RX buffer at once.
        Each "ok" pops the oldest line length from the queue and frees
        that much room. Status polls are interleaved at STATUS_POLL_HZ.
        """
        try:
            self._stream_loop(lines)
        except Exception as e:
            self._notify_error(f"streamer crashed: {e}")
            self._notify_done("error")

    def _wake_parser_sync(self, timeout_s=2.0):
        """Send a no-op G-code line and wait for `ok` before the main
        stream starts. Empirically the Falcon's parser can stay
        dormant after an idle gap — the first stream line gets
        swallowed and the head moves a fraction then stops, with the
        controller still reporting Idle. A real (parser-bound) command
        + ack wakes the pipeline reliably; once it's processed one
        command it stays awake for the duration of the stream.

        ``G4 P0.01`` is a 10 ms dwell — instant, no motion, always-
        valid. Returns True if `ok` arrives within ``timeout_s``,
        False if we timed out or saw an error.
        """
        ser = self._serial
        if ser is None:
            return False
        try:
            with self._lock:
                ser.reset_input_buffer()
                ser.write(b'G4 P0.01\n')
        except (serial.SerialException, OSError) as e:
            log.warning("wake-parser write failed: %s", e)
            return False
        deadline = time.monotonic() + timeout_s
        buf = b''
        while time.monotonic() < deadline:
            try:
                chunk = ser.read(ser.in_waiting or 1)
            except (serial.SerialException, OSError) as e:
                log.warning("wake-parser read failed: %s", e)
                return False
            if chunk:
                buf += chunk
                if b'ok' in buf:
                    log.info("wake-parser: acked in %.0f ms",
                             1000 * (time.monotonic() - (deadline - timeout_s)))
                    return True
                if b'error:' in buf or b'ALARM:' in buf:
                    log.warning("wake-parser: bad response %r", buf)
                    return False
            else:
                time.sleep(0.01)
        log.warning("wake-parser: timed out (response so far: %r)", buf)
        return False

    def _unlock_sync(self, timeout_s=1.0):
        """Send `$X` and wait for `ok`. Idempotent unlock — safe to call
        before every stream so a sticky Alarm from the previous job
        (e.g. soft-limit triggered by a jog-shifted cut) doesn't force
        the user to restart the Falcon. No-op when Grbl is already Idle.

        Returns True on `ok`, False on timeout / error.
        """
        ser = self._serial
        if ser is None:
            return False
        try:
            with self._lock:
                ser.write(b'$X\n')
        except (serial.SerialException, OSError) as e:
            log.warning("unlock write failed: %s", e)
            return False
        deadline = time.monotonic() + timeout_s
        buf = b''
        while time.monotonic() < deadline:
            try:
                chunk = ser.read(ser.in_waiting or 1)
            except (serial.SerialException, OSError) as e:
                log.warning("unlock read failed: %s", e)
                return False
            if chunk:
                buf += chunk
                if b'ok' in buf:
                    log.info("unlock ($X): acked in %.0f ms",
                             1000 * (time.monotonic() - (deadline - timeout_s)))
                    return True
                if b'error:' in buf:
                    log.warning("unlock ($X): error response %r", buf)
                    return False
            else:
                time.sleep(0.01)
        log.warning("unlock ($X): timed out (response so far: %r)", buf)
        return False

    def _stream_loop(self, lines):
        ser = self._serial
        if ser is None:
            self._notify_error("no serial connection")
            self._notify_done("error")
            return

        # Hard wake-up. Empirically the Falcon's command parser can
        # stay dormant after an idle gap and swallow the first stream
        # line, producing a partial-then-stalled run that the user
        # has to abort and restart. The real-time `?` ping below
        # alone isn't enough because `?` bypasses the parser. Sending
        # a known-good G-code line (10 ms dwell, no motion) and
        # waiting for `ok` GUARANTEES the parser has run a command
        # before the main stream starts — once awake, it stays awake.
        self._wake_parser_sync()

        # Safety unlock. If a previous stream left Grbl in Alarm (Frame
        # & Cut's known cut-stops-before-cutting bug is the recurring
        # example — a jog-shifted cut bbox can trip a soft limit), $X
        # clears it without requiring a Falcon power cycle. No-op when
        # Grbl is Idle, so safe to fire unconditionally.
        self._unlock_sync()

        # We used to do an in-line MPos snapshot here, but that consumed
        # status bytes in ways the mock tests didn't expect. The normal
        # status poll a few lines down does the same job within the first
        # poll interval (~50ms) and updates self.status on the on_status
        # path, which the M-code trace below picks up.
        log.info("stream #%d ready: jogs_in_flight=%d, prev_state=%s, prev_mpos=%s",
                 self._stream_session, self._jogs_in_flight,
                 (self.status or {}).get('state'),
                 (self.status or {}).get('mpos'))

        # Followup real-time ping — also gets us an initial status
        # response so on_status fires before the stream is well
        # underway. Cheap, leaves no state.
        self.send_realtime(RT_STATUS)
        time.sleep(0.05)

        sent_lengths = deque()  # lengths of in-flight lines waiting on "ok"
        ack_count = 0           # how many lines have been acknowledged
        line_idx = 0
        last_poll = 0.0
        rx_buf = b''
        poll_interval = 1.0 / STATUS_POLL_HZ
        finished_sending = False
        reason = "complete"
        last_ack_time = time.monotonic()      # for stall watchdog
        idle_since = None                      # when state first became Idle
        stall_recoveries = 0                   # count per stream

        while True:
            if self._stop_flag.is_set():
                reason = "stopped"
                break

            # 1) Send next line if there's room in Grbl's buffer
            if (not finished_sending
                and not self._pause_flag.is_set()
                and line_idx < len(lines)):
                raw = lines[line_idx].strip()
                # Grbl 1.1 does NOT send `ok` for comment-only or
                # blank lines. Sending them anyway would leave the
                # character-counting streamer waiting forever for an
                # ack that never arrives. Skip them client-side and
                # advance ack_count alongside line_idx so the
                # done-check (ack_count >= line_idx) still fires.
                if not raw or raw.startswith(';'):
                    line_idx += 1
                    ack_count += 1
                    self._sent_lines = line_idx
                    self._notify_progress(line_idx, self._total_lines)
                    continue
                next_line = raw + '\n'
                next_bytes = next_line.encode('ascii', errors='replace')
                if sum(sent_lengths) + len(next_bytes) < GRBL_RX_BUFFER:
                    # Serialize with jog() / send_realtime() / etc. so
                    # the bytes can't interleave with another writer.
                    # Concurrent writes garble Grbl's line parser and
                    # produce things like error:8.
                    try:
                        with self._lock:
                            ser.write(next_bytes)
                    except (serial.SerialException, OSError) as e:
                        self._notify_error(f"serial write failed: {e}")
                        reason = "error"
                        break
                    sent_lengths.append(len(next_bytes))
                    line_idx += 1
                    self._sent_lines = line_idx
                    self._notify_progress(line_idx, self._total_lines)
                    # Trace spindle/coolant M-codes + G92/G10 frame
                    # changes — these are the lines whose timing is
                    # most likely to interact with the cut-alarm bug
                    # we're investigating.
                    upper = raw.upper()
                    if (upper.startswith(('M3', 'M4', 'M5', 'M7', 'M8', 'M9',
                                          'G92', 'G10'))):
                        log.info(
                            "stream #%d line %d: %s (state=%s, mpos=%s)",
                            self._stream_session, line_idx, raw,
                            (self.status or {}).get('state'),
                            (self.status or {}).get('mpos'))
                else:
                    pass  # buffer is full, wait for an ack

            if line_idx >= len(lines):
                finished_sending = True

            # 2) Read everything available; split on newlines
            try:
                chunk = ser.read(ser.in_waiting or 1)
            except (serial.SerialException, OSError) as e:
                self._notify_error(f"serial read failed: {e}")
                reason = "error"
                break
            if chunk:
                rx_buf += chunk
                while b'\n' in rx_buf:
                    line, rx_buf = rx_buf.split(b'\n', 1)
                    text = line.decode('ascii', errors='replace').strip()
                    if not text:
                        continue
                    if text == 'ok':
                        # Each jog command Grbl receives also produces an
                        # `ok`. Consume those FIRST so we don't mistake a
                        # jog ack for a stream-line ack (which would drain
                        # sent_lengths early and let the streamer over-
                        # fill Grbl's RX buffer).
                        with self._lock:
                            if self._jogs_in_flight > 0:
                                self._jogs_in_flight -= 1
                                continue
                        if sent_lengths:
                            sent_lengths.popleft()
                        ack_count += 1
                        last_ack_time = time.monotonic()
                    elif text.startswith('error:'):
                        # If jogs are in flight, this error is more
                        # likely from the jog than from the stream
                        # (Grbl returns errors in command-receive
                        # order). Consume it against the jog queue
                        # and keep streaming — surfacing the error
                        # so the UI can show it, but not killing the
                        # stream over a rejected jog.
                        with self._lock:
                            if self._jogs_in_flight > 0:
                                self._jogs_in_flight -= 1
                                self.latest_error = text
                                self._notify_error(text)
                                continue
                        self.latest_error = text
                        self._notify_error(text)
                        # Per Grbl docs, an error means the controller
                        # entered an alarm state. Force-complete the
                        # streamer so the done-condition fires on the
                        # next loop iteration.
                        reason = "error"
                        finished_sending = True
                        ack_count = line_idx
                        sent_lengths.clear()
                        failing = (lines[line_idx - 1]
                                   if 0 < line_idx <= len(lines)
                                   else "<none>")
                        log.warning(
                            "stream error: %s ; failing line %d: %r ; "
                            "state=%s mpos=%s",
                            text, line_idx, failing,
                            (self.status or {}).get('state'),
                            (self.status or {}).get('mpos'))
                    elif text.startswith('ALARM:'):
                        self.latest_alarm = text
                        if self.on_alarm:
                            try:
                                self.on_alarm(text)
                            except Exception:
                                log.exception("the laser dialog's alarm "
                                              "handler failed (%s)", text)
                        reason = "error"
                        finished_sending = True
                        ack_count = line_idx
                        sent_lengths.clear()
                        failing = (lines[line_idx - 1]
                                   if 0 < line_idx <= len(lines)
                                   else "<none>")
                        log.warning(
                            "stream ALARM: %s ; line %d: %r ; "
                            "state=%s mpos=%s",
                            text, line_idx, failing,
                            (self.status or {}).get('state'),
                            (self.status or {}).get('mpos'))
                    elif text.startswith('<'):
                        parsed = parse_status(text)
                        if parsed:
                            self.status = parsed
                            # Track Idle continuity for the stall watchdog
                            if parsed.get('state') == 'Idle':
                                if idle_since is None:
                                    idle_since = time.monotonic()
                            else:
                                idle_since = None
                            if self.on_status:
                                try:
                                    self.on_status(parsed)
                                except Exception as e:
                                    _log_throttled(
                                        logging.WARNING,
                                        ('cb', 'on_status', repr(e)),
                                        "the laser dialog's status handler "
                                        "failed: %r", e)

            # 3) Poll status periodically
            now = time.monotonic()
            if now - last_poll >= poll_interval:
                self.send_realtime(RT_STATUS)
                last_poll = now

            # 3b) Stall watchdog with auto-recovery. If Grbl has been
            # Idle for STALL_TIMEOUT_S while we still have lines
            # marked in-flight (sent_lengths non-empty) and no ack
            # has arrived in that window, an `ok` byte was lost over
            # USB. Because Idle means Grbl's planner is empty AND
            # its serial RX has been processed, every line we sent
            # is definitively done — we just lost the ack(s). Safely
            # resync the character-count and continue. Cap recoveries
            # per stream so a truly broken USB link still fails out
            # instead of looping forever.
            if (sent_lengths
                    and idle_since is not None
                    and (now - idle_since) > STALL_TIMEOUT_S
                    and (now - last_ack_time) > STALL_TIMEOUT_S):
                pct = (100 * line_idx // self._total_lines
                       if self._total_lines else 0)
                recovered = len(sent_lengths)
                stall_recoveries += 1
                if stall_recoveries > MAX_STALL_RECOVERIES:
                    self._notify_error(
                        f"streamer giving up at line {line_idx} / "
                        f"{self._total_lines} ({pct}%) — "
                        f"{MAX_STALL_RECOVERIES} lost-ack recoveries "
                        f"in one job. Check USB cable / hub."
                    )
                    reason = "error"
                    break
                # Resync. Grbl is done with every sent line.
                sent_lengths.clear()
                ack_count = line_idx
                last_ack_time = now
                idle_since = None  # require fresh Idle observation
                self._notify_error(
                    f"recovered lost ack(s) at line {line_idx} / "
                    f"{self._total_lines} ({pct}%) — {recovered} "
                    f"line(s) confirmed done via Idle state. "
                    f"Continuing."
                )

            # 4) Are we done? All sent AND all acknowledged.
            if finished_sending and ack_count >= line_idx:
                # Wait for the controller to actually finish motion
                self._wait_for_idle()
                break

            if not chunk:
                # Brief sleep when nothing came back; prevents 100% CPU spin
                time.sleep(0.005)

        # If stop() was called after streaming completed but before the
        # idle wait finished, report "stopped" rather than "complete" so
        # the UI reflects the user's intent.
        if self._stop_flag.is_set() and reason == "complete":
            reason = "stopped"
        self._last_stream_end_time = time.monotonic()
        duration = self._last_stream_end_time - self._stream_start_time
        log.info(
            "stream #%d done: reason=%s, lines_sent=%d/%d, duration=%.2fs, "
            "final_state=%s, final_mpos=%s",
            self._stream_session, reason, self._sent_lines,
            self._total_lines, duration,
            (self.status or {}).get('state'),
            (self.status or {}).get('mpos'))
        self._notify_done(reason)

    def _wait_for_idle(self, timeout_s=120.0):
        """After the last `ok`, the planner still has motion queued. Poll
        until state is Idle (or alarm) or timeout."""
        deadline = time.monotonic() + timeout_s
        while time.monotonic() < deadline:
            if self._stop_flag.is_set():
                return
            self.send_realtime(RT_STATUS)
            time.sleep(0.1)
            try:
                chunk = self._serial.read(self._serial.in_waiting or 1)
            except (serial.SerialException, OSError):
                return
            if chunk:
                text = chunk.decode('ascii', errors='replace')
                for line in text.splitlines():
                    if line.startswith('<'):
                        parsed = parse_status(line)
                        if parsed:
                            self.status = parsed
                            if self.on_status:
                                try:
                                    self.on_status(parsed)
                                except Exception as e:
                                    _log_throttled(
                                        logging.WARNING,
                                        ('cb', 'on_status', repr(e)),
                                        "the laser dialog's status handler "
                                        "failed: %r", e)
                            if parsed.get('state') in ('Idle', 'Alarm'):
                                return

    # ------------------------------------------------------------------
    # Callback shims
    # ------------------------------------------------------------------

    def _notify_progress(self, sent, total):
        if self.on_progress:
            try:
                self.on_progress(sent, total)
            except Exception as e:
                _log_throttled(logging.WARNING,
                               ('cb', 'on_progress', repr(e)),
                               "the laser dialog's progress handler "
                               "failed: %r", e)

    def _notify_error(self, msg):
        if self.on_error:
            try:
                self.on_error(msg)
            except Exception:
                log.exception("the laser dialog's error handler failed (%s)",
                              msg)

    def _notify_done(self, reason):
        if self.on_done:
            try:
                self.on_done(reason)
            except Exception:
                log.exception("the laser dialog's end-of-run handler failed "
                              "(reason %s)", reason)
