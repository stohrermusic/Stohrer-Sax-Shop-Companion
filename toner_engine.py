"""
Tone analyzer engine for Stohrer Sax Shop Companion.

Handles audio capture, FFT, fundamental pitch detection (peak-picking with harmonic series verification),
harmonic extraction, and tone descriptor computation. Pure math/audio —
no tkinter dependency.

Saxophone-specific: analyzes both even and odd harmonics (conical bore),
up to the 20th harmonic, in the range relevant to saxophone (Bb2–F#6
fundamentals, harmonics up to ~8kHz).

Requires: numpy, sounddevice (imported with try/except for graceful fallback)
"""

import math
import json
import logging
import os
from collections import deque, namedtuple

from threads import gc_held, start_worker

log = logging.getLogger(__name__)

# numpy and sounddevice are imported separately: the analysis math needs only
# numpy, and a build with numpy but no sounddevice (the Intel Mac) must keep
# `np` usable. One combined try used to set np = None whenever sounddevice was
# missing, which broke every engine test on that build (2026-10-06).
try:
    import numpy as np
except ImportError:
    np = None
try:
    import sounddevice as sd
except (ImportError, OSError):
    sd = None
except Exception as _audio_error:
    # sounddevice starts PortAudio when it is imported, and a machine whose sound system
    # will not start raises sounddevice.PortAudioError there (it cannot be named: the
    # import is what failed). Uncaught, that ended the whole app at launch for want of a
    # tuner (a CI Linux runner, 2026-11-12: "Error initializing PortAudio"). No audio.
    import logging as _logging
    _logging.getLogger(__name__).warning("audio unavailable: PortAudio did not start: %s", _audio_error)
    sd = None
AUDIO_AVAILABLE = np is not None and sd is not None

from audio_utils import AudioRingBuffer, hann_peak_freq, synthetic_tone  # noqa: E402 — shared with tuner_engine


# ============================================
# CONSTANTS
# ============================================

SAMPLE_RATE = 44100
BUFFER_SECONDS = 0.4          # 400ms for better low-frequency resolution
BUFFER_SIZE = int(SAMPLE_RATE * BUFFER_SECONDS)
FFT_SIZE = 16384              # ~370ms, ~2.69 Hz bin resolution
WINDOW_S = FFT_SIZE / SAMPLE_RATE  # one analysis window: a frame reads the last WINDOW_S (0.37 s) of sound

MAX_HARMONICS = 20            # Analyze up to 20th harmonic
SPECTRUM_MAX_HZ = 8000        # Display range for spectrum

PITCH_CLASSES = ['C', 'C#', 'D', 'D#', 'E', 'F', 'F#', 'G', 'G#', 'A', 'A#', 'B']

# Minimum fundamental frequency. Bari sax written Bb3 = concert Db2 (~69 Hz),
# so 65 Hz covers all standard saxophone types including baritone.
MIN_FUNDAMENTAL_HZ = 65.0
# Bass alone goes lower: its four lowest notes (G#1 51.9 Hz to B1 61.7 Hz) lie under
# 65 Hz and read an octave up even clean. 50 Hz reads every bass note right under every
# condition of the generated sweep; 45 Hz let a noise bump in (2026-11-11).
MIN_FUNDAMENTAL_HZ_BASS = 50.0
# Maximum fundamental frequency (altissimo range ~ 1500 Hz)
MAX_FUNDAMENTAL_HZ = 2000.0

# --- Fundamental detection tuning parameters ---
# Noise floor multiplier for sub-harmonic peak threshold (low divisors ≤3)
SUBHARM_NOISE_MULT_STRICT = 3.0
# Noise floor multiplier for sub-harmonic peak threshold (high divisors 4-5)
SUBHARM_NOISE_MULT_RELAXED = 2.0
# Prominence ratio for sub-harmonic peak vs neighbors (low divisors ≤3)
SUBHARM_PROMINENCE_STRICT = 1.5
# Prominence ratio for sub-harmonic peak vs neighbors (high divisors 4-5)
SUBHARM_PROMINENCE_RELAXED = 1.3
# Noise floor multiplier for harmonic series verification peaks
HARMONIC_VERIFY_NOISE_MULT = 3.0
# A sub-harmonic candidate's own peak must also be within this many dB of the
# strongest peak in the fundamental range. The thresholds above are set against the
# window's noise median, which a quiet room or a clean tone puts so low that spectral
# leakage at a third or a fifth of a note passes for its fundamental: measured
# 2026-11-11, spurious candidates sat 44 to 71 dB under the strongest peak, real
# fundamentals 8 dB under at worst in generated tones and 22 dB at the 99th
# percentile of Matt's library (8,114 captures).
SUBHARM_MIN_REL_DB = -36.0
# Required harmonic matches for low divisors (2-3), counting the sub-harmonic's
# own peak; the rest must come from multiples coprime to the divisor
HARMONIC_MATCHES_LOW = 2
# Required harmonic matches for high divisors (4-5), same counting
HARMONIC_MATCHES_HIGH = 3
# Octave jump hysteresis: new peak must be this much stronger to override previous
OCTAVE_HYSTERESIS_FACTOR = 1.5
# An octave jump that is not the clearly stronger peak is held at the previous octave
# for at most this many windows in a row (6 x 23 ms = 0.14 s); after that the window's
# own reading wins (see _settle_octave). Measured 2026-11-11 on generated tones and the
# recordings corpus: 3 to 12 all read every generated note right (16 reaches into a
# capture's kept frames); 6 corrects every wrong capture the old hold made and halves
# the flicker of no hold; 8 and above leave some of them wrong.
OCTAVE_LATCH_WINDOWS = 6

# --- Signal level and sensitivity ---
# RMS display scaling factor (maps raw RMS to 0-1 signal level indicator)
RMS_DISPLAY_SCALE = 10.0
# Base minimum RMS threshold before sensitivity scaling
RMS_MIN_BASE = 0.002
# Sensitivity range factor: maps sensitivity 0-100 to threshold scale 1.0-5.0
TONER_SENSITIVITY_FACTOR = 0.04

# --- Harmonic extraction ---
# Noise floor cutoff: harmonics weaker than this (dB re: fundamental) are discarded
HARMONIC_NOISE_FLOOR_DB = -60.0
# Cents deviation clamp for harmonic position
HARMONIC_CENTS_CLAMP = 100.0

# --- Descriptor scaling constants ---
# Richness significance threshold (dB re: fundamental) for "significant" harmonics
RICHNESS_SIG_THRESHOLD_DB = -35.0
# Richness: raw spectral flatness*coverage range mapped to gauge
RICHNESS_RAW_MIN = 0.50      # Below this = gauge 0%
RICHNESS_RAW_RANGE = 0.45    # 0.95 - 0.50
# Multi-frame averaging: smooth harmonic data across N frames before computing
# descriptors.  Reduces per-frame noise (~16% stdev within same note) without
# adding latency — consecutive FFT frames overlap heavily (~90% shared audio).
DESCRIPTOR_AVG_FRAMES = 3
# Warmth: H2 (octave harmonic) strength relative to fundamental.
# Strong H2 = round, warm quality. BA tenor reads -1.0 dB (very warm),
# Selmer Supreme reads -10.9 dB (thin). Maps -12 to 0 dB → 0-100%.
WARMTH_DB_FLOOR = -12.0      # H2 at or below this = gauge 0%
WARMTH_DB_RANGE = 12.0       # -12 to 0 dB maps to 0-100%

# --- Stream health ---
# Consecutive stale audio reads before triggering stream restart (~1s at 30fps)
TONER_STALE_RESTART_THRESHOLD = 30

# --- Spectral quality check ---
# Fraction of frames with weak low-freq energy to flag poor mic quality
SPECTRAL_QUALITY_THRESHOLD = 0.6
# Low-freq energy must be below this fraction of mid-freq energy to count as weak
LOW_FREQ_WEAKNESS_RATIO = 0.05

# --- Recording quality (harmonic rolloff) ---
# Average dB drop per harmonic from H2 to H12.  Good close-mic condenser
# setups read 1.0–2.0 dB/harmonic; a laptop mic across the room reads 3.0+.
# Different mic classes have different intrinsic HF response — ribbons and
# (to a lesser extent) dynamics naturally read higher than condensers
# regardless of recording quality, so the warning threshold is mic-aware
# via get_rolloff_threshold() below. The constant remains as the
# condenser/unknown default.
ROLLOFF_WARN_THRESHOLD = 2.5   # dB/harmonic — condenser default
ROLLOFF_MIN_CAPTURES = 5       # need this many before checking


def get_rolloff_threshold(mic_type, sax_type=None):
    """Mic-class- and sax-type-aware rolloff warning threshold (dB/harmonic).

    Ribbons attenuate high frequencies more than condensers as a matter
    of physics (the velocity-sensing element falls off above a few kHz).
    Dynamics fall in between. Higher-pitched horns also read higher
    rolloff because their upper harmonics reach further into the mic's
    high-frequency rolloff region.

    Sax-type adjustments are bolted on top of the mic-class base. They
    are conservative — bumped only enough to stop legitimately-rolloff-
    heavy combinations from false-firing the warning. NOT calibrated
    against a population:
      - alto + dynamic: 3.5 (a contributed Conn 6M with RE20 reads 2.99–3.49
        across 8 mpcs; same mic on his bari reads 1.5–2.3)
    Refine as more sax-type × mic-type combinations come in.

    Sax_type defaults to None for backward compat — callers without sax
    info still get the mic-only behavior.
    """
    mt = (mic_type or '').lower()
    st = (sax_type or '').lower()

    if mt == 'ribbon':
        return 3.5
    if mt == 'dynamic':
        # Alto reads ~1 dB/H higher than tenor/bari with the same dynamic
        # mic — one player's two shootouts are the only data point so far.
        if st == 'alto':
            return 3.5
        return 2.8
    return ROLLOFF_WARN_THRESHOLD  # condenser, other, or unknown

# Calibration capture: written chromatic scale Bb3 to F6
# These are WRITTEN pitches — the transposition to concert pitch
# happens using SAX_TRANSPOSITIONS when computing expected frequencies.
CALIBRATION_NOTES = [
    'A#3', 'B3',
    'C4', 'C#4', 'D4', 'D#4', 'E4', 'F4', 'F#4', 'G4', 'G#4', 'A4', 'A#4', 'B4',
    'C5', 'C#5', 'D5', 'D#5', 'E5', 'F5', 'F#5', 'G5', 'G#5', 'A5', 'A#5', 'B5',
    'C6', 'C#6', 'D6', 'D#6', 'E6', 'F6',
]
CALIBRATION_DURATION_S = 5.0  # Seconds per note


# ============================================
# ANALYSIS RESULT
# ============================================

HarmonicInfo = namedtuple('HarmonicInfo', [
    'harmonic_number',   # 1=fundamental, 2=2nd harmonic, etc.
    'expected_freq',     # Hz, ideal position
    'actual_freq',       # Hz, measured (parabolic interp)
    'magnitude_db',      # dB relative to fundamental
    'cents_deviation',   # cents off from ideal harmonic ratio
])


class TonerResult:
    """Result of one tone analysis frame."""
    __slots__ = [
        'fundamental_freq',      # Hz (0 if no pitch detected)
        'fundamental_note',      # str like "C4", "Bb3"
        'fundamental_cents',     # cents offset from nearest semitone
        'harmonics',             # list of HarmonicInfo
        'spectrum_db',           # numpy array, dB magnitude for spectrum display
        'spectrum_freqs',        # numpy array, frequency axis
        'harmonic_bars',         # list of (freq, magnitude_db) for bar-only mode
        'descriptors',           # dict: richness, warmth
        'signal_level',          # 0.0-1.0, RMS input level
        'level_dbfs',            # dB against full scale, or None in silence (level_dbfs)
        'spectral_centroid',     # Hz, amplitude-weighted center of harmonic series
    ]

    def __init__(self):
        self.fundamental_freq = 0.0
        self.fundamental_note = ""
        self.fundamental_cents = 0.0
        self.harmonics = []
        self.spectrum_db = None
        self.spectrum_freqs = None
        self.harmonic_bars = []
        self.descriptors = {
            'richness': 0.0,
            'warmth': 0.0,
            'low_harmonic_data': False,
        }
        self.signal_level = 0.0
        self.level_dbfs = None
        self.spectral_centroid = 0.0


def level_dbfs(rms):
    """An rms as dB against full scale; None for silence. Against the input, so a level
    compares with another taken at the same microphone place and gain, not with a sound
    level meter. (2026-11-10.)"""
    return 20.0 * math.log10(rms) if rms > 0.0 else None


def mean_level_dbfs(levels):
    """The level of frames taken together: their power averaged, not their decibels;
    None with none."""
    got = [10.0 ** (v / 10.0) for v in levels if v is not None]
    return round(10.0 * math.log10(sum(got) / len(got)), 1) if got else None


# ============================================
# TONER ENGINE
# ============================================

# Keywords that identify built-in/laptop mics (case-insensitive)
_BUILTIN_MIC_KEYWORDS = [
    'built-in', 'internal', 'microphone array', 'realtek',
    'integrated', 'laptop', 'webcam',
]


MIC_CHECK_BOUND_S = 5.0   # how long the default-device query may take before it is given up


def check_mic_quality():
    """Check if the default input device looks like a built-in mic.

    Returns:
        (is_builtin, device_name) — is_builtin is True if the default
        input device name matches known built-in mic patterns.

    The device query runs on a daemon thread with a bound (2026-11-10):
    PortAudio can block without bound on a machine with a strange audio
    device, and this is the one query the Toner tab makes on its first
    start before any stream is opened, synthetic tone or not, so the
    toner suite and the CI tour reach it too. Past the bound the check
    answers (False, "unknown") and logs once; the stuck thread is left
    behind.
    """
    if not AUDIO_AVAILABLE:
        return False, "unknown"
    box = {}

    def query():
        try:
            default_input = sd.default.device[0]
            if default_input is None or default_input < 0:
                box['result'] = (False, "unknown")
                return
            info = sd.query_devices(default_input)
            name = info.get('name', '')
            name_lower = name.lower()
            box['result'] = (any(kw in name_lower for kw in _BUILTIN_MIC_KEYWORDS), name)
        except Exception:
            box['result'] = (False, "unknown")

    with gc_held():                  # the Tk thread waits here: see threads.py
        t = start_worker(query, name="mic-check")
        t.join(MIC_CHECK_BOUND_S)
    if t.is_alive():
        log.warning("the audio device did not answer a device query in %.0f s; "
                    "the microphone check is skipped", MIC_CHECK_BOUND_S)
        return False, "unknown"
    return box.get('result', (False, "unknown"))


class TonerEngine:
    """Audio capture and tone analysis engine."""

    def __init__(self):
        self._stream = None
        self._ring_buffer = None
        self._reference_pitch = 440.0
        self._sensitivity = 50
        self._running = False
        self._window = None
        self._last_fundamental = 0.0  # For temporal smoothing
        self._octave_pending = 0      # (direction, windows in a row) of an octave jump being held, or 0
        self._latch_windows = OCTAVE_LATCH_WINDOWS
        self._min_fundamental_hz = min_fundamental_hz_for(None)
        # Synthetic source (see audio_utils.synthetic_tone): when set (Hz),
        # start() opens no microphone and analyze() feeds a harmonic-rich
        # tone into the ring buffer itself. Test/CI hook, never set in use.
        self.synthetic_hz = None
        self._synth_pos = 0
        self._samples_in = 0      # samples the input has handed over since start(): the audio clock
        self._harmonic_history = deque(maxlen=DESCRIPTOR_AVG_FRAMES)
        self._last_device = None  # For auto-restart
        self._stale_count = 0  # Consecutive stale reads
        self.last_error = None     # Set when stream restart fails
        self._break_freq = DEFAULT_BREAK_FREQ  # Benade spectral break frequency
        self.sax_type = None  # set via set_sax_type()
        self._mic_quality_warned = False  # Only warn once per session
        self._spectral_check_frames = 0  # Count frames for spectral quality check
        self._low_energy_frames = 0  # Frames where low freqs are suspiciously weak
        self._recording_chunks = None  # list of numpy arrays when recording

    def check_spectral_quality(self):
        """Check if the mic shows poor low-frequency response.

        Returns True if the mic appears to have low-freq rolloff
        (likely a built-in/laptop mic). Only meaningful after ~30
        frames of real audio have been analyzed.
        """
        if self._spectral_check_frames < 20:
            return False  # Not enough data yet
        # If >60% of frames show weak low-frequency energy, flag it
        return self._low_energy_frames > self._spectral_check_frames * SPECTRAL_QUALITY_THRESHOLD

    def set_break_frequency(self, hz):
        """Set the Benade break frequency for sax type."""
        self._break_freq = float(hz)

    def set_sax_type(self, sax_type):
        """Set break frequency from saxophone type name."""
        # Stored so callers (e.g. the live rolloff warning) can read back
        # which sax the engine is configured for.
        self.sax_type = sax_type
        self._break_freq = BREAK_FREQUENCIES.get(sax_type, DEFAULT_BREAK_FREQ)
        self._min_fundamental_hz = min_fundamental_hz_for(sax_type)

    @property
    def reference_pitch(self):
        return self._reference_pitch

    def set_reference_pitch(self, hz):
        self._reference_pitch = float(hz)

    def set_sensitivity(self, value):
        self._sensitivity = max(0, min(100, int(value)))

    def start(self, device=None, keep_clock=False):
        """Start audio capture. Returns (success, error_message). `keep_clock` leaves the
        audio clock where it stood, for a capture that goes on after a pause."""
        if not AUDIO_AVAILABLE:
            return False, "Audio libraries not available.\nInstall numpy and sounddevice:\n  pip install numpy sounddevice"

        if self._running:
            self.stop()

        self._ring_buffer = AudioRingBuffer(BUFFER_SIZE)
        self._window = np.hanning(FFT_SIZE).astype(np.float32)
        self._last_device = device
        self._stale_count = 0
        if not keep_clock:
            self._samples_in = 0
        self.last_error = None

        if self.synthetic_hz:
            self._stream = None
            self._synth_pos = 0
            self._running = True
            return True, None

        try:
            self._stream = sd.InputStream(
                samplerate=SAMPLE_RATE,
                channels=1,
                dtype='float32',
                blocksize=1024,
                device=device,
                callback=self._audio_callback,
            )
            self._stream.start()
            self._running = True
            return True, None
        except Exception as e:
            self._running = False
            return False, str(e)

    def stop(self):
        self._running = False
        if self._stream is not None:
            try:
                self._stream.stop()
                self._stream.close()
            except Exception:
                pass
            self._stream = None
        self._ring_buffer = None

    def _feed_synthetic(self):
        """Next chunk of the synthetic tone into the ring buffer: fundamental
        plus six harmonics rolling off 3-4 dB each, like a reed instrument."""
        n = 1024
        self._ring_buffer.write(synthetic_tone(
            self._synth_pos, n, float(self.synthetic_hz), SAMPLE_RATE,
            harmonics_db=(0.0, -3.0, -6.0, -10.0, -14.0, -18.0, -22.0)))
        self._synth_pos += n
        self._samples_in += n

    @property
    def audio_time_s(self):
        """Seconds of sound the input has handed over since start(): the capture
        machine's clock. Audio time, not the wall clock, so a WAV fed faster than
        real time counts the same seconds; on a live microphone the two agree
        (2026-11-10)."""
        return self._samples_in / SAMPLE_RATE

    def start_recording(self):
        """Begin accumulating raw audio for WAV export. The recording's clock starts
        here: `recording_time_s` is the audio time since, which is where in the WAV a
        later moment falls (each guided note's `wav_start_s` / `wav_end_s`)."""
        self._recording_chunks = []
        self._recording_start_s = self.audio_time_s

    @property
    def recording_time_s(self):
        """Seconds of recording so far (audio time since start_recording), or None
        while nothing is being recorded."""
        if self._recording_chunks is None:
            return None
        return self.audio_time_s - self._recording_start_s

    def stop_recording(self):
        """Stop accumulating audio. Returns the chunks list, or None."""
        chunks = self._recording_chunks
        self._recording_chunks = None
        return chunks

    @staticmethod
    def save_recording(chunks, filepath):
        """Write accumulated audio chunks to a 16-bit WAV file."""
        import wave
        if not chunks:
            return
        audio = np.concatenate(chunks)
        # Convert float32 [-1,1] to int16
        int_data = np.clip(audio * 32767, -32768, 32767).astype(np.int16)
        with wave.open(filepath, 'wb') as wf:
            wf.setnchannels(1)
            wf.setsampwidth(2)
            wf.setframerate(SAMPLE_RATE)
            wf.writeframes(int_data.tobytes())

    @property
    def is_running(self):
        return self._running

    def _audio_callback(self, indata, frames, time_info, status):
        self._samples_in += int(frames)
        if self._ring_buffer is not None:
            self._ring_buffer.write(indata[:, 0])
        chunks = self._recording_chunks
        if chunks is not None:
            chunks.append(indata[:, 0].copy())

    def analyze(self):
        """Analyze current audio buffer. Returns TonerResult.

        Monitors stream health and auto-restarts if the audio callback
        appears to have died (no new data for >1 second).
        """
        result = TonerResult()

        buf = self._ring_buffer
        if not self._running or buf is None:
            return result

        if self.synthetic_hz:
            self._feed_synthetic()

        # Check stream health: if buffer is stale, the callback may have died
        if buf.is_stale():
            self._stale_count += 1
            if self._stale_count > TONER_STALE_RESTART_THRESHOLD:
                self._stale_count = 0
                self._restart_stream()
                return result
        else:
            self._stale_count = 0

        audio = buf.read()
        if audio is None:
            return result

        # The reading before this window: analyze_buffer() moves
        # _last_fundamental to this window's own, so a note change can only
        # be seen against a value read here, first.
        prev_fundamental = self._last_fundamental
        result = self.analyze_buffer(audio)

        # --- Multi-frame averaging for descriptor stability ---
        # Smooth harmonic data across recent frames before recomputing
        # descriptors.  result.harmonics stays per-frame for spectrum
        # display and captures; descriptors use the averaged data.
        # analyze_buffer() remains stateless for tests.
        if result.harmonics and result.fundamental_freq > 0:
            # Clear history on note change (>1 semitone)
            if (prev_fundamental > 0 and
                    abs(1200.0 * math.log2(
                        result.fundamental_freq / prev_fundamental)) > 100):
                self._harmonic_history.clear()
            frame_data = {}
            for h in result.harmonics:
                frame_data[h.harmonic_number] = (
                    h.magnitude_db, h.cents_deviation,
                    h.expected_freq, h.actual_freq)
            self._harmonic_history.append(frame_data)
            if len(self._harmonic_history) > 1:
                avg_harmonics = self._averaged_harmonics(result.fundamental_freq)
                result.descriptors = self._compute_descriptors(
                    avg_harmonics, result.fundamental_freq)

        return result

    def _restart_stream(self):
        """Restart the audio stream (recover from dead callback)."""
        if self._stream is not None:
            try:
                self._stream.stop()
                self._stream.close()
            except Exception:
                pass

        self._ring_buffer = AudioRingBuffer(BUFFER_SIZE)
        self._window = np.hanning(FFT_SIZE).astype(np.float32)

        try:
            self._stream = sd.InputStream(
                samplerate=SAMPLE_RATE,
                channels=1,
                dtype='float32',
                blocksize=1024,
                device=self._last_device,
                callback=self._audio_callback,
            )
            self._stream.start()
            self.last_error = None
        except Exception as e:
            self._running = False
            self.last_error = f"Audio stream lost: {e}"

    def analyze_buffer(self, audio):
        """Analyze a raw audio buffer. Used by analyze() and tests."""
        result = TonerResult()

        if len(audio) < FFT_SIZE:
            return result

        # RMS signal level
        rms = float(np.sqrt(np.mean(audio[-FFT_SIZE:] ** 2)))
        result.signal_level = min(1.0, rms * RMS_DISPLAY_SCALE)
        result.level_dbfs = level_dbfs(rms)

        # Sensitivity threshold
        sensitivity_scale = 1.0 + (100 - self._sensitivity) * TONER_SENSITIVITY_FACTOR
        min_rms = RMS_MIN_BASE * sensitivity_scale
        if rms < min_rms:
            return result

        frame = audio[-FFT_SIZE:]

        if self._window is None or len(self._window) != FFT_SIZE:
            self._window = np.hanning(FFT_SIZE).astype(np.float32)

        windowed = frame * self._window
        spectrum = np.fft.rfft(windowed)
        mags = np.abs(spectrum)

        bin_freq = SAMPLE_RATE / FFT_SIZE  # ~2.69 Hz

        # --- Build spectrum for display ---
        max_bin = min(len(mags), int(SPECTRUM_MAX_HZ / bin_freq) + 1)
        spec_mags = mags[:max_bin]
        ref_mag = np.max(spec_mags) if np.max(spec_mags) > 0 else 1.0
        spectrum_db = 20.0 * np.log10(spec_mags / ref_mag + 1e-10)
        spectrum_db = np.clip(spectrum_db, -80.0, 0.0)
        result.spectrum_db = spectrum_db
        result.spectrum_freqs = np.arange(max_bin) * bin_freq

        # --- Detect fundamental ---
        f0 = self._detect_fundamental(mags, bin_freq)
        if f0 <= 0:
            return result

        result.fundamental_freq = f0

        # --- Spectral quality check (first 30 frames with audio) ---
        # If low frequencies (<300 Hz) are consistently much weaker than
        # mid frequencies (500-2000 Hz), the mic probably has low-freq rolloff.
        if not self._mic_quality_warned and self._spectral_check_frames < 30:
            self._spectral_check_frames += 1
            low_bin = int(300 / bin_freq)
            mid_lo = int(500 / bin_freq)
            mid_hi = int(2000 / bin_freq)
            if low_bin > 0 and mid_hi < len(mags):
                low_energy = float(np.mean(mags[1:low_bin]))
                mid_energy = float(np.mean(mags[mid_lo:mid_hi]))
                if mid_energy > 0 and low_energy < mid_energy * LOW_FREQ_WEAKNESS_RATIO:
                    self._low_energy_frames += 1

        # Map to note name and cents
        note_name, cents = self._freq_to_note(f0)
        result.fundamental_note = note_name
        result.fundamental_cents = cents

        # --- Extract harmonics ---
        harmonics = self._extract_harmonics(mags, bin_freq, f0)
        result.harmonics = harmonics

        # Build bar data
        result.harmonic_bars = []
        for h in harmonics:
            result.harmonic_bars.append((h.expected_freq, h.magnitude_db))

        # --- Spectral centroid of harmonic series ---
        # Amplitude-weighted center frequency: sum(f * A) / sum(A)
        if harmonics:
            linear_amps = [10.0 ** (h.magnitude_db / 20.0) for h in harmonics]
            freq_sum = sum(h.actual_freq * a for h, a in zip(harmonics, linear_amps))
            amp_sum = sum(linear_amps)
            result.spectral_centroid = freq_sum / amp_sum if amp_sum > 0 else 0.0

        # --- Compute descriptors ---
        result.descriptors = self._compute_descriptors(harmonics, f0)

        return result

    def _detect_fundamental(self, mags, bin_freq):
        """The fundamental of this window in Hz, 0.0 for none.

        Two steps: `_fundamental_candidate` picks the window's own candidate
        (the strongest peak, or the lowest sub-harmonic of it whose own
        harmonic series verifies it) and `_settle_octave` weighs an octave
        jump against the previous window's reading. The number returned is
        always a measurement of THIS window (the Hann closed form at the
        chosen peak), never one carried over from an earlier window.
        """
        candidate_bin, verified = self._fundamental_candidate(mags, bin_freq)
        if candidate_bin <= 0:
            return 0.0
        new_freq = hann_peak_freq(mags, candidate_bin, bin_freq)
        new_freq = self._settle_octave(new_freq, candidate_bin, verified, mags, bin_freq)
        self._last_fundamental = new_freq
        return new_freq

    def _fundamental_candidate(self, mags, bin_freq):
        """This window's own candidate for the fundamental: (bin, verified).

        1. Find the strongest spectral peak in the valid range
        2. Check if sub-harmonics (f/2, f/3, f/4, f/5) could be the real
           fundamental by verifying they have their OWN harmonic series
        3. A sub-harmonic is only accepted if multiple of its harmonics
           also have peaks — not just the sub-harmonic alone
        4. Pick the lowest verified sub-harmonic (deepest fundamental)

        `verified` is True when a sub-harmonic passed that check; (0, False)
        when the window has no peak to read.
        """
        min_bin = max(1, int(self._min_fundamental_hz / bin_freq))
        max_bin = min(len(mags) - 2, int(MAX_FUNDAMENTAL_HZ / bin_freq))

        if max_bin <= min_bin:
            return 0, False

        # Find the strongest peak in the fundamental range
        search_range = mags[min_bin:max_bin + 1]
        strongest_bin = min_bin + int(np.argmax(search_range))
        strongest_mag = float(mags[strongest_bin])

        if strongest_mag <= 0:
            return 0, False

        # Noise floor for peak detection
        noise_floor = float(np.median(mags[min_bin:max_bin])) if max_bin > min_bin else 0.0

        # Check sub-harmonics: could the strongest peak be harmonic 2-5
        # of a lower fundamental? This catches sax low register where
        # harmonics 3-5 are often stronger than the fundamental.
        # Check all divisors and pick the lowest verified sub-harmonic.
        best_candidate = None
        candidate_bin = strongest_bin
        for divisor in [2, 3, 4, 5]:
            sub_bin = int(round(strongest_bin / divisor))
            if sub_bin < min_bin:
                continue

            # Find peak near sub-harmonic position (wider window for
            # higher divisors where rounding error grows)
            spread = 2 + (divisor // 3)  # 2 for /2,/3; 3 for /4,/5
            lo = max(1, sub_bin - spread)
            hi = min(len(mags) - 2, sub_bin + spread)
            local_peak = lo + int(np.argmax(mags[lo:hi + 1]))
            # The search window can reach below the floor; a "fundamental"
            # under MIN_FUNDAMENTAL_HZ is not one.
            if local_peak < min_bin:
                continue
            local_mag = float(mags[local_peak])

            # Sub-harmonic must be above noise floor. For higher divisors
            # the fundamental can be very weak, so relax slightly.
            noise_thresh = noise_floor * (SUBHARM_NOISE_MULT_STRICT if divisor <= 3 else SUBHARM_NOISE_MULT_RELAXED)
            if local_mag < noise_thresh:
                continue
            if local_mag < strongest_mag * 10 ** (SUBHARM_MIN_REL_DB / 20.0):
                continue                    # leakage or a noise bump, not a fundamental (SUBHARM_MIN_REL_DB)
            left_mag = float(mags[max(0, local_peak - 4)])
            right_mag = float(mags[min(len(mags) - 1, local_peak + 4)])
            prominence = SUBHARM_PROMINENCE_STRICT if divisor <= 3 else SUBHARM_PROMINENCE_RELAXED
            if not (local_mag > left_mag * prominence
                    and local_mag > right_mag * prominence):
                continue

            # Verify harmonic series: check that multiples of the
            # sub-harmonic also have peaks. For higher divisors, check
            # more multiples and require more matches.
            #
            # Only multiples coprime to the divisor count. The others land
            # on the strongest peak (mult == divisor) or on its own harmonic
            # series (/2 x4 is the strongest's H2; /4 x2 and x6 are the /2
            # candidate's H1 and H3), which are there whether or not the
            # candidate is real — counting them let any noise bump at half
            # a note pass as its fundamental. The candidate's own peak was
            # already checked above, so the requirement drops by one.
            harmonics_found = 0
            check_mults = [2, 3, 4] if divisor <= 3 else [2, 3, 4, 5, 6]
            for mult in check_mults:
                if math.gcd(mult, divisor) != 1:
                    continue
                h_bin = int(round(local_peak * mult))
                if h_bin >= len(mags) - 1:
                    continue
                h_lo = max(1, h_bin - 3)
                h_hi = min(len(mags) - 2, h_bin + 3)
                h_peak_mag = float(np.max(mags[h_lo:h_hi + 1]))
                if h_peak_mag > noise_floor * HARMONIC_VERIFY_NOISE_MULT:
                    harmonics_found += 1

            required = (HARMONIC_MATCHES_LOW if divisor <= 3 else HARMONIC_MATCHES_HIGH) - 1
            if harmonics_found >= required:
                # Prefer the lowest sub-harmonic (deepest fundamental)
                if best_candidate is None or local_peak < best_candidate:
                    best_candidate = local_peak

        if best_candidate is not None:
            return best_candidate, True
        return candidate_bin, False

    def _settle_octave(self, new_freq, candidate_bin, verified, mags, bin_freq):
        """Weigh an octave jump against the previous window's reading.

        A reading an octave from the previous one (within 10 % of 2x or 0.5x)
        whose peak is not clearly the stronger (OCTAVE_HYSTERESIS_FACTOR) is
        held at the previous octave, so a marginal harmonic cannot flicker a
        note between octaves. The hold is a fresh measurement of THIS window
        at the previous octave's peak, never the previous number, and it
        cannot outlive the evidence: a reading that keeps coming back wins
        after OCTAVE_LATCH_WINDOWS windows in a row, whether or not it
        verified its own harmonic series (letting a verified candidate win at
        once was measured and rejected: under noise a bump at half the note
        verifies for a window or two and the reading followed it, 23 cents off
        the averaged note). Until 2026-11-11 the hold returned the previous
        number and never ended: a note starting from silence with its second
        harmonic the louder read an octave high for its whole length, at a
        frequency frozen from a partly filled window. `verified` is kept in
        the signature for the record and for tests.
        """
        prev = self._last_fundamental
        if prev <= 0 or new_freq <= 0:
            self._octave_pending = 0
            return new_freq
        ratio = new_freq / prev
        if 0.45 < ratio < 0.55:
            direction = -1
        elif 1.8 < ratio < 2.2:
            direction = 1
        else:
            self._octave_pending = 0
            return new_freq
        # The previous octave's peak in this window (the previous reading's bin, or a
        # neighbour: the Hann estimate sits between bins)
        prev_bin = int(round(prev / bin_freq))
        lo = max(1, prev_bin - 2)
        hi = min(len(mags) - 2, prev_bin + 2)
        if hi < lo:
            self._octave_pending = 0
            return new_freq
        prev_peak = lo + int(np.argmax(mags[lo:hi + 1]))
        if float(mags[candidate_bin]) >= float(mags[prev_peak]) * OCTAVE_HYSTERESIS_FACTOR:
            self._octave_pending = 0          # clearly the stronger peak: the jump is real
            return new_freq
        pend = self._octave_pending
        count = pend[1] + 1 if pend and pend[0] == direction else 1
        if count >= self._latch_windows:
            self._octave_pending = 0          # held long enough: the window's own reading wins
            return new_freq
        self._octave_pending = (direction, count)
        return hann_peak_freq(mags, prev_peak, bin_freq)   # held: this window, at the previous octave

    def _freq_to_note(self, freq):
        """Convert frequency to note name and cents deviation."""
        if freq <= 0:
            return "", 0.0

        # Semitones from A4
        semitones_from_a4 = 12.0 * math.log2(freq / self._reference_pitch)
        nearest_semitone = round(semitones_from_a4)
        cents = (semitones_from_a4 - nearest_semitone) * 100.0

        # Map to note name + octave
        midi_note = int(nearest_semitone + 69)  # A4 = MIDI 69
        pc = midi_note % 12  # 0=C, 1=C#, ...
        octave = midi_note // 12 - 1
        note_name = f"{PITCH_CLASSES[pc]}{octave}"

        return note_name, cents

    def _extract_harmonics(self, mags, bin_freq, f0):
        """Extract harmonic information relative to fundamental."""
        harmonics = []
        fundamental_mag = 0.0

        for n in range(1, MAX_HARMONICS + 1):
            expected_freq = f0 * n
            if expected_freq > SPECTRUM_MAX_HZ:
                break

            expected_bin = expected_freq / bin_freq
            center_bin = int(round(expected_bin))

            if center_bin < 1 or center_bin >= len(mags) - 1:
                continue

            # Search +/- 3 bins for the actual peak
            search_lo = max(1, center_bin - 3)
            search_hi = min(len(mags) - 2, center_bin + 3)
            local_peak_bin = search_lo + int(np.argmax(mags[search_lo:search_hi + 1]))
            peak_mag = float(mags[local_peak_bin])

            # Amplitude: parabolic interpolation on the linear magnitudes.
            # Deliberately unchanged when the frequency read moved to the
            # Hann estimator (2026-10-02), so harmonics_db stays comparable
            # with every capture already stored.
            if local_peak_bin > 0 and local_peak_bin < len(mags) - 1:
                alpha = float(mags[local_peak_bin - 1])
                beta = float(mags[local_peak_bin])
                gamma = float(mags[local_peak_bin + 1])
                denom = alpha - 2 * beta + gamma
                if abs(denom) > 1e-10 and beta > 0:
                    p = 0.5 * (alpha - gamma) / denom
                    corrected = beta - 0.25 * (alpha - gamma) * p
                    if corrected > 0:
                        peak_mag = corrected
            actual_freq = hann_peak_freq(mags, local_peak_bin, bin_freq)

            # dB relative to fundamental (set after first pass)
            if n == 1:
                fundamental_mag = peak_mag
                mag_db = 0.0
            else:
                if fundamental_mag > 0:
                    mag_db = 20.0 * math.log10(peak_mag / fundamental_mag + 1e-10)
                else:
                    mag_db = -80.0

            # Skip harmonics buried in the noise floor
            if n > 1 and mag_db < HARMONIC_NOISE_FLOOR_DB:
                continue

            # Cents deviation from ideal harmonic position
            if actual_freq > 0 and expected_freq > 0:
                cents_dev = 1200.0 * math.log2(actual_freq / expected_freq)
                cents_dev = max(-HARMONIC_CENTS_CLAMP, min(HARMONIC_CENTS_CLAMP, cents_dev))
            else:
                cents_dev = 0.0

            harmonics.append(HarmonicInfo(
                harmonic_number=n,
                expected_freq=expected_freq,
                actual_freq=actual_freq,
                magnitude_db=mag_db,
                cents_deviation=cents_dev,
            ))

        return harmonics

    def _averaged_harmonics(self, f0):
        """Average harmonic data across recent frames for descriptor stability.

        Returns a list of HarmonicInfo with averaged dB and cents values.
        Uses current-frame frequencies (expected/actual) since those don't
        benefit from averaging — only amplitude and deviation do.
        """
        if not self._harmonic_history:
            return []

        # Collect all harmonic numbers seen across frames
        all_nums = set()
        for frame in self._harmonic_history:
            all_nums.update(frame.keys())

        averaged = []
        latest = self._harmonic_history[-1]
        for n in sorted(all_nums):
            db_vals = []
            cents_vals = []
            for frame in self._harmonic_history:
                if n in frame:
                    db_vals.append(frame[n][0])
                    cents_vals.append(frame[n][1])
            if not db_vals:
                continue
            avg_db = sum(db_vals) / len(db_vals)
            avg_cents = sum(cents_vals) / len(cents_vals)
            # Use latest frame's frequency data
            if n in latest:
                exp_freq, act_freq = latest[n][2], latest[n][3]
            else:
                exp_freq, act_freq = f0 * n, f0 * n
            averaged.append(HarmonicInfo(n, exp_freq, act_freq,
                                         avg_db, avg_cents))
        return averaged

    def _compute_descriptors(self, harmonics, f0=440.0):
        """Compute tone quality descriptors from harmonic data.

        Richness: spectral flatness (geometric/arithmetic mean ratio).
        Warmth: H2 (octave harmonic) strength relative to fundamental.
        """
        if not harmonics:
            return {'richness': 0.0, 'warmth': 0.0,
                    'even_odd': 0.0, 'rolloff_shape': 0.0,
                    'low_harmonic_data': False}

        # --- Richness: spectral flatness of significant harmonics ---
        # Rescaled for sax-vs-sax comparison: raw flatness*coverage ranges
        # from ~0.50 (thin/uneven harmonics) to ~0.95 (very even spread).
        # The gauge maps 0.50-0.95 to 0-100%, giving useful range between
        # saxophones rather than pegging near 100% for all of them.
        sig_threshold_db = RICHNESS_SIG_THRESHOLD_DB
        upper_harmonics = [h for h in harmonics if h.harmonic_number > 1]
        significant = [h for h in upper_harmonics
                       if h.magnitude_db > sig_threshold_db]
        max_possible = max(1, len(upper_harmonics))

        if len(significant) >= 2:
            linear_mags = [10.0 ** (h.magnitude_db / 20.0) for h in significant]
            log_sum = sum(math.log(m + 1e-10) for m in linear_mags)
            geo_mean = math.exp(log_sum / len(linear_mags))
            arith_mean = sum(linear_mags) / len(linear_mags)
            flatness = geo_mean / arith_mean if arith_mean > 0 else 0.0
            coverage = len(significant) / max_possible
            raw_richness = flatness * coverage
            # Rescale raw range to 0.0-1.0 (sax-specific range)
            richness = max(0.0, min(1.0, (raw_richness - RICHNESS_RAW_MIN) / RICHNESS_RAW_RANGE))
        elif len(significant) == 1:
            richness = 0.05
        else:
            richness = 0.0

        # --- Low harmonic data flag ---
        h_by_num = {h.harmonic_number: h.magnitude_db for h in harmonics}
        harmonic_available = sum(1 for h in range(2, 7) if h in h_by_num)
        low_harmonic_data = harmonic_available < 3

        # --- Warmth: H2 (octave harmonic) strength ---
        # H2 is the octave harmonic. Strong H2 = round, warm quality.
        # BA tenor H2 = -1.0 dB (warmest), Selmer Supreme = -10.9 dB (thinnest).
        h2_db = h_by_num.get(2, -30.0)
        warmth = max(0.0, min(1.0,
            (h2_db - WARMTH_DB_FLOOR) / WARMTH_DB_RANGE))

        # --- Even/Odd Ratio ---
        # Ratio of even harmonic energy to odd harmonic energy (H2+ only).
        # Even harmonics (H2,H4,H6...) produce round/warm quality;
        # odd harmonics (H3,H5,H7...) produce edgier/hollower quality.
        # Conical bore sax produces both, but the ratio varies by horn.
        # Scaled: 0.8 → 0%, 1.8 → 100%  (observed range from 47 presets).
        all_lin = {h.harmonic_number: 10.0 ** (h.magnitude_db / 20.0) for h in harmonics}
        even_sum = sum(all_lin.get(n, 0) for n in range(2, 22, 2))
        odd_sum = sum(all_lin.get(n, 0) for n in range(3, 22, 2))
        if odd_sum > 0:
            raw_eo = even_sum / odd_sum
            even_odd = max(0.0, min(1.0, (raw_eo - 0.8) / 1.0))
        else:
            even_odd = 0.0

        # --- Rolloff Shape (nonlinearity) ---
        # How smoothly harmonics roll off vs having bumps/peaks.
        # Linear regression of H2-Hmax dB values, then average residual.
        # Low = smooth rolloff. High = spectral peaks that stick out.
        # May correspond to "presence" or "projection."
        # Per-note raw range: 1.0-5.0.  Maps 1.0-5.0 → 0-100%.
        upper_db = [(h.harmonic_number, h.magnitude_db)
                    for h in harmonics if h.harmonic_number >= 2]
        if len(upper_db) >= 4:
            x_vals = [n for n, _ in upper_db]
            y_vals = [db for _, db in upper_db]
            x_mean = sum(x_vals) / len(x_vals)
            y_mean = sum(y_vals) / len(y_vals)
            denom = sum((x - x_mean) ** 2 for x in x_vals)
            if denom > 0:
                slope = sum((x - x_mean) * (y - y_mean)
                           for x, y in zip(x_vals, y_vals)) / denom
                predicted = [y_mean + slope * (x - x_mean) for x in x_vals]
                residuals = [abs(y - p) for y, p in zip(y_vals, predicted)]
                raw_nonlin = sum(residuals) / len(residuals)
                rolloff_shape = max(0.0, min(1.0, (raw_nonlin - 1.0) / 4.0))
            else:
                rolloff_shape = 0.0
        else:
            rolloff_shape = 0.0

        return {
            'richness': richness,
            'warmth': warmth,
            'even_odd': even_odd,
            'rolloff_shape': rolloff_shape,
            'low_harmonic_data': low_harmonic_data,
        }


# ============================================
# TONE PRESETS — capture, storage, comparison
# ============================================

# Minimum unique notes to consider a preset "complete"
MIN_PRESET_NOTES = 8

# Attack transient skip — until 2026-11-10 applied to every capture mode: the
# first three frames of a note were dropped (saxophone attacks are 40-120 ms
# of non-harmonic energy; Saldanha & Corso 1964, Caetano et al., PMC 6166322),
# but the release was kept. Superseded by `whole_window`: a frame is kept only
# when its whole analysis window lies inside the note, which drops the onset
# AND the release. Kept for the record; nothing reads it.
ATTACK_SKIP_FRAMES = 3    # ~100ms at 30fps

# Capture timing
CAPTURE_DELAY_S = 1.0     # Seconds settle for calibration mode

# Free mode: shorter stability requirement, no fixed recording period
FREE_STABLE_FRAMES = 15   # ~0.5s at 30fps to consider a note "stable"
FREE_MIN_FRAMES = 10      # Minimum frames to keep a micro-capture

# File import: analysis hop size
FILE_HOP_SAMPLES = 1024   # Advance this many samples between analyses

SAX_TYPES = ["Bass", "Baritone", "Tenor", "C Melody",
             "Alto", "F Mezzo", "Soprano", "Sopranino"]

# Benade spectral envelope break frequencies (Hz).
# Below f_b, harmonics rise ~3 dB/oct. Above, they fall ~18 dB/oct.
# The break frequency marks the acoustic boundary between "lower" and
# "upper" harmonics for spectral analysis.
# Tenor (618) and Alto (837) measured by Benade/Wolfe (JASA 1988, UNSW).
# Others estimated from bore length scaling.
BREAK_FREQUENCIES = {
    "Sopranino": 1550,
    "Soprano": 1300,
    "F Mezzo": 1000,
    "Alto": 837,
    "C Melody": 725,
    "Tenor": 618,
    "Baritone": 450,
    "Bass": 350,
}
DEFAULT_BREAK_FREQ = 750  # Fallback (between alto and tenor)

# Transposition: sax type → semitones UP from concert to written pitch.
# Must include octave displacement for correct note names.
# Soprano in Bb: concert Bb3 = written C4 → shift = +2
# Alto in Eb: concert Eb3 = written C4 → shift = +9
# Tenor in Bb: concert Bb2 = written C4 → shift = +14 (octave + major 2nd)
# Baritone in Eb: concert Eb2 = written C4 → shift = +21 (octave + major 6th)
SAX_TRANSPOSITIONS = {
    "Sopranino": -3,   # Eb (sounds minor 3rd ABOVE written)
    "Soprano": 2,      # Bb (sounds major 2nd below)
    "F Mezzo": 7,      # F (sounds perfect 5th below)
    "Alto": 9,         # Eb (sounds major 6th below)
    "C Melody": 12,    # C (concert pitch class, sounds an octave below written)
    "Tenor": 14,       # Bb (sounds major 9th below)
    "Baritone": 21,    # Eb (sounds major 13th below)
    "Bass": 26,        # Bb (sounds 2 octaves + major 2nd below)
}


def transpose_note(concert_note, sax_type):
    """Transpose a concert pitch note name to written pitch for a given sax type.

    Pure function — no UI dependency. Returns the original note if sax_type
    is unknown or has no transposition.
    """
    if not concert_note:
        return concert_note
    shift = SAX_TRANSPOSITIONS.get(sax_type, 0)
    if shift == 0:
        return concert_note
    return _shift_note(concert_note, shift)


PLAYER_SPELLING = {"A#": "Bb", "D#": "Eb"}     # the rest (C#, F#, G#) a player writes as sharps


def player_note_name(note_name):
    """A note name as a saxophone player writes it: Bb and Eb for A# and D#, the other
    sharps as they are (Matt, 2026-11-10). For display only: stored names, the pitch
    tables and the parsers keep this app's sharps-only spelling."""
    if not note_name or len(note_name) < 2:
        return note_name
    pc, octave = note_name[:2], note_name[2:]
    if pc in PLAYER_SPELLING:
        return PLAYER_SPELLING[pc] + octave
    return note_name


def reverse_transpose_note(written_note, sax_type):
    """Transpose a written pitch note name back to concert pitch.

    Pure function — inverse of transpose_note().
    """
    if not written_note:
        return written_note
    shift = SAX_TRANSPOSITIONS.get(sax_type, 0)
    if shift == 0:
        return written_note
    return _shift_note(written_note, -shift)


def note_to_freq(note_name, reference_pitch=440.0):
    """Convert a note name like 'C#4' to its frequency in Hz."""
    if not note_name:
        return 0.0
    if '#' in note_name:
        pc_name = note_name[:-1]
    else:
        pc_name = note_name[:-1]
    try:
        octave = int(note_name[-1])
        pc_idx = PITCH_CLASSES.index(pc_name)
    except (ValueError, IndexError):
        return 0.0
    midi = (octave + 1) * 12 + pc_idx
    return reference_pitch * 2 ** ((midi - 69) / 12)


def note_name_to_midi(note_name):
    """Convert a note name like 'C#4' to its MIDI number, or None."""
    if not note_name:
        return None
    pc_name = note_name[:-1]
    try:
        octave = int(note_name[-1])
        pc_idx = PITCH_CLASSES.index(pc_name)
    except (ValueError, IndexError):
        return None
    return (octave + 1) * 12 + pc_idx


# Expected concert pitch MIDI ranges per sax type — NORMAL RANGE ONLY,
# no altissimo. Altissimo notes are harmonic partials of lower fingerings,
# not closed-tube fundamentals, so their harmonic structure isn't useful
# for tone analysis. The lower bound is low Bb (universal) extended to
# low A on bari (common spec) and alto (rare). Captures outside these
# ranges are dropped from compute_fingerprint as detection artifacts.
SAX_NOTE_RANGES = {
    "Sopranino": (61, 93),   # Db4 – A6  concert  (low Bb – high F#6 written)
    "Soprano":   (56, 88),   # Ab3 – E6  concert  (low Bb – high F#6 written)
    "F Mezzo":   (51, 83),   # Eb3 – B5  concert  (low Bb – high F#6 written)
    "Alto":      (48, 81),   # C3  – A5  concert  (low A  – high F#6 written)
    "C Melody":  (46, 78),   # Bb2 – F#5 concert  (low Bb – high F#5 written)
    "Tenor":     (44, 76),   # Ab2 – E5  concert  (low Bb – high F#5 written)
    "Baritone":  (36, 69),   # C2  – A4  concert  (low A  – high F#5 written)
    "Bass":      (32, 64),   # Ab1 – E4  concert  (low Bb – high F#5 written)
}


def min_fundamental_hz_for(sax_type):
    """The detector's floor for a horn type: MIN_FUNDAMENTAL_HZ_BASS for Bass, MIN_FUNDAMENTAL_HZ
    for every other type and for none. The engine reads it in set_sax_type; the guided run's
    note list and its "low notes skipped" count use it too."""
    return MIN_FUNDAMENTAL_HZ_BASS if sax_type == "Bass" else MIN_FUNDAMENTAL_HZ


def find_out_of_range_notes(per_note_keys, sax_type):
    """Return note names that fall outside expected range for sax_type."""
    if sax_type not in SAX_NOTE_RANGES:
        return []
    low, high = SAX_NOTE_RANGES[sax_type]
    out = []
    for note in per_note_keys:
        midi = note_name_to_midi(note)
        if midi is not None and (midi < low or midi > high):
            out.append(note)
    return out


def _shift_note(note_name, semitones):
    """Shift a note name by the given number of semitones.

    Internal helper for transpose_note / reverse_transpose_note.
    """
    if not note_name or len(note_name) < 2 or not note_name[-1].isdigit():
        return note_name
    if '#' in note_name:
        pc_name = note_name[:-1]
    else:
        pc_name = note_name[:-1]
    try:
        octave = int(note_name[-1])
        pc_idx = PITCH_CLASSES.index(pc_name)
    except (ValueError, IndexError):
        return note_name
    new_pc = (pc_idx + semitones) % 12
    new_octave = octave + ((pc_idx + semitones) // 12)
    return f"{PITCH_CLASSES[new_pc]}{new_octave}"



def descriptors_from_harmonics(harmonics_db, f0, sax_type="Tenor",
                               harmonic_cents=None):
    """Compute descriptors from raw harmonic dB data using current formulas.

    This is the canonical way to interpret stored harmonic measurements.
    Captures store only the raw data (harmonics_db + fundamental_freq +
    harmonic_cents); descriptors are always computed on the fly so formula
    improvements apply retroactively to all historical data.

    Args:
        harmonics_db: list of dB values relative to fundamental (index 0 = H1 = 0dB)
        f0: fundamental frequency in Hz
        sax_type: saxophone type string (reserved for future use)
        harmonic_cents: optional list of cents deviations from ideal position

    Returns:
        dict with richness, warmth (0.0-1.0) and low_harmonic_data flag
    """
    if not harmonics_db or f0 <= 0:
        return {'richness': 0.0, 'warmth': 0.0,
                'even_odd': 0.0, 'rolloff_shape': 0.0,
                'low_harmonic_data': False}
    # Lightweight engine instance for _compute_descriptors
    engine = TonerEngine.__new__(TonerEngine)
    engine._break_freq = BREAK_FREQUENCIES.get(sax_type, DEFAULT_BREAK_FREQ)
    harmonics = []
    for i, db in enumerate(harmonics_db):
        cents = harmonic_cents[i] if harmonic_cents and i < len(harmonic_cents) else 0.0
        harmonics.append(HarmonicInfo(i + 1, f0 * (i + 1), f0 * (i + 1), db, cents))
    return engine._compute_descriptors(harmonics, f0=f0)


def whole_window(times, first_t, last_t):
    """Which frames of a held note have their whole analysis window inside it.

    A frame at audio time `t` reads the last WINDOW_S of sound, so its window
    holds the note's onset when t < first_t + WINDOW_S and its release (or the
    next note) when t > last_t - WINDOW_S. Only the frames between are averaged
    into a capture. Since 2026-11-10; until then the live modes skipped three frames of attack and
    kept the release, and the file analyzer did the same. One bool per time.
    """
    return [first_t + WINDOW_S <= t <= last_t - WINDOW_S for t in times]


def frames_frequency(freqs):
    """The frequency of a capture from its frames' readings: their median.

    One wild frame (a window that read an octave or a fifth of the note) moved
    a mean by tens of cents; the median of a held note's frames does not move.
    Readings of 0 (no pitch) are left out; 0.0 with nothing to read. The one
    place a capture's frequency is taken from frames: the file path and both
    live modes call it.
    """
    vals = sorted(f for f in freqs if f and f > 0)
    if not vals:
        return 0.0
    mid = len(vals) // 2
    if len(vals) % 2:
        return float(vals[mid])
    return (vals[mid - 1] + vals[mid]) / 2.0


def average_captures(captures):
    """Average a list of per-frame capture dicts into one summary.

    Each capture dict must have 'harmonics_db' (list of dB values).
    May also have 'harmonic_cents' (list of cents deviations).
    Descriptors, if present, are ignored — they are always recomputed
    from harmonics_db by the caller.

    Returns dict with 'harmonics_db', 'fundamental_freq', and
    'harmonic_cents' (if any input had cents data).
    """
    if not captures:
        return None

    # Average harmonic dB values
    max_len = max(len(c.get('harmonics_db', [])) for c in captures)
    avg_db = [0.0] * max_len
    counts = [0] * max_len
    for c in captures:
        for i, db in enumerate(c.get('harmonics_db', [])):
            avg_db[i] += db
            counts[i] += 1
    for i in range(max_len):
        if counts[i] > 0:
            avg_db[i] /= counts[i]

    # Average harmonic cents deviations (if available)
    has_cents = any(c.get('harmonic_cents') for c in captures)
    avg_cents = []
    if has_cents:
        max_cents_len = max((len(c.get('harmonic_cents', [])) for c in captures), default=0)
        avg_cents = [0.0] * max_cents_len
        cents_counts = [0] * max_cents_len
        for c in captures:
            for i, cents in enumerate(c.get('harmonic_cents', [])):
                avg_cents[i] += cents
                cents_counts[i] += 1
        for i in range(max_cents_len):
            if cents_counts[i] > 0:
                avg_cents[i] /= cents_counts[i]

    # Average fundamental frequency if available
    freqs = [c.get('fundamental_freq', c.get('freq', 0)) for c in captures]
    freqs = [f for f in freqs if f > 0]
    avg_freq = sum(freqs) / len(freqs) if freqs else 0.0

    result = {
        'harmonics_db': avg_db,
        'fundamental_freq': avg_freq,
    }
    if avg_cents:
        result['harmonic_cents'] = avg_cents
    return result


def compute_rolloff_rate(harmonics_db):
    """Return the average dB drop per harmonic from H2 to the highest available.

    A low value (1.0–2.0) indicates a good close-mic setup.  A high value
    (3.0+) suggests the mic or room is suppressing upper harmonics.
    Returns None if fewer than 8 harmonics are present.
    """
    if not harmonics_db or len(harmonics_db) < 8:
        return None
    last_idx = min(11, len(harmonics_db) - 1)  # H12 = index 11
    span = last_idx - 1  # number of steps from H2 (index 1) to last
    if span <= 0:
        return None
    return abs(harmonics_db[last_idx] - harmonics_db[1]) / span


A4_HZ = 440.0


def midi_to_hz(midi, reference_hz=A4_HZ):
    """The equal-tempered frequency of a MIDI number at this A."""
    return reference_hz * 2 ** ((midi - 69) / 12)


def cents_from_equal_temperament(f0_hz, concert_midi, reference_hz=A4_HZ):
    """How far a fundamental lies from its note's equal-tempered pitch, in cents."""
    return 1200.0 * math.log2(f0_hz / midi_to_hz(concert_midi, reference_hz))


OFF_NOTE_CENTS = 50.0
"""How far a take's pitch may lie from its labelled note and still be that note: half a
semitone, beyond which it is nearer another note. The line is clean in practice: in Matt's
library (8,114 captures, 2026-11-10) the furthest kept take is 49.7 cents off and the nearest
left-out one 112 cents; the 551 left out are six presets from 2026-03-23/25 whose labels sit
two transpositions below the sounding pitch (an early storage mistake), plus detector slips."""


def corrected_label(concert_midi, f0_hz, sax_type, reference_hz=A4_HZ):
    """The note a take with the March 2026 label really is, or None.

    Six presets captured on 2026-03-23/25 (the Toner's first weeks) stored every
    `note` two transpositions below the sounding pitch: 28 semitones on a tenor, 18 on
    an alto, 4 on a soprano. Matt (2026-11-10): "Correct for sure." The rule applies
    only when the label is off by exactly 2T, within OFF_NOTE_CENTS, AND the corrected
    note lies in the horn's range; nothing else is ever re-labelled. A take an octave
    above that again is the detector's own slip on the lowest asked notes (its pitch
    is not the asked note either) and stays out. Read-side only. Lived in intonation.py
    until 2026-11-11; here so the fingerprint applies the same rule (Matt: "Yes, apply
    it"), through corrected_capture, the one place that applies it to a capture."""
    shift = 2 * SAX_TRANSPOSITIONS.get(sax_type, 0)
    if shift == 0:
        return None
    candidate = concert_midi + shift
    lo, hi = SAX_NOTE_RANGES.get(sax_type, (0, 127))
    if not lo <= candidate <= hi:
        return None
    if abs(cents_from_equal_temperament(f0_hz, candidate, reference_hz)) > OFF_NOTE_CENTS:
        return None
    return candidate


def corrected_capture(cap, sax_type, reference_hz=A4_HZ):
    """The capture under the note it really is, and whether that differs from its label.

    `cap` itself, unchanged, when its label is within OFF_NOTE_CENTS of its pitch, when
    it has no readable note or fundamental, or when no correction applies; else a copy
    with `note` moved by corrected_label's rule, the one correction there is (the March
    2026 labels, exactly two transpositions low). The chart (intonation.run_from_captures)
    and the fingerprint (compute_fingerprint) both go through here, so the rule is written
    once. Read-side only: the capture on disk is never touched."""
    concert = note_name_to_midi(cap.get("note", ""))
    try:
        f0 = float(cap.get("fundamental_freq") or 0.0)
    except (TypeError, ValueError):
        f0 = 0.0
    if concert is None or f0 <= 0:
        return cap, False
    if abs(cents_from_equal_temperament(f0, concert, reference_hz)) <= OFF_NOTE_CENTS:
        return cap, False
    fixed = corrected_label(concert, f0, sax_type, reference_hz)
    if fixed is None:
        return cap, False
    return dict(cap, note=_shift_note(cap["note"], fixed - concert)), True


def _capture_is_plausible(cap, sax_type):
    """Return True if a capture should be included in fingerprint averaging.

    Drops two classes of detection artifacts:
      1. Notes outside SAX_NOTE_RANGES[sax_type] (no margin for altissimo —
         altissimo is a harmonic partial of a lower fingering, not a true
         closed-tube fundamental).
      2. Captures where any harmonic value exceeds +20 dB above the labeled
         fundamental — physically impossible, a clear sub-octave detection
         error where the real fundamental landed in an upper-harmonic bin.
         Real low-register H2 tops out near +10 dB on alto, so +20 dB
         leaves headroom for the darkest legitimate cases.
    """
    note = cap.get('note', '')
    bounds = SAX_NOTE_RANGES.get(sax_type)
    if bounds is not None:
        midi = note_name_to_midi(note)
        if midi is None or midi < bounds[0] or midi > bounds[1]:
            return False

    h = cap.get('harmonics_db', [])
    # Filter NaN/±inf (json round-trips -Infinity happily, and one -inf
    # poisons every average it touches) and the impossible-positive
    # sentinel. Index 0 included: it's 0.0 by construction today, but this
    # filter is the last line of defense for historical/imported data.
    for v in h:
        if not math.isfinite(v) or v > 20.0:
            return False
    return True


def compute_fingerprint(sessions, sax_type="Tenor"):
    """Compute an aggregate harmonic fingerprint from all sessions in a preset.

    Descriptors are always recomputed from harmonics_db using current
    formulas — stored descriptors (if present) are ignored.  This means
    formula improvements apply retroactively to all historical captures.

    First averages captures within each note, computes descriptors from
    the averaged harmonics, then averages descriptors across notes with
    equal weight per note. This prevents register skew.

    A capture with the March 2026 label (exactly two transpositions below its
    pitch; corrected_capture, the rule the chart uses) is grouped under the note
    it really is (Matt, 2026-11-11: "Yes, apply it"). Then captures whose note is
    outside SAX_NOTE_RANGES[sax_type] OR whose harmonics include a
    physically-impossible value (>+20 dB above the labeled fundamental,
    indicating a sub-octave detection error) are silently dropped before
    averaging. The raw on-disk captures are NOT modified — this is a read-side
    correction and filter.

    Returns dict with:
        'harmonics_db': averaged harmonic dB curve across all notes
        'descriptors': computed descriptor values (equal weight per note)
        'note_count': total unique notes
        'capture_count': total captures kept (after filtering)
        'per_note': dict of note_name -> averaged capture with computed descriptors
        'corrected': captures grouped under a corrected label (kept or not)
    """
    all_captures = []
    per_note = {}
    corrected = 0

    for session in sessions:
        for cap in session.get('captures', []):
            cap, fixed = corrected_capture(cap, sax_type)
            if fixed:
                corrected += 1
            if not _capture_is_plausible(cap, sax_type):
                continue
            note = cap.get('note', '')
            entry = {
                'harmonics_db': cap.get('harmonics_db', []),
                'fundamental_freq': cap.get('fundamental_freq', cap.get('freq', 0)),
            }
            all_captures.append(entry)

            if note not in per_note:
                per_note[note] = []
            per_note[note].append(entry)

    # Average per-note first, then compute descriptors from averaged harmonics
    per_note_avg = {}
    for note, caps in per_note.items():
        avg = average_captures(caps)
        if avg:
            avg['descriptors'] = descriptors_from_harmonics(
                avg['harmonics_db'], avg['fundamental_freq'], sax_type,
                harmonic_cents=avg.get('harmonic_cents'))
        per_note_avg[note] = avg

    # Horn-level descriptors: average the per-note descriptors (equal weight per note)
    desc_keys = ['richness', 'warmth', 'even_odd', 'rolloff_shape']
    if per_note_avg:
        horn_descriptors = {}
        for key in desc_keys:
            values = [pn['descriptors'].get(key, 0.0) for pn in per_note_avg.values()
                      if pn and pn.get('descriptors')]
            horn_descriptors[key] = sum(values) / len(values) if values else 0.0
        # Evenness: how uniform is the tone across the register?
        # Low stdev = even tone, high stdev = character changes by register.
        # Inverted so 100% = perfectly even, 0% = wildly variable.
        # StdDev of richness across notes, capped at 40% (beyond = 0% evenness).
        rich_vals = [pn['descriptors'].get('richness', 0.0)
                     for pn in per_note_avg.values()
                     if pn and pn.get('descriptors')]
        if len(rich_vals) >= 5:
            mean_r = sum(rich_vals) / len(rich_vals)
            stdev_r = (sum((v - mean_r) ** 2 for v in rich_vals) / len(rich_vals)) ** 0.5
            horn_descriptors['evenness'] = max(0.0, min(1.0, 1.0 - stdev_r / 0.40))
        else:
            horn_descriptors['evenness'] = 0.5  # Not enough data
    else:
        horn_descriptors = {k: 0.0 for k in desc_keys}
        horn_descriptors['evenness'] = 0.5

    # Horn-level harmonics: still average all captures
    overall = average_captures(all_captures) if all_captures else None

    overall_harmonics = overall['harmonics_db'] if overall else []

    # Determine mic type from sessions (use most common non-empty value)
    mic_types = [s.get('mic_type', '') for s in sessions if s.get('mic_type')]
    if mic_types:
        from collections import Counter
        mic_type = Counter(mic_types).most_common(1)[0][0]
    else:
        mic_type = ''

    return {
        'harmonics_db': overall_harmonics,
        'descriptors': horn_descriptors,
        'note_count': len(per_note),
        'capture_count': len(all_captures),
        'per_note': per_note_avg,
        'rolloff_rate': compute_rolloff_rate(overall_harmonics),
        'mic_type': mic_type,
        'corrected': corrected,
    }



def compute_session_fingerprint(session, sax_type="Tenor"):
    """Compute a fingerprint for a single session.

    Same algorithm as compute_fingerprint but for one session only.
    Returns the same dict shape (harmonics_db, descriptors, note_count,
    capture_count, per_note).  Returns None if the session has no captures.
    """
    if not session or not session.get('captures'):
        return None
    return compute_fingerprint([session], sax_type)


def compute_session_variation(sessions, sax_type="Tenor"):
    """Compute descriptor variation across sessions within a preset.

    Returns dict with:
        'session_fingerprints': list of (date, fingerprint) tuples
        'descriptor_stats': {descriptor_name: {mean, stdev, min, max, n}}
        'session_count': int (sessions with captures)
    Returns None if fewer than 2 sessions have captures.
    """
    fps = []
    for s in sessions:
        fp = compute_session_fingerprint(s, sax_type)
        if fp and fp['capture_count'] > 0:
            fps.append((s.get('date', '?'), fp))
    if len(fps) < 2:
        return None

    desc_keys = ['richness', 'warmth', 'even_odd', 'rolloff_shape']
    stats = {}
    for key in desc_keys:
        values = [fp['descriptors'].get(key, 0.0) for _, fp in fps]
        n = len(values)
        mean = sum(values) / n
        variance = sum((v - mean) ** 2 for v in values) / n
        stdev = math.sqrt(variance)
        stats[key] = {
            'mean': mean, 'stdev': stdev,
            'min': min(values), 'max': max(values), 'n': n,
        }
    return {
        'session_fingerprints': fps,
        'descriptor_stats': stats,
        'session_count': len(fps),
    }


def compute_group_fingerprint(presets, sax_type=None):
    """Compute an aggregate fingerprint across multiple presets.

    Args:
        presets: list of (name, preset_data) tuples
        sax_type: if None, uses each preset's own horn_type

    Averages per-preset fingerprints with equal weight per preset.

    Returns dict with:
        'descriptors': averaged descriptors across presets
        'harmonics_db': averaged harmonic curve
        'descriptor_stats': {key: {mean, stdev, min, max, n}}
        'preset_count': int
        'total_captures': int
        'per_preset': list of (name, fingerprint)
    """
    per_preset = []
    for name, pdata in presets:
        st = sax_type or pdata.get('horn_type', 'Tenor')
        fp = compute_fingerprint(pdata.get('sessions', []), st)
        if fp['capture_count'] > 0:
            per_preset.append((name, fp))

    if not per_preset:
        return {
            'descriptors': {k: 0.0 for k in
                           ['richness', 'warmth']},
            'harmonics_db': [],
            'descriptor_stats': {},
            'preset_count': 0,
            'total_captures': 0,
            'per_preset': [],
        }

    desc_keys = ['richness', 'warmth', 'even_odd', 'rolloff_shape']

    # Average descriptors across presets (equal weight per preset)
    avg_desc = {}
    stats = {}
    for key in desc_keys:
        values = [fp['descriptors'].get(key, 0.0) for _, fp in per_preset]
        n = len(values)
        mean = sum(values) / n
        variance = sum((v - mean) ** 2 for v in values) / n
        stdev = math.sqrt(variance)
        avg_desc[key] = mean
        stats[key] = {
            'mean': mean, 'stdev': stdev,
            'min': min(values), 'max': max(values), 'n': n,
        }

    # Average harmonic curves
    max_len = max((len(fp['harmonics_db']) for _, fp in per_preset), default=0)
    avg_hdb = [0.0] * max_len
    counts = [0] * max_len
    for _, fp in per_preset:
        for i, db in enumerate(fp.get('harmonics_db', [])):
            avg_hdb[i] += db
            counts[i] += 1
    for i in range(max_len):
        if counts[i] > 0:
            avg_hdb[i] /= counts[i]

    total_caps = sum(fp['capture_count'] for _, fp in per_preset)

    # Average per-note data across presets (for ghost overlay)
    all_notes = set()
    for _, fp in per_preset:
        all_notes.update(fp.get('per_note', {}).keys())

    per_note = {}
    for note in all_notes:
        note_hdb_lists = []
        note_freqs = []
        for _, fp in per_preset:
            pn = fp.get('per_note', {}).get(note)
            if pn and pn.get('harmonics_db'):
                note_hdb_lists.append(pn['harmonics_db'])
                if pn.get('fundamental_freq'):
                    note_freqs.append(pn['fundamental_freq'])
        if not note_hdb_lists:
            continue
        # Average harmonics_db across presets for this note
        n_max = max(len(h) for h in note_hdb_lists)
        avg_note_hdb = [0.0] * n_max
        note_counts = [0] * n_max
        for hdb in note_hdb_lists:
            for i, db in enumerate(hdb):
                avg_note_hdb[i] += db
                note_counts[i] += 1
        for i in range(n_max):
            if note_counts[i] > 0:
                avg_note_hdb[i] /= note_counts[i]
        per_note[note] = {
            'harmonics_db': avg_note_hdb,
            'fundamental_freq': (sum(note_freqs) / len(note_freqs)
                                 if note_freqs else 0),
        }

    return {
        'descriptors': avg_desc,
        'harmonics_db': avg_hdb,
        'descriptor_stats': stats,
        'preset_count': len(per_preset),
        'total_captures': total_caps,
        'per_preset': per_preset,
        'per_note': per_note,
        'note_count': len(per_note),
    }


def percentile_rank(value, sorted_values):
    """Return percentile (0-100) of value within sorted_values."""
    if not sorted_values:
        return None
    import bisect
    n = len(sorted_values)
    pos = bisect.bisect_left(sorted_values, value)
    return round(100.0 * pos / n)


def compute_population_stats(all_presets, sax_type):
    """Compute descriptor distributions for all presets of a sax type.

    Args:
        all_presets: list of (lib_name, preset_name, preset_data) tuples
        sax_type: e.g. "Alto", "Tenor"

    Returns dict with descriptor_values, rolloff_values, count, sax_type.
    """
    desc_lists = {}
    rolloff_list = []
    count = 0

    for lib_name, preset_name, preset_data in all_presets:
        if preset_data.get('horn_type', '') != sax_type:
            continue
        sessions = preset_data.get('sessions', [])
        if not any(s.get('captures') for s in sessions):
            continue
        fp = compute_fingerprint(sessions, sax_type)
        if not fp or not fp.get('descriptors'):
            continue
        count += 1
        for key, val in fp['descriptors'].items():
            desc_lists.setdefault(key, []).append(val)
        rr = fp.get('rolloff_rate')
        if rr is not None:
            rolloff_list.append(rr)

    # Sort all lists for percentile lookup
    for key in desc_lists:
        desc_lists[key].sort()
    rolloff_list.sort()

    return {
        'descriptor_values': desc_lists,
        'rolloff_values': rolloff_list,
        'count': count,
        'sax_type': sax_type,
    }


def _read_wav_file(filepath):
    """Read a RIFF/WAV file and return (samples_float32, framerate, n_channels).

    Handles PCM (format 1) at 16/24/32-bit, IEEE float (format 3) at 32/64-bit,
    and WAVE_FORMAT_EXTENSIBLE (0xFFFE) by inspecting the SubFormat GUID.
    Falls back to None on unsupported formats.

    Replaces the stdlib `wave` module, which raises on format 3 — common
    in DAW exports. Walks chunks manually to find 'fmt ' and 'data'.
    """
    import struct

    with open(filepath, 'rb') as f:
        riff = f.read(12)
        if len(riff) < 12 or riff[:4] != b'RIFF' or riff[8:12] != b'WAVE':
            return None

        fmt_tag = None
        n_channels = None
        framerate = None
        bits_per_sample = None
        raw = None

        while True:
            header = f.read(8)
            if len(header) < 8:
                break
            chunk_id = header[:4]
            chunk_size = struct.unpack('<I', header[4:8])[0]

            if chunk_id == b'fmt ':
                fmt_data = f.read(chunk_size)
                if len(fmt_data) < 16:
                    return None
                fmt_tag = struct.unpack('<H', fmt_data[0:2])[0]
                n_channels = struct.unpack('<H', fmt_data[2:4])[0]
                framerate = struct.unpack('<I', fmt_data[4:8])[0]
                bits_per_sample = struct.unpack('<H', fmt_data[14:16])[0]
                # WAVE_FORMAT_EXTENSIBLE: read the SubFormat GUID's first 2 bytes
                if fmt_tag == 0xFFFE and len(fmt_data) >= 26:
                    sub_format = struct.unpack('<H', fmt_data[24:26])[0]
                    fmt_tag = sub_format
                # Pad byte if chunk size is odd
                if chunk_size & 1:
                    f.read(1)
            elif chunk_id == b'data':
                raw = f.read(chunk_size)
                break
            else:
                # Skip unknown chunk (LIST, INFO, etc.)
                f.read(chunk_size)
                if chunk_size & 1:
                    f.read(1)

    if raw is None or fmt_tag is None or n_channels is None:
        return None

    sampwidth = bits_per_sample // 8
    n_samples = len(raw) // sampwidth

    # PCM int formats
    if fmt_tag == 1:
        if sampwidth == 2:
            samples = np.frombuffer(raw, dtype='<i2').astype(np.float32) / 32768.0
        elif sampwidth == 3:
            # 24-bit: sign-extend each 3-byte sample to 4 bytes
            padded = bytearray(4 * n_samples)
            for i in range(n_samples):
                padded[i * 4 + 1] = raw[i * 3]
                padded[i * 4 + 2] = raw[i * 3 + 1]
                padded[i * 4 + 3] = raw[i * 3 + 2]
            samples = np.frombuffer(bytes(padded), dtype='<i4').astype(np.float32) / 2147483648.0
        elif sampwidth == 4:
            samples = np.frombuffer(raw, dtype='<i4').astype(np.float32) / 2147483648.0
        else:
            return None
    # IEEE float formats
    elif fmt_tag == 3:
        if sampwidth == 4:
            samples = np.frombuffer(raw, dtype='<f4').astype(np.float32)
        elif sampwidth == 8:
            samples = np.frombuffer(raw, dtype='<f8').astype(np.float32)
        else:
            return None
    else:
        return None

    return samples, framerate, n_channels


def _file_windows(filepath, engine, progress_cb=None):
    """Every analysis window of a WAV in which the engine heard a note, in order: (the
    note it heard, the result, the end of the window in seconds). Empty for a file that
    will not read or holds no note.

    `progress_cb(done, total)` is called every 200 windows and once more at the end,
    with `total` the number of windows the file holds, so a short file reports once and
    every file reports completion (until 2026-11-10 the total was one short, the callback
    fired only every 200 windows and a file under 200 never called it)."""
    loaded = _read_wav_file(filepath)
    if loaded is None:
        return []
    samples, framerate, n_channels = loaded

    # Mix to mono if stereo
    if n_channels > 1:
        samples = samples.reshape(-1, n_channels).mean(axis=1)

    # Resample if needed (simple decimation/interpolation)
    if framerate != SAMPLE_RATE:
        duration = len(samples) / framerate
        target_len = int(duration * SAMPLE_RATE)
        indices = np.linspace(0, len(samples) - 1, target_len)
        samples = np.interp(indices, np.arange(len(samples)), samples).astype(np.float32)

    # Slide through the file, analyzing every hop
    results = []  # list of (note_name, result, window end in seconds)
    hop = FILE_HOP_SAMPLES
    starts = range(0, len(samples) - FFT_SIZE, hop)
    total_windows = len(starts)
    window_i = 0
    for start in starts:
        chunk = samples[start:start + FFT_SIZE]
        if len(chunk) < FFT_SIZE:
            break

        r = engine.analyze_buffer(chunk)
        if r.fundamental_freq > 0 and r.harmonics:
            results.append((r.fundamental_note, r, (start + FFT_SIZE) / SAMPLE_RATE))

        window_i += 1
        if progress_cb and (window_i % 200 == 0 or window_i == total_windows):
            progress_cb(window_i, total_windows)

    return results


def _file_capture(seg, seg_note):
    """One capture from a run of windows, under the name `seg_note`; None with nothing
    to average. The capture is a session capture's shape (method "file"), with
    `level_dbfs`, the frames' level taken together."""
    frames = []
    for _n, r, _t in seg:
        frames.append({
            'note': r.fundamental_note,
            'freq': r.fundamental_freq,
            'harmonics_db': [h.magnitude_db for h in r.harmonics],
            'harmonic_cents': [h.cents_deviation for h in r.harmonics],
            'level_dbfs': r.level_dbfs,
        })

    avg = average_captures(frames)
    if avg:
        avg_freq = frames_frequency(f['freq'] for f in frames)
        capture = {
            'note': seg_note,
            'fundamental_freq': round(avg_freq, 2),
            'harmonics_db': [round(db, 2) for db in avg['harmonics_db']],
            'timestamp': '',  # Filled by caller
            'n_frames': len(frames),
            'method': 'file',
            'level_dbfs': mean_level_dbfs(f['level_dbfs'] for f in frames),
        }
        if avg.get('harmonic_cents'):
            capture['harmonic_cents'] = [round(c, 2) for c in avg['harmonic_cents']]
        # Spectral centroid from harmonics
        h_db = avg['harmonics_db']
        if h_db and avg_freq > 0:
            lin = [10.0 ** (db / 20.0) for db in h_db]
            freqs = [avg_freq * (i + 1) for i in range(len(h_db))]
            amp_sum = sum(lin)
            if amp_sum > 0:
                capture['spectral_centroid'] = round(
                    sum(f * a for f, a in zip(freqs, lin)) / amp_sum, 1)
        return capture
    return None


def analyze_audio_file(filepath, engine, progress_cb=None):
    """Analyze an audio file offline. Returns list of capture dicts.

    Loads the file, slides a window through it, detects stable note
    segments (a run of windows the detector names alike), and extracts
    averaged captures — same data as live capture. A segment is named by
    ear: a note played 60 cents flat lands on its neighbour; a guided run's
    recording is read under the asked names by `analyze_asked_notes`.

    Supports WAV files: PCM 16/24/32-bit and IEEE float 32/64-bit. For other
    formats, the file must first be converted to WAV.

    Args:
        filepath: Path to a WAV audio file
        engine: A TonerEngine instance (configured with sax type, ref pitch, etc.)
        progress_cb: Optional callback(current, total), see _file_windows

    Returns:
        list of capture dicts (same format as session captures)
    """
    results = _file_windows(filepath, engine, progress_cb)
    if not results:
        return []

    # Detect stable segments and build captures
    captures = []
    segment_start = 0
    current_note = results[0][0]

    def _process_segment(seg, seg_note):
        """Process a completed segment into a capture: its whole-window frames
        (the windows holding the onset or the release are left out), if enough."""
        times = [t for _n, _r, t in seg]
        seg = [s for s, keep in zip(seg, whole_window(times, times[0], times[-1])) if keep]
        if len(seg) < FREE_MIN_FRAMES:
            return None
        return _file_capture(seg, seg_note)

    for i in range(1, len(results)):
        note = results[i][0]
        if note != current_note:
            # Segment ended
            segment = results[segment_start:i]
            capture = _process_segment(segment, current_note)
            if capture:
                captures.append(capture)

            current_note = note
            segment_start = i

    # Process the final segment
    segment = results[segment_start:]
    capture = _process_segment(segment, current_note)
    if capture:
        captures.append(capture)

    return captures


def analyze_asked_notes(filepath, engine, asked, progress_cb=None):
    """A guided run's recording read again, each note under the name it was ASKED for.

    `asked` is the run's calibration captures, or anything carrying their `note`
    (concert), `written_note`, `wav_start_s` and `wav_end_s`: the stretch of the
    recording each asked note's frames were read from. A window counts for a note
    when all of it lies inside that stretch, the rule the live capture keeps its
    frames by, whatever note the detector heard in it: a note played 60 c flat is
    still the note that was asked for (`analyze_audio_file` names a run of windows
    by ear, which puts it on its neighbour). 2026-11-10.

    Returns one capture per asked note, in order, None where no window read. A
    capture is `analyze_audio_file`'s with the asked names, `method` calibration,
    its stretch, `signal_level` as a live one has, and `detected_note`, the
    concert note the detector heard most.
    """
    from collections import Counter
    results = _file_windows(filepath, engine, progress_cb)
    out = [None] * len(asked)
    if not results:
        return out
    ends = np.array([t for _n, _r, t in results])
    slack = 0.5 / SAMPLE_RATE
    for i, a in enumerate(asked):
        try:
            lo, hi = float(a['wav_start_s']), float(a['wav_end_s'])
        except (KeyError, TypeError, ValueError):
            continue
        seg = [results[j] for j in np.nonzero((ends - WINDOW_S >= lo - slack) & (ends <= hi + slack))[0]]
        capture = _file_capture(seg, a['note']) if seg else None
        if not capture:
            continue
        levels = [r.signal_level for _n, r, _t in seg if r.signal_level]
        capture.update(
            method='calibration', written_note=a.get('written_note'),
            detected_note=Counter(n for n, _r, _t in seg).most_common(1)[0][0],
            signal_level=round(sum(levels) / len(levels), 3) if levels else 0.0,
            wav_start_s=a['wav_start_s'], wav_end_s=a['wav_end_s'])
        out[i] = capture
    return out


DEFAULT_LIBRARY = "My Presets"


IMPORT_FORMAT_VERSION = 2                     # the highest wrapped version this app reads


class TonePresetsImportError(ValueError):
    """An import file that cannot be read; the message says why."""


def unwrap_tone_import(data):
    """A loaded import file as `{library: {preset: data}}`.

    Three forms come in: this app's nested form and its flat form (a top-level
    preset with a "sessions" list, which the caller wraps as "Imported"), and a
    wrapped file, `{"format": "<a name>", "format_version": N, "libraries": {...}}`
    (2026-11-10), known by its shape: a `format` that is a string beside `libraries`
    (in the nested form every top-level value is a library, a dict). The wrapper is removed; a format_version
    above IMPORT_FORMAT_VERSION, or one that is not a whole number, is refused in
    words (TonePresetsImportError), and the caller leaves the file alone."""
    if not isinstance(data, dict):
        raise TonePresetsImportError("not a tone presets file (not a JSON object)")
    if isinstance(data.get("format"), str) and "libraries" in data:
        version = data.get("format_version", 1)
        if not isinstance(version, int) or isinstance(version, bool) or version < 1:
            raise TonePresetsImportError(f"the file's format_version {version!r} is not a version number")
        if version > IMPORT_FORMAT_VERSION:
            raise TonePresetsImportError(
                f"the file was written by a newer program (format v{version}; this one reads up to "
                f"v{IMPORT_FORMAT_VERSION})")
        libraries = data.get("libraries")
        if not isinstance(libraries, dict):
            raise TonePresetsImportError("the file's libraries are missing")
        return libraries
    return data


def tone_presets_only(data):
    """An unwrapped import file, flat or nested, with only its tone presets (a dict with a list of
    sessions, or a horn type): any JSON file was taken before, a pad preset file's lists too.
    Raises TonePresetsImportError when the file holds something and none of it is one."""
    def is_preset(p):
        return isinstance(p, dict) and isinstance(p.get("sessions", []), list) and ("sessions" in p or "horn_type" in p)
    kept = {}
    for name, value in data.items():
        if is_preset(value):
            kept[name] = value
        elif isinstance(value, dict):
            presets = {k: v for k, v in value.items() if is_preset(v)}
            if presets or not value:
                kept[name] = presets
    if data and not kept:
        raise TonePresetsImportError("no tone preset in the file")
    return kept


# ---------------------------------------------------------------------------
# The Key Heights link (2026-11-11). Matt: "analyzer should have an option to enter in
# key heights, and to link a horn to an entry in the key heights library"; "that link
# belongs to the preset". A preset may carry `key_heights`, a link to one entry of the
# Key Heights library (key_height_library.json, {library: {set: {..., units, heights}}});
# a session snapshots the link and a copy of the heights at its creation, as it does
# the mic. Nothing here reads or writes a file.

def key_heights_link(preset):
    """The preset's link to a Key Heights library entry, `{"library": L, "set": S}`,
    or None: a preset from before the field, an explicit None, or an unreadable value
    all read as no link. Never raises."""
    link = preset.get("key_heights") if isinstance(preset, dict) else None
    if not isinstance(link, dict):
        return None
    lib, name = link.get("library"), link.get("set")
    if not isinstance(lib, str) or not isinstance(name, str) or not lib or not name:
        return None
    return {"library": lib, "set": name}


def key_heights_entry(link, key_presets):
    """The Key Heights library entry a link points at, or None when it is not there
    (renamed, deleted, or another machine's library)."""
    link = key_heights_link({"key_heights": link})
    if link is None or not isinstance(key_presets, dict):
        return None
    library = key_presets.get(link["library"])
    entry = library.get(link["set"]) if isinstance(library, dict) else None
    return entry if isinstance(entry, dict) else None


def key_heights_snapshot(link, key_presets):
    """What a session keeps of the horn's key heights at its creation: the link, and a
    copy of the entry's units and heights while the entry exists, so a run keeps what the
    horn was set to if the entry is later edited, renamed or deleted. None without a link;
    the link alone when its entry is already missing."""
    link = key_heights_link({"key_heights": link})
    if link is None:
        return None
    snapshot = dict(link)
    entry = key_heights_entry(link, key_presets)
    if entry is not None:
        snapshot["units"] = entry.get("units", "mm")
        snapshot["heights"] = dict(entry.get("heights") or {})
    return snapshot


def load_tone_presets(filepath):
    """Load tone presets from JSON file.

    Returns nested dict: {library_name: {preset_name: preset_data}}.
    Migrates flat format (no libraries) if found.
    """
    if os.path.exists(filepath):
        try:
            from config import read_json
            data = read_json(filepath)
            if not isinstance(data, dict):
                raise TypeError("not a preset library")

            # Check if this is the old flat format (preset names at top level
            # with a 'sessions' LIST inside — in nested format the values
            # are libraries, where 'sessions' could only appear as a
            # preset *named* "sessions", which is a dict, not a list).
            if data and any(isinstance(v, dict) and isinstance(v.get('sessions'), list)
                           for v in data.values()):
                # Migrate flat → nested
                migrated = {DEFAULT_LIBRARY: data}
                save_tone_presets(migrated, filepath)
                return migrated

            return data
        except (json.JSONDecodeError, UnicodeDecodeError, TypeError) as e:
            # The library is a user's recordings: keep a copy before the
            # next save overwrites it, the way config does for its files
            # (2026-11-10; until then a corrupt library loaded as empty and
            # the next save was the end of it, and bad bytes crashed here).
            log.warning("could not read the tone library %s; starting with "
                        "an empty one: %s", filepath, e)
            try:
                from config import _preserve_corrupt_file
                _preserve_corrupt_file(filepath)
            except Exception as e2:  # the copy is best effort; the load must not fail on it
                log.warning("could not keep a copy of the unreadable tone library %s: %s", filepath, e2)
        except OSError as e:
            log.warning("could not open the tone library %s; starting with "
                        "an empty one: %s", filepath, e)
    return {DEFAULT_LIBRARY: {}}


def save_tone_presets(presets, filepath):
    """Save tone presets to JSON file (atomic: temp file + replace,
    so a crash mid-write can't truncate the library)."""
    try:
        tmp_path = filepath + ".tmp"
        with open(tmp_path, 'w') as f:
            json.dump(presets, f, indent=2)
        os.replace(tmp_path, filepath)
        return True
    except Exception:
        return False


def flatten_presets(presets):
    """Return a flat dict {preset_name: preset_data} from nested library structure.

    If duplicate names exist across libraries, they're prefixed with library name.
    """
    flat = {}
    for lib_name, lib_presets in presets.items():
        if not isinstance(lib_presets, dict):
            continue
        for preset_name, preset_data in lib_presets.items():
            key = preset_name
            if key in flat:
                key = f"[{lib_name}] {preset_name}"
            flat[key] = preset_data
    return flat
