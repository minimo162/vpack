#!/usr/bin/env python3
"""allin T: sherpa-onnx transcription of the attached audio segments inside the Copilot sandbox.

Based on vpack spike_s1_kit/tools/s1.py. The four commands and the background work with status polling
are the same as s1.py. Different from s1.py:
  - the model and wheel list is read from model_manifest.json (next to this script), not embedded
  - the recognizer (model file names, feature_dim) is read from model_manifest.json "model.recognizer"
    (0.5.0: DeNA parakeet-tdt_ctc-0.6b-ja-dialogue TDT int8, feature_dim 80; without the key: Haas-ja, 128)
  - the cutting is read from model_manifest.json "segmenter" (0.5.0: "vad" = Silero VAD, cut at pauses of
    0.8 s or more, at most 20 s per piece; the DeNA model drops words at piece edges and after long silences
    inside a piece. Without the key: "chunk" = the s1.py / meeting-file cut of about 15 s)
  - the audio is every attached segment audio_Pnn_<start seconds>.wav.b64.txt, not one fixed file
  - times are written from the start of the recording (segment start + time in the segment)
  - output is transcript_Pnn.txt per segment: first line = range and overlap, then "[hh:mm:ss-hh:mm:ss] text"
  - the end marker is ALLIN-T-DONE / ALLIN-T-FAIL; if a model or wheel size / SHA-256 does not match,
    recognition is not started and the marker is ALLIN-T-FAIL {"reason":"model_mismatch","file":"..."}

Usage (every command returns within a few seconds; heavy work runs in the background):
  python3 allin_t.py setup [UPLOAD_DIR] [--overlap SEC] [--expect P01,P02,...]   find, decode, verify, unpack (background)
  python3 allin_t.py status                               progress of setup / run, and what to do next
  python3 allin_t.py run                                  recognize every segment in the background (resumes)
  python3 allin_t.py report                               copy transcripts to the outputs and print the end marker
Re-running setup or run is always safe: finished steps are skipped, recognition resumes by piece.
Only the Python standard library and numpy are used. No network, no pip.
"""
from __future__ import annotations

import base64
import collections
import glob
import hashlib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tarfile
import time
import traceback
import wave
import zipfile

W = os.environ.get("ALLIN_T_WORK", "/tmp/allin_t")
OUT_DIR = os.environ.get("ALLIN_T_OUT", "/mnt/user-data/outputs")
SEARCH_ROOTS = ["/mnt/user-data/uploads", "/mnt/user-data", "/mnt/data", "/home/claude", "/home", "/tmp", os.getcwd()]
HERE = os.path.dirname(os.path.abspath(__file__))
AUDIO_RE = re.compile(r"^audio_(P\d{2})_(\d+(?:p\d+)?)\.wav(?:\.b64)?(?:[ _(]*\d*\)?)?\.txt$")


def _load_manifest():
    for path in (os.path.join(HERE, "model_manifest.json"), os.path.join(W, "model_manifest.json")):
        try:
            with open(path, encoding="utf-8") as f:
                return json.load(f)
        except FileNotFoundError:
            continue
    return {}


MANIFEST = _load_manifest()

SR = 16000
FRAME = 512
NUM_THREADS = 2
CHUNK_SEC = 15.0   # meeting-file default route "nodetect15" (segmenter kind "chunk")
SEARCH_SEC = 5.0
MAX_SEG_SEC = 20.0

# recognizer and cutting (model_manifest.json). Defaults = the Haas-ja route of 0.4.0
RECOGNIZER = dict(dict(encoder="encoder.quantized.onnx", decoder="decoder.onnx", joiner="joiner.onnx",
                       tokens="tokens.txt", feature_dim=128, model_type="nemo_transducer"),
                  **((MANIFEST.get("model") or {}).get("recognizer") or {}))
SEGMENTER = dict(dict(kind="chunk", threshold=0.5, min_silence=0.8, min_speech=0.25, max_speech=20.0),
                 **(MANIFEST.get("segmenter") or {}))


# ============================================================ small helpers
def now():
    return time.strftime("%H:%M:%S")


def p(path):
    return os.path.join(W, path)


def jload(path, default=None):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return default


def jsave(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def log(name, msg):
    with open(p(name + ".log"), "a", encoding="utf-8") as f:
        f.write(f"{now()} {msg}\n")


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        while True:
            b = f.read(8 << 20)
            if not b:
                break
            h.update(b)
    return h.hexdigest()


def pid_alive(pid):
    if not pid:
        return False
    try:
        os.kill(int(pid), 0)
    except (OSError, ValueError):
        return False
    try:  # zombie check
        with open(f"/proc/{int(pid)}/status") as f:
            return "\nState:\tZ" not in f.read()
    except OSError:
        return True


def proc_status():
    keys = ("VmHWM", "VmRSS", "VmPeak", "VmSize")
    out = {}
    try:
        with open("/proc/self/status") as f:
            for line in f:
                k = line.split(":", 1)[0]
                if k in keys:
                    out[k] = line.split(":", 1)[1].strip()
    except OSError:
        out["note"] = "/proc/self/status not available"
    try:
        import resource
        out["ru_maxrss_kB"] = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    except Exception:  # noqa: BLE001
        pass
    return out


def kb(s):
    m = re.match(r"(\d+)\s*kB", s or "")
    return int(m.group(1)) if m else None


def spawn(sub):
    """Start `s1.py <sub>` detached (nohup-like). Returns pid."""
    env = dict(os.environ)
    py = p("py")
    if not os.environ.get("ALLIN_T_SYSTEM_PY"):  # dev only: use the installed sherpa_onnx instead of the wheels
        env["PYTHONPATH"] = py + (os.pathsep + env["PYTHONPATH"] if env.get("PYTHONPATH") else "")
    libs = [os.path.join(py, "sherpa_onnx", "lib"), os.path.join(py, "sherpa_onnx.libs")]
    env["LD_LIBRARY_PATH"] = os.pathsep.join(libs + ([env["LD_LIBRARY_PATH"]] if env.get("LD_LIBRARY_PATH") else []))
    env["PYTHONUNBUFFERED"] = "1"
    out = open(p(sub.strip("_") + ".out"), "ab")
    proc = subprocess.Popen([sys.executable, os.path.abspath(__file__), sub], stdout=out, stderr=subprocess.STDOUT,
                            stdin=subprocess.DEVNULL, cwd=W, env=env, start_new_session=True)
    return proc.pid


# ============================================================ setup (find, decode, verify, unpack)
def find_one(roots, name):
    stem = name[: -len(".b64.txt")] if name.endswith(".b64.txt") else name
    pats = [name, stem + "*.b64.txt", stem + "*.txt"]
    for r in roots:
        if not r or not os.path.isdir(r):
            continue
        for pat in pats:
            c = sorted(glob.glob(os.path.join(r, pat))) or sorted(glob.glob(os.path.join(r, "**", pat), recursive=True))
            c = [x for x in c if not os.path.abspath(x).startswith(os.path.abspath(W) + os.sep)]
            if c:
                return c[0]
    return None


def find_uploads(hint):
    """Return {logical_name: path} for every model / wheel file in the manifest."""
    roots = ([hint] if hint else []) + SEARCH_ROOTS
    found = {}
    for f in MANIFEST.get("files", []):
        hit = find_one(roots, f["name"])
        if hit:
            found[f["name"]] = hit
    return found


def find_audio(hint):
    """Return [(seg_id, start_seconds, path)] for every attached segment audio, sorted by segment."""
    roots = ([hint] if hint else []) + SEARCH_ROOTS
    seen = {}
    for r in roots:
        if not r or not os.path.isdir(r):
            continue
        for path in sorted(glob.glob(os.path.join(r, "**", "audio_P*.txt"), recursive=True)):
            if os.path.abspath(path).startswith(os.path.abspath(W) + os.sep):
                continue
            m = AUDIO_RE.match(os.path.basename(path))
            if m and m.group(1) not in seen:
                seen[m.group(1)] = (m.group(1), float(m.group(2).replace("p", ".")), path)
        # failure policy T4: do not stop at the first root that has some audio; attachments can be split over roots
    return [seen[k] for k in sorted(seen)]


def b64_decode_file(src, dst):
    with open(src, "rb") as f:
        data = f.read()
    raw = base64.b64decode(re.sub(rb"[^A-Za-z0-9+/=]", b"", data))
    with open(dst, "wb") as f:
        f.write(raw)
    return len(raw)


class Mismatch(Exception):
    # kind (failure policy T3): not_base64 (not Base64 at all, e.g. a sign-in page saved from a link: re-import may fix it),
    # size / sha (the decoded bytes differ: a wrong file). The marker carries the kind; the PC retries the turn once either way.
    def __init__(self, name, detail, kind="sha"):
        super().__init__(f"{name}: {detail}")
        self.name = name
        self.kind = kind


def bg_setup():
    os.makedirs(W, exist_ok=True)
    st = jload(p("setup_state.json"), {}) or {}
    st.update(state="running", pid=os.getpid(), started=st.get("started") or now(), error=None, reason=None, kind=None)
    st.setdefault("steps", {})
    jsave(p("setup_state.json"), st)

    def step(key, ok, info=""):
        st["steps"][key] = dict(ok=ok, info=info, t=now())
        jsave(p("setup_state.json"), st)
        log("setup", f"{key}: {'OK' if ok else 'NG'} {info}")

    try:
        if not MANIFEST.get("files"):
            raise RuntimeError("model_manifest.json not found next to allin_t.py")
        files = MANIFEST["files"]
        paths = st.get("paths") or {}
        missing = [f["name"] for f in files if f["name"] not in paths or not os.path.exists(paths[f["name"]])]
        if missing:
            paths.update(find_uploads(st.get("hint")))
            st["paths"] = paths
            missing = [f["name"] for f in files if f["name"] not in paths]
            if missing:
                step("find", False, "missing: " + ", ".join(missing))
                st["kind"] = "missing"
                st["missing"] = missing
                raise RuntimeError("model files not found: " + ", ".join(missing))
            step("find", True, f"{len(paths)} files, e.g. {os.path.dirname(next(iter(paths.values())))}")
        os.makedirs(p("dec"), exist_ok=True)
        # 1) decode + verify every model / wheel file (size and SHA-256 of the decoded bytes)
        for f in files:
            key = "decode:" + f["name"]
            out = p("dec/" + f["decoded_name"])
            if st["steps"].get(key, {}).get("ok") and os.path.exists(out) and os.path.getsize(out) == f["decoded_bytes"]:
                continue
            t0 = time.monotonic()
            try:
                n = b64_decode_file(paths[f["name"]], out)
            except ValueError as e:  # binascii.Error is a ValueError
                # not Base64 at all (e.g. a sign-in / preview HTML page saved from a share link): treat as a mismatch
                step(key, False, f"not base64: {type(e).__name__}")
                raise Mismatch(f["name"], f"not base64 ({e})", "not_base64")
            h = sha256_file(out)
            ok = n == f["decoded_bytes"] and h == f["decoded_sha256"]
            step(key, ok, f"{n} bytes sha256 {h[:16]}... ({time.monotonic() - t0:.1f}s)")
            if not ok:
                raise Mismatch(f["name"], f"got {n} {h} want {f['decoded_bytes']} {f['decoded_sha256']}", "size" if n != f["decoded_bytes"] else "sha")
        # 2) wheels -> py/
        if not st["steps"].get("install", {}).get("ok"):
            py = p("py")
            shutil.rmtree(py, ignore_errors=True)
            os.makedirs(py)
            names = []
            for f in files:
                if f["kind"] == "wheel":
                    with zipfile.ZipFile(p("dec/" + f["decoded_name"])) as z:
                        z.extractall(py)
                    names.append(f["decoded_name"])
            for so in glob.glob(os.path.join(py, "**", "*.so*"), recursive=True):
                os.chmod(so, 0o755)
            step("install", True, "extracted (no pip, no network): " + ", ".join(names))
        # 3) model parts -> model.tar -> model/
        if not st["steps"].get("model", {}).get("ok"):
            parts = sorted([f for f in files if f["kind"] == "model_part"], key=lambda f: f["part"])
            tar_path = p("dec/model.tar")
            with open(tar_path, "wb") as out:
                for f in parts:
                    with open(p("dec/" + f["decoded_name"]), "rb") as src:
                        shutil.copyfileobj(src, out, 8 << 20)
            m = MANIFEST["model"]
            h = sha256_file(tar_path)
            if h != m["tar_sha256"] or os.path.getsize(tar_path) != m["tar_bytes"]:
                step("model", False, f"tar sha256 {h} != {m['tar_sha256']}")
                raise Mismatch("model.tar", "tar mismatch")
            md = p("model")
            shutil.rmtree(md, ignore_errors=True)
            with tarfile.open(tar_path) as t:
                t.extractall(md, filter="data") if sys.version_info >= (3, 12) else t.extractall(md)
            bad = []
            for name, want in m["files"].items():
                fp = os.path.join(md, name)
                if not os.path.exists(fp) or sha256_file(fp) != want:
                    bad.append(name)
            if bad:
                step("model", False, "file hash mismatch: " + ", ".join(bad))
                raise Mismatch(bad[0], "model file mismatch")
            total = sum(os.path.getsize(os.path.join(md, n)) for n in m["files"])
            step("model", True, f"{len(m['files'])} files, {total} bytes, all sha256 OK")
            for f in parts:  # free disk; parts are no longer needed
                try:
                    os.remove(p("dec/" + f["decoded_name"]))
                except OSError:
                    pass
            os.remove(tar_path)
        # 4) segment audio -> audio/Pnn.wav
        if not st["steps"].get("audio", {}).get("ok"):
            found = find_audio(st.get("hint"))
            expect = [x for x in (st.get("expect") or []) if x]
            if expect:
                st["audio_missing"] = [x for x in expect if x not in {f[0] for f in found}]
                found = [f for f in found if f[0] in expect]
            if not found:
                step("audio", False, "no audio_Pnn_<start>.wav.b64.txt attached")
                raise RuntimeError("audio not found")
            os.makedirs(p("audio"), exist_ok=True)
            segs = []
            for sid, start, path in found:
                wav = p(f"audio/{sid}.wav")
                b64_decode_file(path, wav)
                with wave.open(wav) as w:
                    if w.getframerate() != SR or w.getnchannels() != 1 or w.getsampwidth() != 2:
                        raise RuntimeError(f"{sid}: expect 16 kHz mono s16")
                    dur = w.getnframes() / w.getframerate()
                segs.append(dict(id=sid, start=start, dur=round(dur, 3), wav=wav, src=os.path.basename(path)))
            st["segments"] = segs
            step("audio", True, ", ".join(f"{s['id']} {s['start']:.0f}s+{s['dur']:.1f}s" for s in segs))
        st.update(state="done", finished=now())
        jsave(p("setup_state.json"), st)
        log("setup", "SETUP DONE")
    except Mismatch as e:
        st.update(state="failed", reason="model_mismatch", file=e.name, kind=getattr(e, "kind", "sha"), error=f"Mismatch: {e}")
        jsave(p("setup_state.json"), st)
        log("setup", "SETUP FAILED (model_mismatch) " + st["error"])
    except Exception as e:  # noqa: BLE001
        st.update(state="failed", error=f"{type(e).__name__}: {e}", traceback=traceback.format_exc()[-2000:])
        jsave(p("setup_state.json"), st)
        log("setup", "SETUP FAILED " + st["error"])


def cmd_setup(hint=None, overlap=None, expect=None):
    os.makedirs(W, exist_ok=True)
    st = jload(p("setup_state.json"), {}) or {}
    if st.get("state") == "running" and pid_alive(st.get("pid")):
        print(f"setup is already running (pid {st['pid']}). Check with: python3 {SELF} status")
        return
    if st.get("state") == "done":
        print(f"setup already DONE. Next: python3 {SELF} run")
        return
    if st.get("reason") == "model_mismatch":
        print(f"STOP: model_mismatch ({st.get('file')}). Do not retry. Next: python3 {SELF} report")
        return
    if hint:
        st["hint"] = hint
    if overlap is not None:
        st["overlap"] = overlap
    if expect:
        st["expect"] = expect
    st["attempts"] = int(st.get("attempts", 0)) + 1
    st["state"] = "starting"
    jsave(p("setup_state.json"), st)
    pid = spawn("_setup")
    print(f"{now()} setup started in background (pid {pid}, attempt {st['attempts']}). "
          f"Wait ~30-60 s, then: python3 {SELF} status")


# ============================================================ audio front end (verbatim port of meeting-file dsp.py / pipeline.py)
def _np():
    import numpy as np
    return np


def dbfs(x):
    np = _np()
    if len(x) == 0:
        return -120.0
    pw = float(np.mean(np.square(x, dtype=np.float64)))
    return float(10.0 * np.log10(pw + 1e-12))


def soft_clip(x, knee=0.8):
    np = _np()
    a = np.abs(x)
    if float(a.max(initial=0.0)) <= knee:
        return x.astype(np.float32)
    over = a > knee
    y = x.copy()
    r = 1.0 - knee
    y[over] = np.sign(x[over]) * (knee + r * np.tanh((a[over] - knee) / r))
    return y.astype(np.float32)


class AutoGain:
    """meeting-file dsp.AutoGain v2 (defaults of settings.toml: target -20, max +40, noise ceiling -50, full -35)."""

    def __init__(self, enabled=True, target_dbfs=-20.0, max_gain_db=40.0,
                 warn_dbfs=-50.0, warn_seconds=8.0, win_sec=1.2, min_frames=8, margin_db=6.0,
                 noise_ceiling_dbfs=-50.0, full_dbfs=-35.0, taper_db=15.0, peak_limit=0.5):
        self.enabled = enabled
        self.target = target_dbfs
        self.max_gain = max_gain_db
        fps = SR / FRAME
        self.floor_ring = collections.deque(maxlen=int(5.0 * fps))
        self.win = collections.deque()
        self.win_n = int(win_sec * fps)
        self.min_frames = min_frames
        self.margin = margin_db
        self.noise_ceiling = noise_ceiling_dbfs
        self.full = full_dbfs
        self.taper = taper_db
        self.peak_limit = peak_limit
        self.run = 0
        self.gain_db = 0.0
        self.i = 0
        self.warn_dbfs = warn_dbfs
        self.warn_ring = collections.deque(maxlen=int(warn_seconds * fps))
        self.low_level = False
        self.low_level_events = 0
        self.max_applied_db = 0.0
        self.limited_frames = 0

    def _desired(self, level, floor):
        g = self.target - level
        if level >= self.full:
            return 0.0
        if level > self.full - self.taper:
            g *= (self.full - level) / self.taper
        cap = self.max_gain
        if self.noise_ceiling is not None:
            cap = min(cap, max(0.0, self.noise_ceiling - floor))
        return min(max(g, 0.0), cap)

    def process(self, frame):
        np = _np()
        e = dbfs(frame)
        self.i += 1
        self.floor_ring.append(e)
        self.warn_ring.append(e)
        if len(self.warn_ring) == self.warn_ring.maxlen:
            p95 = float(np.percentile(np.fromiter(self.warn_ring, float), 95))
            low = p95 < self.warn_dbfs
            if low and not self.low_level:
                self.low_level_events += 1
            self.low_level = low
        if not self.enabled:
            return frame, e
        floor = max(min(self.floor_ring), -90.0)
        sig = e > floor + self.margin and e > -85.0
        self.run = self.run + 1 if sig else 0
        if self.run >= 3:
            self.win.append((self.i, e))
        while self.win and self.win[0][0] <= self.i - self.win_n:
            self.win.popleft()
        if len(self.win) >= self.min_frames:
            desired = self._desired(max(d for _, d in self.win), floor)
        else:
            desired = self.gain_db
        prev = self.gain_db
        new = desired if desired < prev else min(desired, prev + 3.0)
        lim = new
        if e >= self.full:
            lim = 0.0
        elif new > 0.0:
            lim = min(lim, max(0.0, self.target - e))
            peak = float(np.max(np.abs(frame)))
            if peak > 0.0:
                lim = min(lim, max(0.0, 20.0 * np.log10(self.peak_limit / peak)))
        if lim < new - 1e-6:
            self.limited_frames += 1
            new = lim
        self.gain_db = new
        if prev == 0.0 and new == 0.0:
            return frame, e
        if new < prev:
            g = np.float32(10.0 ** (new / 20.0))
        else:
            g = np.power(10.0, np.linspace(prev, new, len(frame), dtype=np.float32) / 20.0)
        self.max_applied_db = max(self.max_applied_db, new)
        return soft_clip(frame * g), e


class ChunkSegmenter:
    """meeting-file pipeline.ChunkSegmenter (route nodetect15)."""
    WIN = SR // 5
    HOP = SR // 100

    def __init__(self, chunk_sec=15.0, search_sec=5.0, origin=0):
        np = _np()
        self.max_n = int(chunk_sec * SR)
        self.min_n = int((chunk_sec - search_sec) * SR)
        self.buf = np.zeros(0, np.float32)
        self.pos = origin

    def _cut(self):
        np = _np()
        seg = self.buf[self.min_n - self.WIN // 2: self.max_n + self.WIN // 2].astype(np.float64)
        c = np.cumsum(np.concatenate([[0.0], seg * seg]))
        starts = np.arange(0, len(seg) - self.WIN + 1, self.HOP)
        en = c[starts + self.WIN] - c[starts]
        k = len(en) - 1 - int(np.argmin(en[::-1]))
        cut = self.min_n + int(starts[k])
        return min(max(cut, self.min_n), self.max_n)

    def feed(self, x):
        np = _np()
        self.buf = np.concatenate([self.buf, x]) if len(self.buf) else x.copy()
        out = []
        while len(self.buf) >= self.max_n + self.WIN // 2:
            cut = self._cut()
            out.append((self.pos, self.buf[:cut].copy()))
            self.buf = self.buf[cut:]
            self.pos += cut
        return out

    def flush(self):
        np = _np()
        out = []
        while len(self.buf) > self.max_n:
            cut = self._cut()
            out.append((self.pos, self.buf[:cut].copy()))
            self.buf = self.buf[cut:]
            self.pos += cut
        if len(self.buf) >= SR // 10:
            out.append((self.pos, self.buf.copy()))
        self.pos += len(self.buf)
        self.buf = np.zeros(0, np.float32)
        return out


def read_wav(path):
    np = _np()
    with wave.open(path) as w:
        assert w.getframerate() == SR and w.getnchannels() == 1 and w.getsampwidth() == 2, "expect 16 kHz mono s16"
        raw = w.readframes(w.getnframes())
    return np.frombuffer(raw, dtype="<i2").astype(np.float32) / np.float32(32768.0)


def make_segments(x):
    """Same order of operations as meeting-file core.Job._process (2-second reads, AGC per 512 frame)."""
    np = _np()
    agc = AutoGain()
    seg = ChunkSegmenter(CHUNK_SEC, SEARCH_SEC, 0)
    rest = np.zeros(0, np.float32)
    pieces = []
    step = int(SR * 2.0)
    for i in range(0, len(x), step):
        y = x[i:i + step]
        y = np.concatenate([rest, y]) if len(rest) else y
        k = len(y) // FRAME
        out = np.empty(k * FRAME, np.float32)
        for j in range(k):
            fr, _ = agc.process(y[j * FRAME:(j + 1) * FRAME])
            out[j * FRAME:(j + 1) * FRAME] = fr
        rest = y[k * FRAME:]
        pieces += seg.feed(out)
    pieces += (seg.feed(rest) if len(rest) else []) + seg.flush()
    return pieces, dict(agc_max_gain_db=round(agc.max_applied_db, 2), agc_limited_frames=agc.limited_frames, low_level_events=agc.low_level_events)


def vad_model_path():
    for f in MANIFEST.get("files", []):
        if f.get("kind") == "vad":
            return p("dec/" + f["decoded_name"])
    return None


def level_stats(x):
    """Low-level warning count only (AutoGain with the gain disabled: the audio is not changed)."""
    agc = AutoGain(enabled=False)
    for j in range(0, len(x) - FRAME + 1, FRAME):
        agc.process(x[j:j + FRAME])
    return dict(agc_max_gain_db=0.0, agc_limited_frames=0, low_level_events=agc.low_level_events)


def make_segments_vad(x, sherpa_onnx, cfg=None):
    """0.5.0 cut (ASR evaluation 2026-11-28, row "VAD 0.8 s, max 20 s"): Silero VAD on the segment audio as is
    (no AGC, the evaluated route). A piece ends at a pause of min_silence seconds or more and is at most
    max_speech seconds long. Pieces are the speech spans the VAD returns (start sample, samples); silence gives none."""
    np = _np()
    cfg = cfg or SEGMENTER
    path = vad_model_path()
    if not path or not os.path.exists(path):
        raise RuntimeError("segmenter vad: the VAD model (kind vad in model_manifest.json) is not set up")
    vc = sherpa_onnx.VadModelConfig()
    vc.silero_vad.model = path
    vc.silero_vad.threshold = float(cfg["threshold"])
    vc.silero_vad.min_silence_duration = float(cfg["min_silence"])
    vc.silero_vad.min_speech_duration = float(cfg["min_speech"])
    vc.silero_vad.max_speech_duration = float(cfg["max_speech"])
    vc.sample_rate = SR
    vc.num_threads = 1
    v = sherpa_onnx.VoiceActivityDetector(vc, buffer_size_in_seconds=120)
    out = []
    w = 512
    for i in range(0, len(x), w):
        v.accept_waveform(np.ascontiguousarray(x[i:i + w], dtype=np.float32))
        while not v.empty():
            out.append((int(v.front.start), np.array(v.front.samples, np.float32)))
            v.pop()
    v.flush()
    while not v.empty():
        out.append((int(v.front.start), np.array(v.front.samples, np.float32)))
        v.pop()
    return out, level_stats(x)


def cut_pieces(x, sherpa_onnx=None):
    if SEGMENTER.get("kind") == "vad":
        return make_segments_vad(x, sherpa_onnx)
    return make_segments(x)


# ============================================================ recognition worker
def hms(t):
    t = max(0, int(round(t)))
    return f"{t // 3600:02d}:{t % 3600 // 60:02d}:{t % 60:02d}"


def bg_run():
    st = jload(p("setup_state.json"), {}) or {}
    rs = jload(p("run_state.json"), {}) or {}
    attempt = dict(pid=os.getpid(), started=now(), stage="import")
    rs.setdefault("attempts", []).append(attempt)
    rs.update(state="running", pid=os.getpid(), error=None)
    jsave(p("run_state.json"), rs)

    def save():
        jsave(p("run_state.json"), rs)

    try:
        t0 = time.monotonic()
        import numpy as np
        import sherpa_onnx
        attempt["import_s"] = round(time.monotonic() - t0, 3)
        rs["versions"] = dict(
            python=platform.python_version(), platform=platform.platform(),
            numpy=np.__version__, sherpa_onnx=getattr(sherpa_onnx, "__version__", "?"),
            sherpa_onnx_file=sherpa_onnx.__file__, cpu_count=os.cpu_count(), num_threads=NUM_THREADS,
            model=MANIFEST.get("name"), segmenter=SEGMENTER.get("kind"))
        log("run", f"import OK sherpa_onnx {rs['versions']['sherpa_onnx']} numpy {np.__version__} ({attempt['import_s']}s)")
        attempt["stage"] = "load"
        save()
        md = p("model")
        j = lambda n: os.path.join(md, n)  # noqa: E731
        cwd = os.getcwd()
        os.chdir(md)  # external data (encoder.data) is resolved next to the encoder
        t0 = time.monotonic()
        rc = RECOGNIZER
        rec = sherpa_onnx.OfflineRecognizer.from_transducer(
            encoder=j(rc["encoder"]), decoder=j(rc["decoder"]), joiner=j(rc["joiner"]),
            tokens=j(rc["tokens"]), num_threads=NUM_THREADS, model_type=rc["model_type"], feature_dim=int(rc["feature_dim"]),
            decoding_method="greedy_search")
        os.chdir(cwd)
        attempt["load_s"] = round(time.monotonic() - t0, 3)
        attempt["mem_after_load"] = proc_status()
        log("run", f"load OK {attempt['load_s']}s {attempt['mem_after_load'].get('VmHWM', '')}")
        attempt["stage"] = "warmup"
        save()
        t0 = time.monotonic()
        s = rec.create_stream()
        s.accept_waveform(SR, np.zeros(SR, np.float32))  # same 1 s warm-up as meeting-file App._load
        rec.decode_stream(s)
        attempt["warmup_s"] = round(time.monotonic() - t0, 3)
        attempt["stage"] = "decode"
        save()
        done = {}
        if os.path.exists(p("part.jsonl")):
            with open(p("part.jsonl"), encoding="utf-8") as f:
                for line in f:
                    try:
                        r = json.loads(line)
                        done[(r["seg"], r["i"])] = r
                    except (json.JSONDecodeError, KeyError):
                        pass
        attempt["resumed_from"] = len(done)
        segs = st.get("segments") or []
        total_audio = 0.0
        rs["pieces"] = {}
        for sg in segs:
            x = read_wav(sg["wav"])
            total_audio += len(x) / SR
            pieces, agc = cut_pieces(x, sherpa_onnx)
            rs["pieces"][sg["id"]] = dict(count=len(pieces), agc=agc)
            for i, (pos, a) in enumerate(pieces):
                if (sg["id"], i) in done:
                    continue
                t0 = time.monotonic()
                s = rec.create_stream()
                s.accept_waveform(SR, np.ascontiguousarray(a, dtype=np.float32))
                rec.decode_stream(s)
                dec = time.monotonic() - t0
                r = dict(seg=sg["id"], i=i, start=round(sg["start"] + pos / SR, 3), end=round(sg["start"] + (pos + len(a)) / SR, 3),
                         local_start=round(pos / SR, 3), local_end=round((pos + len(a)) / SR, 3),
                         decode_s=round(dec, 3), text=s.result.text.strip(), attempt=len(rs["attempts"]))
                with open(p("part.jsonl"), "a", encoding="utf-8") as f:
                    f.write(json.dumps(r, ensure_ascii=False) + "\n")
                    f.flush()
                    os.fsync(f.fileno())
                done[(sg["id"], i)] = r
                rs["progress"] = f"{sg['id']} {i + 1}/{len(pieces)} pieces"
                save()
                log("run", f"{sg['id']} piece {i} {r['start']}-{r['end']}s decode {r['decode_s']}s chars {len(r['text'])}")
        attempt["mem_end"] = proc_status()
        attempt["stage"] = "done"
        overlap = st.get("overlap")
        written = []
        for sg in segs:
            rows = sorted([r for (sid, _), r in done.items() if sid == sg["id"]], key=lambda r: r["i"])
            name = f"transcript_{sg['id']}.txt"
            end = sg["start"] + sg["dur"]
            head = f"# segment {sg['id']}  range {hms(sg['start'])}-{hms(end)} ({sg['start']:.3f}-{end:.3f} s)  overlap {overlap if overlap is not None else '?'} s"
            with open(p(name), "w", encoding="utf-8") as f:
                f.write(head + "\n")
                for r in rows:
                    f.write(f"[{hms(r['start'])}-{hms(r['end'])}] {r['text']}\n")
            written.append(name)
        dec_total = sum(r["decode_s"] for r in done.values())
        hwm = [kb((a.get("mem_end") or {}).get("VmHWM")) for a in rs.get("attempts", [])]
        hwm = [h for h in hwm if h]
        rs["result"] = dict(segments=len(segs), pieces=len(done), decode_total_s=round(dec_total, 3),
                            vm_hwm_kb=max(hwm) if hwm else None,
                            audio_s=round(total_audio, 3), rtf_decode=round(dec_total / total_audio, 4) if total_audio else None,
                            load_s=attempt["load_s"], transcripts=written)
        rs.update(state="done", finished=now())
        save()
        log("run", "RUN DONE")
    except BaseException as e:  # noqa: BLE001
        attempt["mem_at_error"] = proc_status()
        rs.update(state="failed", error=f"stage={attempt.get('stage')} {type(e).__name__}: {e}",
                  traceback=traceback.format_exc()[-3000:])
        save()
        log("run", "RUN FAILED " + rs["error"])


def cmd_run():
    st = jload(p("setup_state.json"), {}) or {}
    if st.get("state") != "done":
        print(f"setup is not DONE yet. Run: python3 {SELF} status")
        return
    rs = jload(p("run_state.json"), {}) or {}
    if rs.get("state") == "running" and pid_alive(rs.get("pid")):
        print(f"run is already going (pid {rs['pid']}). Check with: python3 {SELF} status")
        return
    if rs.get("state") == "done":
        print(f"run already DONE. Next: python3 {SELF} report")
        return
    rs["state"] = "starting"
    jsave(p("run_state.json"), rs)
    pid = spawn("_run")
    print(f"{now()} recognition started in background (pid {pid}). Wait ~60 s, then: python3 {SELF} status")


# ============================================================ status / report
def tail(path, n=6):
    try:
        with open(path, encoding="utf-8", errors="replace") as f:
            return f.read().splitlines()[-n:]
    except FileNotFoundError:
        return []


def cmd_status():
    st = jload(p("setup_state.json"), {}) or {}
    rs = jload(p("run_state.json"), {}) or {}
    print(f"{now()} allin T status")
    s_state = st.get("state", "not started")
    if s_state == "running" and not pid_alive(st.get("pid")):
        s_state = "DEAD (process gone before finishing)"
    print(f"SETUP: {s_state}" + (f"  error: {st.get('error')}" if st.get("error") else ""))
    for k, v in (st.get("steps") or {}).items():
        print(f"  {'OK' if v['ok'] else 'NG'} {k}  {v['info']}")
    r_state = rs.get("state", "not started")
    if r_state == "running" and not pid_alive(rs.get("pid")):
        r_state = "DEAD (process gone before finishing)"
    print(f"RUN: {r_state}" + (f"  {rs.get('progress', '')}" if rs.get("progress") else "")
          + (f"  error: {rs.get('error')}" if rs.get("error") else ""))
    for line in tail(p("run.log"), 4):
        print("  " + line)
    if st.get("reason") == "model_mismatch":
        nxt = f"STOP (model_mismatch, do not retry): python3 {SELF} report"
    elif s_state == "not started":
        nxt = f"python3 {SELF} setup <upload dir>"
    elif s_state in ("starting", "running"):
        nxt = "wait 30 s, then status again"
    elif s_state != "done":
        nxt = (f"setup again (finished steps are skipped): python3 {SELF} setup"
               if (st.get("attempts", 0) < 3) else f"STOP: python3 {SELF} report (setup failed 3 times)")
    elif r_state == "not started":
        nxt = f"python3 {SELF} run"
    elif r_state in ("starting", "running"):
        nxt = "wait 30 s, then status again"
    elif r_state == "done":
        nxt = f"python3 {SELF} report"
    else:
        nxt = (f"run again (resumes after the last finished piece): python3 {SELF} run"
               if len(rs.get("attempts", [])) < 3 else f"STOP: python3 {SELF} report (run failed 3 times)")
    print("NEXT: " + nxt)


def write_partial(st, rs):
    """failure policy T5: when the run gave up, write the segments that are complete (all pieces decoded) and the ones that
    stopped part way (with how far in the heading). Returns (written names, {seg: 'partial'|'missing'})."""
    done = {}
    if os.path.exists(p("part.jsonl")):
        with open(p("part.jsonl"), encoding="utf-8") as f:
            for line in f:
                try:
                    r = json.loads(line)
                    done[(r["seg"], r["i"])] = r
                except (json.JSONDecodeError, KeyError):
                    pass
    overlap = st.get("overlap")
    written, state = [], {}
    for sg in st.get("segments") or []:
        rows = sorted([r for (sid, _), r in done.items() if sid == sg["id"]], key=lambda r: r["i"])
        count = ((rs.get("pieces") or {}).get(sg["id"]) or {}).get("count")
        if not rows and count != 0:  # count 0 = cut into no pieces (silence under VAD): complete and empty
            state[sg["id"]] = "missing"
            continue
        end = sg["start"] + sg["dur"]
        complete = count is not None and len(rows) == count
        head = f"# segment {sg['id']}  range {hms(sg['start'])}-{hms(end)} ({sg['start']:.3f}-{end:.3f} s)  overlap {overlap if overlap is not None else '?'} s"
        if not complete and rows:
            head += f"  partial: transcribed up to {hms(rows[-1]['end'])}"
            state[sg["id"]] = "partial"
        name = f"transcript_{sg['id']}.txt"
        with open(p(name), "w", encoding="utf-8") as f:
            f.write(head + "\n")
            for r in rows:
                f.write(f"[{hms(r['start'])}-{hms(r['end'])}] {r['text']}\n")
        written.append(name)
    return written, state


def segment_stats(rs):
    """failure policy T8: characters recognised and low-level events per segment, so that 0 characters can be told apart."""
    chars = {}
    if os.path.exists(p("part.jsonl")):
        with open(p("part.jsonl"), encoding="utf-8") as f:
            for line in f:
                try:
                    r = json.loads(line)
                    chars[r["seg"]] = chars.get(r["seg"], 0) + len(r.get("text") or "")
                except (json.JSONDecodeError, KeyError):
                    pass
    out = {}
    for sid, pc in (rs.get("pieces") or {}).items():
        out[sid] = {"chars": chars.get(sid, 0), "low_level_events": ((pc or {}).get("agc") or {}).get("low_level_events")}
    return out


def cmd_report():
    st = jload(p("setup_state.json"), {}) or {}
    rs = jload(p("run_state.json"), {}) or {}
    res = rs.get("result") or {}
    if st.get("reason") == "model_mismatch":
        print("ALLIN-T-FAIL " + json.dumps({"reason": "model_mismatch", "file": st.get("file"), "kind": st.get("kind") or "sha"}, ensure_ascii=True))
        return
    partial_state = {}
    if rs.get("state") != "done" and st.get("state") == "done" and len(rs.get("attempts", [])) >= 3:
        names, partial_state = write_partial(st, rs)
        if names:
            res = dict(res, transcripts=names, segments=len(st.get("segments") or []))
            rs = dict(rs, state="done")
    if rs.get("state") != "done":
        stage = "setup" if st.get("state") != "done" else "run"
        err = (st.get("error") if stage == "setup" else rs.get("error")) or "not finished"
        fail = {"reason": stage + "_failed", "detail": re.sub(r"[^ -~]", "?", err)[:160]}
        if stage == "setup" and st.get("kind"):
            fail["kind"] = st.get("kind")
        print("ALLIN-T-FAIL " + json.dumps(fail, ensure_ascii=True))
        return
    out_dir = OUT_DIR if os.path.isdir(os.path.dirname(OUT_DIR)) else W
    os.makedirs(out_dir, exist_ok=True)
    outs = []
    for name in res.get("transcripts", []):
        shutil.copyfile(p(name), os.path.join(out_dir, name))
        with open(os.path.join(out_dir, name), "rb") as f:
            data = f.read()
        outs.append({"name": name, "bytes": len(data), "sha256": hashlib.sha256(data).hexdigest()})
    v = rs.get("versions") or {}
    marker = {"outputs": outs, "segments": res.get("segments"), "pieces": res.get("pieces"),
              "load_s": res.get("load_s"), "rtf": res.get("rtf_decode"), "sherpa_onnx": v.get("sherpa_onnx"),
              "model": v.get("model"), "segmenter": v.get("segmenter"), "decode_s": res.get("decode_total_s"), "audio_s": res.get("audio_s"),
              "vm_hwm_kb": res.get("vm_hwm_kb")}
    if partial_state:
        marker["partial"] = sorted(k for k, v2 in partial_state.items() if v2 == "partial")
        marker["missing"] = sorted(k for k, v2 in partial_state.items() if v2 == "missing")
    if st.get("audio_missing"):
        marker["missing_audio"] = st.get("audio_missing")
    marker["segment_stats"] = segment_stats(rs)
    print("ALLIN-T-DONE " + json.dumps(marker, ensure_ascii=True))


SELF = os.path.abspath(__file__)


def main():
    a = sys.argv[1:]
    if not a:
        print(__doc__)
        return
    c = a[0]
    if c == "setup":
        hint, overlap = None, None
        rest = a[1:]
        if "--overlap" in rest:
            k = rest.index("--overlap")
            overlap = float(rest[k + 1])
            rest = rest[:k] + rest[k + 2:]
        expect = None
        if "--expect" in rest:
            k = rest.index("--expect")
            expect = [x for x in rest[k + 1].split(",") if x]
            rest = rest[:k] + rest[k + 2:]
        hint = rest[0] if rest else None
        cmd_setup(hint, overlap, expect)
    elif c == "_setup":
        bg_setup()
    elif c == "run":
        cmd_run()
    elif c == "_run":
        bg_run()
    elif c == "status":
        cmd_status()
    elif c == "report":
        cmd_report()
    else:
        print(__doc__)


if __name__ == "__main__":
    main()
