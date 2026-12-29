"""
PowerPoint -> Video (fast)  v3    Windows + desktop PowerPoint + ffmpeg

Step 1  MERGE AUDIO   one audio file per slide is embedded into a COPY of your
                      presentation (slide timings are set from the audio length)
Step 2  EXPORT VIDEO  PowerPoint saves each slide as an image, the narration and
                      timings are read from the file, ffmpeg builds the MP4

Install:  pip install pywin32 PySide6      ffmpeg.exe next to this script is fine
GUI:      python pptx_fast.py
CLI:      python pptx_fast.py in.pptx out.mp4
          python pptx_fast.py --batch in_folder out_folder --workers 2
          python pptx_fast.py merge deck.pptx audio_folder [-o out.pptx] [--export out.mp4]

Limits: slides are shown as static images (no animations / transitions / video).
"""
import argparse
import json
import logging
import os
import posixpath
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import wave
import xml.etree.ElementTree as ET
import zipfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path
from string import Template

log = logging.getLogger("pptx_fast")

NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
AUDIO_EXT = {".wav", ".m4a", ".mp3", ".wma", ".aac", ".ogg", ".flac", ".mka"}
INPUT_AUDIO_EXT = {".mp3", ".wav", ".m4a", ".wma", ".aac", ".ogg", ".oga", ".opus",
                   ".flac", ".mka", ".amr", ".aif", ".aiff", ".ac3", ".caf", ".wv",
                   ".mp4", ".m4v", ".mov", ".3gp", ".mkv", ".webm", ".mpga", ".mp2"}
VIDEO_EXT = {".mp4", ".m4v", ".mov", ".mkv", ".avi", ".webm", ".wmv"}
POWERPOINT_AUDIO_EXT = {".mp3", ".wav", ".m4a", ".wma"}
NOWIN = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0

FFMPEG_PATH = None  # set from the Settings tab / --ffmpeg


def set_ffmpeg_path(p):
    global FFMPEG_PATH
    FFMPEG_PATH = str(p) if p else None


def find_ffmpeg():
    """User-chosen path, then PATH, then next to this script."""
    if FFMPEG_PATH and Path(FFMPEG_PATH).exists():
        return str(FFMPEG_PATH)
    found = shutil.which("ffmpeg")
    if found:
        return found
    here = Path(__file__).resolve().parent
    for cand in (here / "ffmpeg.exe", here / "ffmpeg" / "bin" / "ffmpeg.exe",
                 here / "bin" / "ffmpeg.exe"):
        if cand.exists():
            return str(cand)
    return None


# ---------------------------------------------------------------------------
# Settings (saved as JSON in your home folder)
# ---------------------------------------------------------------------------
SETTINGS_FILE = Path.home() / ".pptx_fast_settings.json"
DEFAULT_SETTINGS = {
    "theme": "light", "animations": True, "ui_scale": "auto",
    "ffmpeg_path": "", "video_dir": "", "deck_dir": "",
    "height": 1080, "fps": 10, "silent_sec": 5.0, "workers": 1,
    "preset": "veryfast", "crf": 23, "restart_every": 50,
    "audio_quality": "balanced", "audio_convert": "smart",
    "match_mode": "order", "skip_hidden": False, "pad_sec": 0.5,
    "replace_audio": True, "set_timings": True, "merge_output": "pptx",
}


def _coerce(default, v):
    if isinstance(default, bool):
        return v if isinstance(v, bool) else default
    if isinstance(default, int):
        return int(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else default
    if isinstance(default, float):
        return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else default
    return v if isinstance(v, str) else default


def load_settings(path=None):
    s = dict(DEFAULT_SETTINGS)
    try:
        data = json.loads(Path(path or SETTINGS_FILE).read_text(encoding="utf-8"))
        for k, v in data.items():
            if k in s:
                s[k] = _coerce(DEFAULT_SETTINGS[k], v)
        if "merge_output" not in data and data.get("auto_export") is True:
            s["merge_output"] = "both"          # setting from version 2
    except Exception:
        pass
    return s


def save_settings(s, path=None):
    try:
        Path(path or SETTINGS_FILE).write_text(
            json.dumps(s, indent=2, ensure_ascii=False), encoding="utf-8")
        return True
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Data classes
# ---------------------------------------------------------------------------
@dataclass
class Result:
    index: int
    pptx: Path
    success: bool
    message: str = ""
    video: Path = None
    size_bytes: int = 0
    elapsed_s: float = 0.0


@dataclass
class SlideInfo:
    idx: int
    hidden: bool
    audio: Path
    adv: float  # seconds from recorded timing, or None


@dataclass
class DeckInfo:
    n: int
    hidden: list
    has_audio: list


@dataclass
class MergeResult:
    success: bool
    message: str = ""
    out: Path = None
    matched: int = 0
    slides: int = 0
    warnings: list = field(default_factory=list)
    elapsed_s: float = 0.0


# ---------------------------------------------------------------------------
# Reading a .pptx (slides, narration, timings)
# ---------------------------------------------------------------------------
def _rels(z, part):
    d, n = posixpath.split(part)
    rp = posixpath.join(d, "_rels", n + ".rels")
    try:
        root = ET.fromstring(z.read(rp))
    except KeyError:
        return []
    return [(r.get("Id"), r.get("Type") or "", r.get("Target") or "",
             r.get("TargetMode")) for r in root.findall(f"{{{NS_REL}}}Relationship")]


def _resolve(base_part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def _slide_parts(z):
    pres_part = "ppt/presentation.xml"
    proot = ET.fromstring(z.read(pres_part))
    rid_map = {rid: _resolve(pres_part, tgt)
               for rid, _t, tgt, _m in _rels(z, pres_part)}
    order = []
    for sid in proot.iter(f"{{{NS_P}}}sldId"):
        rid = sid.get(f"{{{NS_R}}}id")
        if rid in rid_map:
            order.append(rid_map[rid])
    return order


def _slide_audio_target(z, part, names):
    for _rid, typ, tgt, mode in _rels(z, part):
        if mode == "External":
            continue
        if typ.rsplit("/", 1)[-1].lower() not in ("audio", "media"):
            continue
        target = _resolve(part, tgt)
        if target in names and posixpath.splitext(target)[1].lower() in AUDIO_EXT:
            return target
    return None


def _is_hidden(raw):
    return re.search(r'<p:sld\b[^>]*\bshow="0"', raw) is not None


def parse_deck(pptx, workdir):
    """SlideInfo per slide (in order); narration is extracted to workdir."""
    infos = []
    with zipfile.ZipFile(pptx) as z:
        names = set(z.namelist())
        for idx, part in enumerate(_slide_parts(z), 1):
            raw = z.read(part).decode("utf-8", "replace")
            m = re.search(r'advTm="(\d+)"', raw)
            adv = int(m.group(1)) / 1000.0 if m else None
            audio = None
            target = _slide_audio_target(z, part, names)
            if target:
                ext = posixpath.splitext(target)[1].lower()
                audio = Path(workdir) / f"audio_{idx:04d}{ext}"
                audio.write_bytes(z.read(target))
            infos.append(SlideInfo(idx, _is_hidden(raw), audio, adv))
    return infos


def inspect_deck(pptx):
    """Slide count, hidden flags and 'already has audio' flags (no PowerPoint needed)."""
    try:
        with zipfile.ZipFile(pptx) as z:
            names = set(z.namelist())
            hidden, has_audio = [], []
            for part in _slide_parts(z):
                raw = z.read(part).decode("utf-8", "replace")
                hidden.append(_is_hidden(raw))
                has_audio.append(_slide_audio_target(z, part, names) is not None)
    except (zipfile.BadZipFile, KeyError, ET.ParseError):
        raise ValueError("This is not a valid .pptx / .pptm file "
                         "(old .ppt files must be re-saved as .pptx)")
    return DeckInfo(len(hidden), hidden, has_audio)


# ---------------------------------------------------------------------------
# Matching audio files to slides
# ---------------------------------------------------------------------------
def natural_key(p):
    """Sort 2 before 10 (also works with Arabic-Indic digits)."""
    s = Path(p).name.lower()
    return [int(t) if t.isdigit() else t for t in re.split(r"(\d+)", s)]


def format_ranges(nums):
    nums = sorted(nums)
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(str(nums[i]) if i == j else f"{nums[i]}-{nums[j]}")
        i = j + 1
    return ", ".join(out)


def list_audio_files(inputs):
    """Audio files from a mix of files and folders, naturally sorted, no duplicates."""
    found, seen = [], set()
    for p in map(Path, inputs):
        if p.is_dir():
            cands = [c for c in p.iterdir()
                     if c.is_file() and c.suffix.lower() in INPUT_AUDIO_EXT]
        elif p.is_file() and p.suffix.lower() in INPUT_AUDIO_EXT:
            cands = [p]
        else:
            cands = []
        for c in cands:
            key = os.path.normcase(str(c))
            if key not in seen:
                seen.add(key)
                found.append(c)
    found.sort(key=natural_key)
    return found


def match_audio(files, n_slides, hidden=None, mode="order", skip_hidden=False):
    """Returns ({slide_number: audio_path}, [warnings]).
    mode 'order'  : 1st file -> slide 1, 2nd -> slide 2 ...
    mode 'number' : the LAST number in the file name is the slide number."""
    warnings, mapping = [], {}
    hidden = list(hidden) if hidden else [False] * n_slides
    if mode == "number":
        for f in files:
            nums = re.findall(r"\d+", f.stem)
            if not nums:
                warnings.append(f"'{f.name}' has no number in its name, skipped")
                continue
            k = int(nums[-1])
            if k < 1 or k > n_slides:
                warnings.append(f"'{f.name}': the deck has no slide {k} "
                                f"({n_slides} slides)")
            elif k in mapping:
                warnings.append(f"'{f.name}': slide {k} already uses "
                                f"'{mapping[k].name}', skipped")
            else:
                mapping[k] = f
    else:
        slides = [i for i in range(1, n_slides + 1)
                  if not (skip_hidden and hidden[i - 1])]
        for slide, f in zip(slides, files):
            mapping[slide] = f
        if len(files) > len(slides):
            extra = files[len(slides):]
            warnings.append(f"{len(extra)} extra audio file(s) after the last slide "
                            f"were ignored (first: '{extra[0].name}')")
    silent = [i for i in range(1, n_slides + 1) if i not in mapping
              and not (skip_hidden and hidden[i - 1])]
    if mapping and silent:
        warnings.append(f"No audio for slide(s): {format_ranges(silent)}")
    return mapping, warnings


# ---------------------------------------------------------------------------
# ffmpeg helpers
# ---------------------------------------------------------------------------
def media_duration(ffmpeg, path):
    p = subprocess.run([ffmpeg, "-hide_banner", "-i", str(path)],
                       capture_output=True, text=True, encoding="utf-8",
                       errors="replace", creationflags=NOWIN)
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", p.stderr)
    if not m:
        return None
    return int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3))


def audio_duration(path, ffmpeg=None):
    """Seconds, or None when it cannot be read (PowerPoint is asked later)."""
    path = Path(path)
    if path.suffix.lower() == ".wav":
        try:
            with wave.open(str(path)) as w:
                return w.getnframes() / float(w.getframerate())
        except Exception:
            pass
    ffmpeg = ffmpeg or find_ffmpeg()
    return media_duration(ffmpeg, path) if ffmpeg else None


def _run(cmd):
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", creationflags=NOWIN)
    if p.returncode != 0:
        raise RuntimeError("ffmpeg failed: " + p.stderr.strip()[-400:])


# ---------------------------------------------------------------------------
# Audio: probing, conversion to a PowerPoint-friendly format, size profiles
# ---------------------------------------------------------------------------
# kbps and channel count of the AAC audio written into slides and videos.
AUDIO_PROFILES = {
    "small":    dict(kbps=40, channels=1, label="Small (40 kbps, mono)"),
    "balanced": dict(kbps=64, channels=1, label="Balanced (64 kbps, mono)"),
    "high":     dict(kbps=96, channels=1, label="High (96 kbps, mono)"),
    "original": dict(kbps=128, channels=2, label="Highest (128 kbps, stereo)"),
}
AUDIO_CONVERT_MODES = {
    "smart":  "Only when needed",
    "always": "Always (smallest)",
    "never":  "Never (use as they are)",
}
# codec name (as printed by ffmpeg) -> the extension PowerPoint accepts for it
_NATIVE = {"mp3": ".mp3", "aac": ".m4a", "wmav2": ".wma", "wmav1": ".wma",
           "wmapro": ".wma", "pcm_s16le": ".wav", "pcm_u8": ".wav",
           "pcm_s24le": ".wav", "pcm_s32le": ".wav", "pcm_f32le": ".wav"}


def audio_profile(name):
    return AUDIO_PROFILES.get(name, AUDIO_PROFILES["balanced"])


def probe_audio(ffmpeg, path):
    """What is really inside the file. {} when it cannot be read.

    keys: codec, rate, channels, kbps, has_video, duration
    """
    try:
        p = subprocess.run([ffmpeg, "-hide_banner", "-i", str(path)],
                           capture_output=True, text=True, encoding="utf-8",
                           errors="replace", creationflags=NOWIN)
    except Exception:
        return {}
    info = {"codec": None, "rate": None, "channels": None, "kbps": None,
            "has_video": False, "duration": None}
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", p.stderr)
    if m:
        info["duration"] = int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3])
    for line in p.stderr.splitlines():
        if "Stream #" not in line:
            continue
        # video streams that are only cover art do not count
        if " Video:" in line and "attached pic" not in line:
            info["has_video"] = True
        if " Audio:" in line and info["codec"] is None:
            body = line.split("Audio:", 1)[1]
            info["codec"] = body.split(",")[0].strip().split(" ")[0].lower()
            r = re.search(r"(\d+)\s*Hz", body)
            info["rate"] = int(r[1]) if r else None
            low = body.lower()
            info["channels"] = 1 if "mono" in low else 2 if "stereo" in low else None
            b = re.search(r"(\d+)\s*kb/s", body)
            info["kbps"] = int(b[1]) if b else None
    return info if info["codec"] else {}


def needs_conversion(info, path, mode="smart"):
    """Should this file be converted before it goes into a slide?"""
    if mode == "always":
        return True
    ext = Path(path).suffix.lower()
    if not info:                       # unreadable by ffmpeg: let PowerPoint try
        return ext not in POWERPOINT_AUDIO_EXT
    if info["has_video"]:
        return True                    # .mp4 / .mov: keep only the sound
    if mode == "never":
        return ext not in POWERPOINT_AUDIO_EXT
    native_ext = _NATIVE.get(info["codec"])
    if native_ext is None:
        return True                    # opus, vorbis, flac, ac3, amr ...
    if native_ext != ext:
        return True                    # AAC inside .mp3, .mp4 audio, ...
    if info["codec"] == "aac" and info["rate"] and info["rate"] < 16000:
        return True
    return False


def convert_audio(ffmpeg, src, dst, quality="balanced", copy_ok=False):
    """Write dst (.m4a): only the first audio track, no video.

    copy_ok: when the source is already AAC just copy the stream into .m4a.
    """
    prof = audio_profile(quality)
    cmd = [ffmpeg, "-y", "-hide_banner", "-loglevel", "error", "-i", str(src),
           "-map", "0:a:0", "-vn", "-sn", "-dn"]
    if copy_ok:
        cmd += ["-c:a", "copy"]
    else:
        cmd += ["-c:a", "aac", "-b:a", f"{prof['kbps']}k",
                "-ac", str(prof["channels"]), "-ar", "44100"]
    cmd += ["-movflags", "+faststart", str(dst)]
    _run(cmd)


def prepare_audio(ffmpeg, src, dst_dir, tag, mode="smart", quality="balanced"):
    """Return (path_to_use, converted, probe_info). Never changes the original."""
    info = probe_audio(ffmpeg, src) if ffmpeg else {}
    if not ffmpeg:
        return Path(src), False, info
    shrink = mode == "always"
    if not needs_conversion(info, src, mode):
        return Path(src), False, info
    dst = Path(dst_dir) / f"audio_{tag}.m4a"
    # already-AAC audio in another container is simply re-wrapped (instant)
    copy_ok = (info.get("codec") == "aac" and not shrink
               and (info.get("kbps") or 0) <= 160)
    try:
        convert_audio(ffmpeg, src, dst, quality, copy_ok)
    except RuntimeError:
        if not copy_ok:
            raise
        convert_audio(ffmpeg, src, dst, quality, False)
    info2 = probe_audio(ffmpeg, dst)
    return dst, True, info2 or info


# ---------------------------------------------------------------------------
# Video: one slide = one segment, then joined without re-encoding
# ---------------------------------------------------------------------------
def encode_segment(ffmpeg, png, audio, dur, out, fps, preset, crf,
                   kbps=64, channels=1):
    cmd = [ffmpeg, "-y", "-hide_banner", "-loglevel", "error",
           "-loop", "1", "-framerate", str(fps), "-i", str(png)]
    layout = "mono" if channels == 1 else "stereo"
    if audio:
        cmd += ["-i", str(audio)]
    else:
        cmd += ["-f", "lavfi", "-i", f"anullsrc=r=44100:cl={layout}"]
    cmd += ["-map", "0:v:0", "-map", "1:a:0",           # never pick a video track from the audio file
            "-t", f"{dur:.3f}",
            "-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2,format=yuv420p",
            "-af", f"aresample=44100,aformat=channel_layouts={layout},apad",
            "-c:v", "libx264", "-preset", preset, "-crf", str(crf),
            "-tune", "stillimage", "-r", str(fps),
            "-c:a", "aac", "-b:a", f"{kbps}k", "-ar", "44100", "-ac", str(channels),
            str(out)]
    _run(cmd)


def assemble_deck(ffmpeg, pngs, infos, out, work, fps=10, default_dur=5.0,
                  preset="veryfast", crf=23, seg_workers=2, progress=None,
                  cancel=lambda: False, quality="balanced", convert="smart",
                  notes=None):
    """pngs: {slide_index: png_path}. Returns (slides_used, slides_with_audio)."""
    notes = notes if notes is not None else []
    slides = [i for i in infos if not i.hidden and i.idx in pngs]
    if not slides:
        raise RuntimeError("No visible slides found")
    work = Path(work)
    prof = audio_profile(quality)
    segs = [work / f"seg_{i.idx:04d}.mp4" for i in slides]
    expected = [0.0] * len(slides)
    done = [0]
    lock = threading.Lock()

    def one(k):
        if cancel():
            raise InterruptedError("cancelled")
        info = slides[k]
        src = info.audio
        adur = None
        if src:
            try:
                src, _, _ = prepare_audio(ffmpeg, src, work, f"{info.idx:04d}",
                                          convert, quality)
            except RuntimeError as e:
                notes.append(f"Slide {info.idx}: audio skipped ({e})")
                src = None
            adur = media_duration(ffmpeg, src) if src else None
        dur = max(adur + 0.25, info.adv or 0) if adur else (info.adv or default_dur)
        expected[k] = dur
        encode_segment(ffmpeg, pngs[info.idx], src if adur else None, dur,
                       segs[k], fps, preset, crf, prof["kbps"], prof["channels"])
        with lock:
            done[0] += 1
            if progress:
                progress("Encoding slides", done[0], len(slides))

    with ThreadPoolExecutor(max_workers=max(1, seg_workers)) as ex:
        for f in [ex.submit(one, k) for k in range(len(slides))]:
            f.result()

    if progress:
        progress("Joining", len(slides), len(slides))
    lst = work / "list.txt"
    lst.write_text("".join(
        "file '%s'\n" % str(s).replace("\\", "/").replace("'", "'\\''")
        for s in segs), encoding="utf-8")
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    _run([ffmpeg, "-y", "-hide_banner", "-loglevel", "error", "-f", "concat",
          "-safe", "0", "-i", str(lst), "-c", "copy",
          "-movflags", "+faststart", str(out)])
    # self-check: a wrong total length is what "too fast / too slow" sounds like
    got, want = media_duration(ffmpeg, out), sum(expected)
    if got and want and abs(got - want) > max(1.0, want * 0.01):
        notes.append(f"Video length {got:.0f}s differs from the expected {want:.0f}s")
    return len(slides), sum(1 for i in slides if i.audio)


# ---------------------------------------------------------------------------
# Compressing a finished video
# ---------------------------------------------------------------------------
COMPRESS_LEVELS = {
    "light":  dict(crf=26, label="Light: keeps the original sound quality"),
    "normal": dict(crf=28, label="Normal: much smaller, same look and sound"),
    "max":    dict(crf=31, label="Smallest: low-bitrate sound, slightly softer"),
}


def compress_video(ffmpeg, src, dst, level="normal", quality=None, height=0,
                   progress=None, cancel=lambda: False):
    """Re-encode a video much smaller. Slides barely change, so the picture is
    cheap; most of the saving comes from compact audio. Returns (ok, message)."""
    src, dst = Path(src), Path(dst)
    lv = COMPRESS_LEVELS.get(level, COMPRESS_LEVELS["normal"])
    quality = quality or {"light": "high", "normal": "balanced", "max": "small"}[level]
    prof = audio_profile(quality)
    info = probe_audio(ffmpeg, src)
    total = (info.get("duration") if info else None) or media_duration(ffmpeg, src) or 0
    vf = "format=yuv420p"
    if height:
        vf = f"scale=-2:'min({int(height)},ih)',format=yuv420p"
    cmd = [ffmpeg, "-y", "-hide_banner", "-loglevel", "error", "-nostats",
           "-progress", "pipe:1", "-i", str(src),
           "-map", "0:v:0", "-map", "0:a:0?", "-vf", vf,
           "-c:v", "libx264", "-preset", "slow", "-crf", str(lv["crf"]),
           "-tune", "stillimage"]
    small_already = (info.get("codec") == "aac" and info.get("kbps")
                     and info["kbps"] <= prof["kbps"] * 1.15
                     and (info.get("channels") or 2) <= prof["channels"])
    if small_already:
        cmd += ["-c:a", "copy"]
    else:
        cmd += ["-c:a", "aac", "-b:a", f"{prof['kbps']}k",
                "-ac", str(prof["channels"]), "-ar", "44100"]
    cmd += ["-movflags", "+faststart", str(dst)]
    dst.parent.mkdir(parents=True, exist_ok=True)
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            text=True, encoding="utf-8", errors="replace",
                            creationflags=NOWIN)
    err = []
    threading.Thread(target=lambda: err.append(proc.stderr.read()),
                     daemon=True).start()
    for line in proc.stdout:
        if cancel():
            proc.kill()
            proc.wait()
            dst.unlink(missing_ok=True)
            raise InterruptedError("cancelled")
        if line.startswith("out_time_us=") or line.startswith("out_time_ms="):
            try:
                t = int(line.split("=")[1]) / 1e6
            except ValueError:
                continue
            if progress and total:
                progress("Compressing", min(t, total), total)
    proc.wait()
    if proc.returncode != 0 or not dst.exists():
        dst.unlink(missing_ok=True)
        raise RuntimeError("ffmpeg failed: " + ("".join(err)).strip()[-300:])
    return True, f"{src.stat().st_size / 1e6:.1f} MB → {dst.stat().st_size / 1e6:.1f} MB"


# ---------------------------------------------------------------------------
# PowerPoint (COM)
# ---------------------------------------------------------------------------
class PowerPointApp:
    """One PowerPoint process; create, use and close on the SAME thread."""

    def __init__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        self._pc = pythoncom
        self.app = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            self.app.DisplayAlerts = 1  # ppAlertsNone
        except Exception:
            pass
        self.count = 0

    def close(self):
        try:
            self.app.Quit()
        except Exception:
            pass
        self.app = None
        try:
            self._pc.CoUninitialize()
        except Exception:
            pass

    # ---- step 2: slide images ----
    def export_pngs(self, pptx, outdir, height, progress=None,
                    cancel=lambda: False):
        try:
            pres = self.app.Presentations.Open(str(pptx), True, False, False)
        except Exception:
            pres = self.app.Presentations.Open(str(pptx), True, False, True)
        try:
            sw = float(pres.PageSetup.SlideWidth)
            sh = float(pres.PageSetup.SlideHeight)
            h = int(height)
            w = int(round(h * sw / sh / 2) * 2)
            n = pres.Slides.Count
            pngs = {}
            for i in range(1, n + 1):
                if cancel():
                    raise InterruptedError("cancelled")
                p = Path(outdir) / f"slide_{i:04d}.png"
                pres.Slides(i).Export(str(p), "PNG", w, h)
                pngs[i] = p
                if progress:
                    progress("Rendering slides", i, n)
            return pngs
        finally:
            try:
                pres.Close()
            except Exception:
                pass

    # ---- step 1: embed audio ----
    def merge_audio(self, pptx, out_pptx, mapping, durations, pad=0.5,
                    replace_existing=True, set_timings=True, progress=None,
                    cancel=lambda: False, existing=None):
        """Opens the original READ-ONLY and saves the result under a new name."""
        fmt = 25 if str(out_pptx).lower().endswith(".pptm") else 24
        last = None
        for with_window in (False, True):   # some versions need a window
            pres = None
            try:
                pres = self.app.Presentations.Open(str(pptx), True, False, with_window)
                self._merge_into(pres, mapping, durations, pad, replace_existing,
                                 set_timings, progress, cancel, existing)
                if progress:
                    progress("Saving presentation", 1, 1)
                pres.SaveAs(str(out_pptx), fmt)
                return
            except InterruptedError:
                raise
            except Exception as e:
                last = e
            finally:
                if pres is not None:
                    try:
                        pres.Close()
                    except Exception:
                        pass
        raise last

    @staticmethod
    def _remove_audio(slide):
        for i in range(slide.Shapes.Count, 0, -1):
            try:
                s = slide.Shapes(i)
                if s.Type == 16 and s.MediaType == 2:   # msoMedia, sound
                    s.Delete()
            except Exception:
                pass

    @staticmethod
    def _autoplay(slide, shp):
        try:  # play automatically, together with the slide
            slide.TimeLine.MainSequence.AddEffect(shp, 83, 0, 2)
        except Exception:
            try:
                shp.AnimationSettings.PlaySettings.PlayOnEntry = True
            except Exception:
                pass
        try:
            shp.AnimationSettings.PlaySettings.HideWhileNotPlaying = True
        except Exception:
            pass

    def _merge_into(self, pres, mapping, durations, pad, replace_existing,
                    set_timings, progress, cancel, existing=None):
        sw = float(pres.PageSetup.SlideWidth)
        sh = float(pres.PageSetup.SlideHeight)
        n = pres.Slides.Count
        size = 36.0
        items = [(i, a) for i, a in sorted(mapping.items()) if i <= n]
        for k, (idx, audio) in enumerate(items, 1):
            if cancel():
                raise InterruptedError("cancelled")
            slide = pres.Slides(idx)
            # looking at every shape through COM is slow: only slides known to hold sound
            if replace_existing and (existing is None or idx in existing):
                self._remove_audio(slide)
            shp = slide.Shapes.AddMediaObject2(str(audio), False, True,
                                               sw - size - 12, sh - size - 12,
                                               size, size)
            try:
                shp.Name = f"Narration {idx}"
            except Exception:
                pass
            self._autoplay(slide, shp)
            dur = durations.get(idx)
            if not dur:
                try:
                    dur = float(shp.MediaFormat.Length) / 1000.0
                except Exception:
                    dur = None
            if set_timings and dur:
                t = slide.SlideShowTransition
                t.AdvanceOnTime = True
                t.AdvanceTime = float(dur) + float(pad)
            if progress:
                progress("Embedding audio", k, len(items))
        if set_timings:
            try:
                pres.SlideShowSettings.AdvanceMode = 2  # use slide timings
            except Exception:
                pass


# ---------------------------------------------------------------------------
# Step 1 driver
# ---------------------------------------------------------------------------
def _prepare_all(todo, work, ffmpeg, durations, convert, quality, warnings,
                 progress, cancel):
    """Convert / probe every matched audio file, several at a time."""
    prepared, durs, converted = {}, {}, [0]
    lock, done = threading.Lock(), [0]

    def one(item):
        slide, f = item
        if cancel():
            raise InterruptedError("cancelled")
        src, did, info = prepare_audio(ffmpeg, f, work, f"{slide:04d}",
                                       convert, quality) if ffmpeg else (f, False, {})
        d = durations.get(f) or (info or {}).get("duration") or audio_duration(src, ffmpeg)
        with lock:
            done[0] += 1
            converted[0] += did
            if progress:
                progress("Preparing audio", done[0], len(todo))
        return slide, src, d

    workers = max(1, min(4, (os.cpu_count() or 2)))
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = [ex.submit(one, it) for it in todo]
        for (slide, f), fu in zip(todo, futs):
            try:
                sl, src, d = fu.result()
            except InterruptedError:
                raise
            except Exception as e:
                warnings.append(f"'{f.name}' could not be read: {e}")
                continue
            if not ffmpeg and f.suffix.lower() not in POWERPOINT_AUDIO_EXT:
                warnings.append(f"'{f.name}' needs ffmpeg to convert, skipped")
                continue
            prepared[sl], durs[sl] = src, d
    return prepared, durs, converted[0]


def merge_deck(ppt, pptx, audio_inputs, out_pptx, ffmpeg=None, mode="order",
               skip_hidden=False, pad=0.5, replace_existing=True,
               set_timings=True, durations=None, progress=None,
               cancel=lambda: False, convert="smart", quality="balanced"):
    """Embed one audio file per slide into a copy of the presentation."""
    t0 = time.time()
    pptx, out = Path(pptx).resolve(), Path(out_pptx).resolve()
    work = None
    try:
        if os.path.normcase(str(pptx)) == os.path.normcase(str(out)):
            return MergeResult(False, "The output must be a different file "
                                      "(the original is never modified)")
        files = list_audio_files(audio_inputs)
        if not files:
            return MergeResult(False, "No audio files found")
        info = inspect_deck(pptx)
        if progress:
            progress("Matching audio to slides", 0, 1)
        mapping, warnings = match_audio(files, info.n, info.hidden, mode, skip_hidden)
        if not mapping:
            return MergeResult(False, "No audio file could be matched to a slide",
                               warnings=warnings, slides=info.n)
        work = Path(tempfile.mkdtemp(prefix="pptxmerge_"))
        prepared, durs, nconv = _prepare_all(
            sorted(mapping.items()), work, ffmpeg, durations or {}, convert,
            quality, warnings, progress, cancel)
        if not prepared:
            return MergeResult(False, "No usable audio files", warnings=warnings)
        out.parent.mkdir(parents=True, exist_ok=True)
        existing = {i + 1 for i, h in enumerate(info.has_audio) if h}
        ppt.merge_audio(pptx, out, prepared, durs, pad, replace_existing,
                        set_timings, progress, cancel, existing)
        after = inspect_deck(out)       # verify what PowerPoint really saved
        ok = sum(1 for s in prepared if s <= after.n and after.has_audio[s - 1])
        if ok < len(prepared):
            warnings.append(f"PowerPoint saved the file, but only {ok} of "
                            f"{len(prepared)} slides contain audio")
        if nconv:
            warnings.append(f"{nconv} audio file(s) were converted to a PowerPoint-friendly format")
        ppt.count += 1
        return MergeResult(True, f"{ok} of {info.n} slides now have audio",
                           out, ok, info.n, warnings, time.time() - t0)
    except InterruptedError:
        return MergeResult(False, "cancelled", elapsed_s=time.time() - t0)
    except Exception as e:
        return MergeResult(False, f"{type(e).__name__}: {e}",
                           elapsed_s=time.time() - t0)
    finally:
        if work:
            shutil.rmtree(work, ignore_errors=True)


def merge_deck_to_video(ppt, pptx, audio_inputs, out_mp4, ffmpeg, mode="order",
                        skip_hidden=False, pad=0.5, replace_existing=True,
                        set_timings=True, durations=None, progress=None,
                        cancel=lambda: False, convert="smart", quality="balanced",
                        height=1080, fps=10, default_dur=5.0, preset="veryfast",
                        crf=23, seg_workers=2):
    """Fast path: audio files + slide pictures -> video, no PowerPoint merge/save."""
    t0 = time.time()
    pptx, out = Path(pptx).resolve(), Path(out_mp4).resolve()
    work = Path(tempfile.mkdtemp(prefix="pptxdirect_"))
    try:
        files = list_audio_files(audio_inputs)
        if not files:
            return MergeResult(False, "No audio files found")
        info = inspect_deck(pptx)
        mapping, warnings = match_audio(files, info.n, info.hidden, mode, skip_hidden)
        if not mapping:
            return MergeResult(False, "No audio file could be matched to a slide",
                               warnings=warnings, slides=info.n)
        prepared, durs, nconv = _prepare_all(
            sorted(mapping.items()), work, ffmpeg, durations or {}, convert,
            quality, warnings, progress, cancel)
        infos = parse_deck(pptx, work)
        for si in infos:
            if si.idx in prepared:
                si.audio = prepared[si.idx]
                d = durs.get(si.idx)
                si.adv = (d + pad) if (set_timings and d) else None
            elif replace_existing and si.idx in mapping:
                si.audio = None
        pngs = ppt.export_pngs(pptx, work, height, progress, cancel)
        used, with_audio = assemble_deck(
            ffmpeg, pngs, infos, out, work, fps, default_dur, preset, crf,
            seg_workers, progress, cancel, quality, "never", warnings)
        ppt.count += 1
        return MergeResult(True, f"{used} slides, {with_audio} with narration",
                           out, len(prepared), info.n, warnings, time.time() - t0)
    except InterruptedError:
        return MergeResult(False, "cancelled", elapsed_s=time.time() - t0)
    except Exception as e:
        return MergeResult(False, f"{type(e).__name__}: {e}",
                           elapsed_s=time.time() - t0)
    finally:
        shutil.rmtree(work, ignore_errors=True)


# ---------------------------------------------------------------------------
# Step 2 driver
# ---------------------------------------------------------------------------
def convert_deck(ppt, pptx, out, ffmpeg, index=0, height=1080, fps=10,
                 default_dur=5.0, preset="veryfast", crf=23, seg_workers=2,
                 progress=None, cancel=lambda: False, quality="balanced",
                 convert="smart", **_):
    t0 = time.time()
    pptx = Path(pptx).resolve()
    out = Path(out).resolve()
    work = Path(tempfile.mkdtemp(prefix="pptxfast_"))
    try:
        infos = parse_deck(pptx, work)
        pngs = ppt.export_pngs(pptx, work, height, progress, cancel)
        if len(pngs) != len(infos):
            log.warning("%s: PowerPoint has %d slides, file lists %d",
                        pptx.name, len(pngs), len(infos))
        notes = []
        used, with_audio = assemble_deck(
            ffmpeg, pngs, infos, out, work, fps, default_dur, preset, crf,
            seg_workers, progress, cancel, quality, convert, notes)
        ppt.count += 1
        msg = f"{used} slides, {with_audio} with narration"
        if notes:
            msg += "  (" + "; ".join(notes[:2]) + ")"
        if with_audio == 0:
            msg += " (WARNING: no narration found)"
        return Result(index, pptx, True, msg, out, out.stat().st_size,
                      time.time() - t0)
    except InterruptedError:
        return Result(index, pptx, False, "cancelled", elapsed_s=time.time() - t0)
    except Exception as e:
        return Result(index, pptx, False, f"{type(e).__name__}: {e}",
                      elapsed_s=time.time() - t0)
    finally:
        shutil.rmtree(work, ignore_errors=True)


def run_batch(decks, output_dir, ffmpeg, workers=1, restart_every=50,
              on_result=None, on_start=None, on_progress=None,
              cancel_flag=lambda: False, **opts):
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    q = queue.Queue()
    for i, d in enumerate(decks):
        q.put((i, Path(d)))
    results, lock = [], threading.Lock()

    def worker():
        ppt = None
        try:
            while not cancel_flag():
                try:
                    i, deck = q.get_nowait()
                except queue.Empty:
                    break
                if on_start:
                    on_start(i, deck)
                try:
                    if ppt is None or (restart_every and ppt.count >= restart_every):
                        if ppt:
                            ppt.close()
                        ppt = PowerPointApp()
                    cb = (lambda st, d, t, i=i: on_progress(i, st, d, t)) \
                        if on_progress else None
                    r = convert_deck(ppt, deck, output_dir / (deck.stem + ".mp4"),
                                     ffmpeg, index=i, progress=cb,
                                     cancel=cancel_flag, **opts)
                except Exception as e:
                    r = Result(i, deck, False, f"{type(e).__name__}: {e}")
                    if ppt:
                        ppt.close()
                    ppt = None
                with lock:
                    results.append(r)
                if on_result:
                    on_result(r)
        finally:
            if ppt:
                ppt.close()

    n = max(1, workers)
    with ThreadPoolExecutor(max_workers=n) as ex:
        for f in [ex.submit(worker) for _ in range(n)]:
            f.result()
    return results


# ===========================================================================
# GUI: themes, stylesheet, animated widgets, background workers
# ===========================================================================
PALETTES = {
    "light": dict(bg="#F3F5FB", card="#FFFFFF", text="#1B2440", muted="#6A7491",
                  border="#DCE2F0", accent="#3D6DFF", accent_h="#2F5BE0",
                  accent_p="#2649BC", accent_soft="#E6EDFF", ok="#1E9E5A",
                  err="#D64545", warn="#C77D12", side="#18213D",
                  side_text="#C9D2EE", side_h="#26335C", row_alt="#F7F9FE",
                  input="#FFFFFF"),
    "dark": dict(bg="#0F1428", card="#182040", text="#E8ECF9", muted="#96A0C4",
                 border="#27325B", accent="#5C86FF", accent_h="#7397FF",
                 accent_p="#4B73E8", accent_soft="#212C57", ok="#3CC47E",
                 err="#F06A6A", warn="#E9A63B", side="#0A0F20",
                 side_text="#B7C1E3", side_h="#18213D", row_alt="#1B2447",
                 input="#121A38"),
}


def write_assets(pal, folder=None):
    """Small SVG icons used by the stylesheet (check mark, arrows)."""
    folder = Path(folder or tempfile.gettempdir()) / "pptx_fast_assets"
    folder.mkdir(parents=True, exist_ok=True)
    head = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
    shapes = {
        "check": ("#FFFFFF", "M5 12.5l4.5 4.5L19 7.5", 3.4),
        "down": (pal["muted"], "M6 9l6 6 6-6", 2.8),
        "up": (pal["muted"], "M6 15l6-6 6 6", 2.8),
    }
    out = {}
    for name, (color, d, w) in shapes.items():
        f = folder / f"{name}_{color.strip('#')}.svg"
        f.write_text(f'{head}<path d="{d}" fill="none" stroke="{color}" '
                     f'stroke-width="{w}" stroke-linecap="round" '
                     f'stroke-linejoin="round"/></svg>', encoding="utf-8")
        out[name] = f.as_posix()
    return out


QSS = Template("""
* { font-family: "Segoe UI", "Noto Sans", "DejaVu Sans", Arial; font-size: 14px; }
QWidget { color: $text; }
QMainWindow, QWidget#root, QWidget#page, QScrollArea { background: $bg; border: none; }
QWidget#sidebar { background: $side; }
QLabel { background: transparent; }
QLabel#brand { color: #FFFFFF; font-size: 21px; font-weight: 700; }
QLabel#brandSub { color: $side_text; font-size: 12px; }
QLabel#sideStatus { color: $side_text; font-size: 12px; padding: 8px 4px; }
QLabel#h1 { font-size: 27px; font-weight: 700; }
QLabel#h2 { font-size: 16px; font-weight: 700; }
QLabel#muted { color: $muted; }
QLabel#warn { color: $warn; }
QLabel#path { background: $input; border: 1px dashed $border; border-radius: 10px;
              padding: 11px 14px; }
QFrame#card { background: $card; border: 1px solid $border; border-radius: 16px; }
QPushButton { background: $card; border: 1px solid $border; border-radius: 12px;
              padding: 0 20px; min-height: 44px; font-weight: 600; }
QPushButton:hover { border-color: $accent; background: $accent_soft; }
QPushButton:pressed { background: $border; }
QPushButton:disabled { color: $muted; background: $bg; border-color: $border; }
QPushButton[nav="true"] { background: transparent; color: $side_text; border: none;
              border-radius: 12px; text-align: left; padding: 0 14px;
              min-height: 50px; font-size: 15px; font-weight: 600; }
QPushButton[nav="true"]:hover { background: $side_h; color: #FFFFFF; }
QPushButton[nav="true"]:checked { background: $accent; color: #FFFFFF; }
QPushButton#primary { background: $accent; color: #FFFFFF; border: none;
              border-radius: 14px; min-height: 56px; padding: 0 30px;
              font-size: 16px; font-weight: 700; }
QPushButton#primary:hover { background: $accent_h; }
QPushButton#primary:pressed { background: $accent_p; }
QPushButton#primary:disabled { background: $border; color: $muted; }
QPushButton#danger { color: $err; border-color: $err; min-height: 56px; font-size: 15px; }
QPushButton#danger:hover { background: $err; color: #FFFFFF; }
QPushButton#danger:disabled { color: $muted; border-color: $border; background: $bg; }
QProgressBar { background: $border; border: none; border-radius: 11px;
               min-height: 22px; max-height: 22px; text-align: center;
               color: $text; font-size: 12px; font-weight: 700; }
QProgressBar::chunk { background: $accent; border-radius: 11px; }
QProgressBar[thin="true"] { min-height: 12px; max-height: 12px; border-radius: 6px; }
QProgressBar[thin="true"]::chunk { border-radius: 6px; }
QTableWidget { background: $card; alternate-background-color: $row_alt;
               border: 1px solid $border; border-radius: 12px;
               gridline-color: transparent; selection-background-color: $accent_soft;
               selection-color: $text; }
QTableWidget::item { padding: 4px 8px; }
QHeaderView::section { background: $card; color: $muted; border: none;
               border-bottom: 1px solid $border; padding: 10px 8px; font-weight: 700; }
QComboBox, QSpinBox, QDoubleSpinBox, QLineEdit { background: $input;
               border: 1px solid $border; border-radius: 10px; min-height: 44px;
               padding: 0 12px; }
QComboBox:hover, QSpinBox:hover, QDoubleSpinBox:hover, QLineEdit:hover,
QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus, QLineEdit:focus { border-color: $accent; }
QComboBox::drop-down { border: none; width: 30px; }
QComboBox::down-arrow { image: url($down); width: 14px; height: 14px; }
QComboBox QAbstractItemView { background: $card; border: 1px solid $border;
               selection-background-color: $accent_soft; selection-color: $text;
               outline: 0; padding: 4px; }
QSpinBox::up-button, QDoubleSpinBox::up-button { subcontrol-origin: border;
               subcontrol-position: top right; width: 26px; border: none; background: transparent; }
QSpinBox::down-button, QDoubleSpinBox::down-button { subcontrol-origin: border;
               subcontrol-position: bottom right; width: 26px; border: none; background: transparent; }
QSpinBox::up-arrow, QDoubleSpinBox::up-arrow { image: url($up); width: 12px; height: 12px; }
QSpinBox::down-arrow, QDoubleSpinBox::down-arrow { image: url($down); width: 12px; height: 12px; }
QCheckBox { spacing: 12px; min-height: 32px; }
QCheckBox::indicator { width: 22px; height: 22px; border-radius: 7px;
               border: 2px solid $border; background: $input; }
QCheckBox::indicator:hover { border-color: $accent; }
QCheckBox::indicator:checked { background: $accent; border-color: $accent; image: url($check); }
QScrollBar:vertical { background: transparent; width: 12px; margin: 2px; }
QScrollBar::handle:vertical { background: $border; border-radius: 5px; min-height: 36px; }
QScrollBar::handle:vertical:hover { background: $muted; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QScrollBar:horizontal { height: 0; }
QToolTip { background: $side; color: #FFFFFF; border: none; padding: 6px 10px; }
QLabel#toast { color: #FFFFFF; border-radius: 14px; padding: 14px 22px;
               font-size: 15px; font-weight: 600; background: $side; }
QLabel#toast[kind="ok"] { background: $ok; }
QLabel#toast[kind="err"] { background: $err; }
QLabel#toast[kind="warn"] { background: $warn; }
""")


UI_SCALES = {"compact": 0.85, "normal": 1.0, "large": 1.2}


def scale_qss(qss, k):
    """Scale every pixel size (fonts, heights, radii) by k; hairlines stay 1-2 px."""
    if abs(k - 1.0) < 0.01:
        return qss
    return re.sub(r"(\d+)px", lambda m: m.group(0) if int(m[1]) <= 2
                  else f"{max(3, round(int(m[1]) * k))}px", qss)


def build_qss(theme, k=1.0):
    pal = PALETTES.get(theme, PALETTES["light"])
    assets = write_assets(pal)
    return scale_qss(QSS.safe_substitute(**pal, **assets), k), pal


def fmt_dur(sec):
    if sec is None:
        return ""
    m, s = divmod(int(round(sec)), 60)
    return f"{m}:{s:02d}"


def fmt_elapsed(sec):
    m, s = divmod(int(sec), 60)
    h, m = divmod(m, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


def stage_percent(stage, d, t, video=False):
    """Maps a (stage, done, total) report to 0-100 for the progress bars."""
    f = (d / t) if t else 1.0
    table = {"Rendering slides": (0, 30), "Encoding slides": (30, 65),
             "Joining": (96, 0), "Matching audio to slides": (2, 0),
             "Preparing audio": (2, 10), "Embedding audio": (12, 76),
             "Saving presentation": (94, 0), "Compressing": (0, 98)}
    if video:       # audio first, then pictures, then encoding
        table["Preparing audio"] = (0, 12)
        table["Rendering slides"] = (12, 18)
    base, span = table.get(stage, (0, 0))
    return int(base + f * span)


try:
    from PySide6.QtCore import (QAbstractAnimation, QEasingCurve, QPropertyAnimation,
                                QSequentialAnimationGroup, Qt, QThread, QTimer,
                                Signal, Slot)
    from PySide6.QtGui import QColor
    from PySide6.QtWidgets import (
        QAbstractItemView, QApplication, QCheckBox, QComboBox, QDoubleSpinBox,
        QFileDialog, QFrame, QGraphicsOpacityEffect, QGridLayout, QHBoxLayout,
        QHeaderView, QLabel, QLineEdit, QMainWindow, QMessageBox, QProgressBar,
        QPushButton, QScrollArea, QSpinBox, QStackedWidget, QTableWidget,
        QTableWidgetItem, QVBoxLayout, QWidget)
    HAVE_QT = True
except ImportError:
    HAVE_QT = False

if HAVE_QT:

    def fade_in(widget, ms=260, enabled=True):
        """Fade a page in (the effect is removed afterwards to keep it crisp)."""
        if not enabled:
            return
        eff = QGraphicsOpacityEffect(widget)
        widget.setGraphicsEffect(eff)
        anim = QPropertyAnimation(eff, b"opacity", widget)
        anim.setDuration(ms)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)
        anim.setEasingCurve(QEasingCurve.Type.OutCubic)
        anim.finished.connect(lambda w=widget: w.setGraphicsEffect(None))
        anim.start(QAbstractAnimation.DeletionPolicy.DeleteWhenStopped)

    class SmoothBar(QProgressBar):
        """Progress bar whose value glides to the new position."""

        def __init__(self, thin=False, animated=True, parent=None):
            super().__init__(parent)
            self.animated = animated
            self.setProperty("thin", thin)
            self.setTextVisible(not thin)
            self.setRange(0, 100)
            self.setValue(0)
            self._anim = QPropertyAnimation(self, b"value", self)
            self._anim.setDuration(380)
            self._anim.setEasingCurve(QEasingCurve.Type.OutCubic)

        def set_target(self, v):
            v = max(0, min(self.maximum(), int(v)))
            self._anim.stop()
            if self.animated and self.isVisible():
                self._anim.setStartValue(self.value())
                self._anim.setEndValue(v)
                self._anim.start()
            else:
                self.setValue(v)

    class Card(QFrame):
        def __init__(self, title=None, subtitle=None):
            super().__init__()
            self.setObjectName("card")
            self.lay = QVBoxLayout(self)
            self.lay.setContentsMargins(22, 18, 22, 20)
            self.lay.setSpacing(12)
            if title:
                h = QLabel(title)
                h.setObjectName("h2")
                self.lay.addWidget(h)
            if subtitle:
                s = QLabel(subtitle)
                s.setObjectName("muted")
                s.setWordWrap(True)
                self.lay.addWidget(s)

    class Toast(QLabel):
        """Message that fades in at the bottom of the window, then fades out."""

        def __init__(self, parent):
            super().__init__(parent)
            self.setObjectName("toast")
            self.setAlignment(Qt.AlignmentFlag.AlignCenter)
            self.eff = QGraphicsOpacityEffect(self)
            self.eff.setOpacity(0.0)
            self.setGraphicsEffect(self.eff)
            self.hide()
            self.animated = True
            self._group = None

        def reposition(self):
            p = self.parentWidget()
            self.adjustSize()
            self.move(int((p.width() - self.width()) / 2),
                      p.height() - self.height() - 28)

        def show_message(self, text, kind="info"):
            if self._group is not None:
                self._group.stop()
            self.setText(text)
            self.setProperty("kind", kind)
            self.style().unpolish(self)
            self.style().polish(self)
            self.reposition()
            self.show()
            self.raise_()
            if not self.animated:
                self.eff.setOpacity(1.0)
                QTimer.singleShot(2600, self.hide)
                return
            a1 = QPropertyAnimation(self.eff, b"opacity")
            a1.setDuration(240)
            a1.setStartValue(0.0)
            a1.setEndValue(1.0)
            a2 = QPropertyAnimation(self.eff, b"opacity")
            a2.setDuration(500)
            a2.setStartValue(1.0)
            a2.setEndValue(0.0)
            g = QSequentialAnimationGroup(self)
            g.addAnimation(a1)
            g.addPause(2400)
            g.addAnimation(a2)
            g.finished.connect(self.hide)
            self._group = g
            g.start()

    # ---- background workers -------------------------------------------------
    class DurationWorker(QThread):
        """Reads audio lengths in the background so the window never freezes."""
        got = Signal(object, object)

        def __init__(self):
            super().__init__()
            self._q = queue.Queue()

        def submit(self, path):
            self._q.put(path)

        def stop(self):
            self._q.put(None)

        def run(self):
            while True:
                p = self._q.get()
                if p is None:
                    return
                try:
                    d = audio_duration(p, find_ffmpeg())
                except Exception:
                    d = None
                self.got.emit(p, d)

    class MergeWorker(QThread):
        progress = Signal(str, int)
        done = Signal(object)

        def __init__(self, deck, audio, out, opts):
            super().__init__()
            self.deck, self.audio, self.out, self.opts = deck, audio, out, dict(opts)
            self._cancel = False

        def cancel(self):
            self._cancel = True

        def run(self):
            ppt = None
            opts = dict(self.opts)
            video = opts.pop("output", "pptx") == "video"
            fn = merge_deck_to_video if video else merge_deck
            try:
                ppt = PowerPointApp()
                r = fn(
                    ppt, self.deck, self.audio, self.out, ffmpeg=find_ffmpeg(),
                    progress=lambda st, d, t: self.progress.emit(
                        st, stage_percent(st, d, t, video)),
                    cancel=lambda: self._cancel, **opts)
            except Exception as e:
                r = MergeResult(False, f"{type(e).__name__}: {e}")
            finally:
                if ppt:
                    ppt.close()
            self.done.emit(r)

    class CompressWorker(QThread):
        file_started = Signal(int)
        file_progress = Signal(int, int)
        file_finished = Signal(int, bool, str, object)
        overall = Signal(float)

        def __init__(self, files, out_dir, ffmpeg, level, quality, height):
            super().__init__()
            self.files, self.out_dir, self.ffmpeg = list(files), out_dir, ffmpeg
            self.level, self.quality, self.height = level, quality, height
            self._cancel = False

        def cancel(self):
            self._cancel = True

        def run(self):
            n = len(self.files)
            for i, src in enumerate(self.files):
                if self._cancel:
                    break
                self.file_started.emit(i)
                folder = Path(self.out_dir) if self.out_dir else src.parent
                dst = folder / f"{src.stem}_small.mp4"
                t0 = time.time()
                try:
                    def prog(stage, d, t, i=i):
                        pct = int(100 * d / t) if t else 0
                        self.file_progress.emit(i, pct)
                        self.overall.emit((i + d / t) / n if t else i / n)
                    compress_video(self.ffmpeg, src, dst, self.level, self.quality,
                                   self.height, prog, lambda: self._cancel)
                    dst = Path(getattr(compress_video, "last_output", None) or dst)
                    a, b = src.stat().st_size, dst.stat().st_size
                    if b >= a * 0.97:
                        dst.unlink(missing_ok=True)
                        self.file_finished.emit(i, True,
                            f"Already compact ({a / 1e6:.1f} MB), no new file", None)
                    else:
                        self.file_finished.emit(i, True,
                            f"{a / 1e6:.1f} MB → {b / 1e6:.1f} MB  (−{100 - 100 * b / a:.0f}%)"
                            f"  ·  {time.time() - t0:.0f}s", dst)
                except InterruptedError:
                    self.file_finished.emit(i, False, "cancelled", None)
                    break
                except Exception as e:
                    self.file_finished.emit(i, False, f"{type(e).__name__}: {e}", None)
                self.overall.emit((i + 1) / n)

    class ExportWorker(QThread):
        file_started = Signal(int)
        file_progress = Signal(int, str, int)
        file_finished = Signal(object)
        overall = Signal(int, int, float)

        def __init__(self, decks, out_dir, ffmpeg, workers, restart, opts):
            super().__init__()
            self.decks, self.out_dir, self.ffmpeg = list(decks), out_dir, ffmpeg
            self.workers, self.restart, self.opts = workers, restart, opts
            self._cancel, self._done, self._pct = False, 0, {}

        def cancel(self):
            self._cancel = True

        def run(self):
            total = len(self.decks)

            def frac():
                return sum(self._pct.values()) / (100.0 * total) if total else 1.0

            def on_progress(i, stage, d, t):
                pct = stage_percent(stage, d, t)
                self._pct[i] = pct
                self.file_progress.emit(i, stage, pct)
                self.overall.emit(self._done, total, frac())

            def on_result(r):
                self._done += 1
                self._pct[r.index] = 100
                self.file_finished.emit(r)
                self.overall.emit(self._done, total, frac())

            try:
                run_batch(self.decks, self.out_dir, self.ffmpeg,
                          workers=self.workers, restart_every=self.restart,
                          on_result=on_result,
                          on_start=lambda i, d: self.file_started.emit(i),
                          on_progress=on_progress,
                          cancel_flag=lambda: self._cancel, **self.opts)
            except Exception as e:
                log.error("Export crashed: %s", e)


    class MainWindow(QMainWindow):
        PAGE_MERGE, PAGE_EXPORT, PAGE_COMPRESS, PAGE_SETTINGS = range(4)
        SPIN = "◐◓◑◒"

        def __init__(self, settings=None, persist=True):
            super().__init__()
            self.persist = persist
            self.s = dict(settings) if settings else load_settings()
            set_ffmpeg_path(self.s["ffmpeg_path"])
            self.setWindowTitle("PowerPoint → Video  ·  Fast Studio")
            self.k = self._scale_factor()
            self._margin_layouts = []
            self._fit_to_screen()
            self.setAcceptDrops(True)
            # state ---------------------------------------------------------
            self.deck = None
            self.deck_info = None
            self.audio_files = []
            self.dur_cache = {}
            self._mapping = {}
            self.merge_out = None
            self.merge_out_custom = False
            self.last_merged = None
            self.export_decks = []
            self.export_out = Path(self.s["video_dir"]) if self.s["video_dir"] else None
            self.export_out_manual = False
            self.merge_worker = None
            self.export_worker = None
            self.compress_worker = None
            self.compress_files = []
            self.compress_out = None
            self._compress_running = False
            self._compress_t0 = 0.0
            self._merge_running = False
            self._export_running = False
            self._export_results = []
            self._spin = 0
            self._merge_stage = ""
            self._export_t0 = 0.0
            self._bars = []
            self._bindings = []
            self._shown = False
            self._export_bars = []
            self.dur_worker = DurationWorker()
            self.dur_worker.got.connect(self._on_duration)
            self.dur_worker.start()
            self._save_timer = QTimer(self)
            self._save_timer.setSingleShot(True)
            self._save_timer.setInterval(500)
            self._save_timer.timeout.connect(self._save_now)
            self._preview_timer = QTimer(self)
            self._preview_timer.setSingleShot(True)
            self._preview_timer.setInterval(80)
            self._preview_timer.timeout.connect(self.refresh_preview)
            # layout --------------------------------------------------------
            root = QWidget()
            root.setObjectName("root")
            self.setCentralWidget(root)
            h = QHBoxLayout(root)
            h.setContentsMargins(0, 0, 0, 0)
            h.setSpacing(0)
            h.addWidget(self._build_sidebar())
            self.stack = QStackedWidget()
            h.addWidget(self.stack, 1)
            for build in (self._build_merge_page, self._build_export_page,
                          self._build_compress_page, self._build_settings_page):
                self.stack.addWidget(self._scroll(build()))
            self.toast = Toast(self)
            self.apply_theme()
            self.go_to(0, animate=False)
            self.update_ffmpeg_status()
            self.update_export_summary()
            self._ticker = QTimer(self)
            self._ticker.setInterval(130)
            self._ticker.timeout.connect(self._tick)
            self._ticker.start()

        # ---- scale / screen fitting -------------------------------------------
        def _screen_size(self):
            scr = QApplication.primaryScreen()
            g = scr.availableGeometry() if scr else None
            return (g.width(), g.height()) if g else (1920, 1080)

        def _scale_factor(self):
            choice = self.s.get("ui_scale", "auto")
            if choice in UI_SCALES:
                return UI_SCALES[choice]
            w, h = self._screen_size()          # auto: shrink on small laptop screens
            return 0.85 if (h < 800 or w < 1280) else 1.0

        def sc(self, n):
            return int(round(n * self.k))

        def _fit_to_screen(self):
            w, h = self._screen_size()
            self.setMinimumSize(min(self.sc(1000), w - 20), min(self.sc(660), h - 40))
            self.resize(min(self.sc(1180), w - 20), min(self.sc(830), h - 40))

        def _margins(self, lay, spacing=16):
            self._margin_layouts.append((lay, spacing))
            self._apply_margins()

        def _apply_margins(self):
            for lay, sp in self._margin_layouts:
                lay.setContentsMargins(self.sc(32), self.sc(26), self.sc(32), self.sc(26))
                lay.setSpacing(self.sc(sp))

        # ---- small builders --------------------------------------------------
        @staticmethod
        def _scroll(inner):
            sa = QScrollArea()
            sa.setWidgetResizable(True)
            sa.setFrameShape(QFrame.Shape.NoFrame)
            sa.setWidget(inner)
            return sa

        @staticmethod
        def _title(text, sub):
            w = QWidget()
            v = QVBoxLayout(w)
            v.setContentsMargins(0, 0, 0, 4)
            v.setSpacing(4)
            a = QLabel(text)
            a.setObjectName("h1")
            b = QLabel(sub)
            b.setObjectName("muted")
            b.setWordWrap(True)
            v.addWidget(a)
            v.addWidget(b)
            return w

        @staticmethod
        def _muted(text="", warn=False):
            lab = QLabel(text)
            lab.setObjectName("warn" if warn else "muted")
            lab.setWordWrap(True)
            return lab

        def _bar(self, thin=False):
            b = SmoothBar(thin=thin, animated=self.s["animations"])
            self._bars.append(b)
            return b

        def _bind(self, key, widget):
            self._load_widget(key, widget)
            if isinstance(widget, QCheckBox):
                widget.toggled.connect(lambda v, k=key: self.set_setting(k, bool(v)))
            elif isinstance(widget, QDoubleSpinBox):
                widget.valueChanged.connect(lambda v, k=key: self.set_setting(k, float(v)))
            elif isinstance(widget, QSpinBox):
                widget.valueChanged.connect(lambda v, k=key: self.set_setting(k, int(v)))
            elif isinstance(widget, QComboBox):
                widget.currentIndexChanged.connect(
                    lambda i, k=key, w=widget: self.set_setting(k, w.itemData(i)))
            self._bindings.append((key, widget))

        def _load_widget(self, key, w):
            w.blockSignals(True)
            if isinstance(w, QCheckBox):
                w.setChecked(bool(self.s[key]))
            elif isinstance(w, QDoubleSpinBox):
                w.setValue(float(self.s[key]))
            elif isinstance(w, QSpinBox):
                w.setValue(int(self.s[key]))
            elif isinstance(w, QComboBox):
                w.setCurrentIndex(max(0, w.findData(self.s[key])))
            w.blockSignals(False)

        # ---- settings plumbing -------------------------------------------------
        def set_setting(self, key, val):
            if self.s.get(key) == val:
                return
            self.s[key] = val
            if self.persist:
                self._save_timer.start()
            self._on_setting(key)

        def _save_now(self):
            if self.persist:
                save_settings(self.s)

        def _on_setting(self, key):
            if key == "theme":
                self.apply_theme()
            elif key == "animations":
                for b in self._bars:
                    b.animated = bool(self.s["animations"])
                self.toast.animated = bool(self.s["animations"])
            elif key == "ui_scale":
                self.k = self._scale_factor()
                self.apply_theme()
                self._apply_margins()
                self.sidebar.setFixedWidth(self.sc(260))
            elif key == "merge_output":
                self._on_merge_output_changed()
            elif key == "ffmpeg_path":
                set_ffmpeg_path(self.s["ffmpeg_path"])
                self.update_ffmpeg_status()
            elif key in ("height", "fps", "workers", "audio_quality"):
                self.update_export_summary()
            elif key in ("match_mode", "skip_hidden"):
                self.refresh_preview()
            elif key == "video_dir" and not self.export_out_manual:
                self.export_out = Path(self.s["video_dir"]) if self.s["video_dir"] else None
                self._update_export_out_label()
            elif key == "deck_dir" and self.deck and not self.merge_out_custom:
                self.merge_out = self.default_merge_out(self.deck)
                self._update_merge_out_label()

        def apply_theme(self):
            qss, self.pal = build_qss(self.s["theme"], self.k)
            QApplication.instance().setStyleSheet(qss)
            self.toast.animated = bool(self.s["animations"])
            if hasattr(self, "tbl_preview"):
                self.refresh_preview()

        # ---- sidebar ---------------------------------------------------------------
        def _build_sidebar(self):
            side = QWidget()
            side.setObjectName("sidebar")
            self.sidebar = side
            side.setFixedWidth(self.sc(260))
            v = QVBoxLayout(side)
            v.setContentsMargins(18, 26, 18, 18)
            v.setSpacing(8)
            brand = QLabel("PPT → Video")
            brand.setObjectName("brand")
            sub = QLabel("Fast studio for narrated slides")
            sub.setObjectName("brandSub")
            sub.setWordWrap(True)
            v.addWidget(brand)
            v.addWidget(sub)
            v.addSpacing(24)
            self.nav_btns = []
            for i, text in enumerate(("♪    Merge audio", "▶    Export video",
                                      "▼    Compress video", "⚙    Settings")):
                b = QPushButton(text)
                b.setCheckable(True)
                b.setProperty("nav", True)
                b.setCursor(Qt.CursorShape.PointingHandCursor)
                b.clicked.connect(lambda _=False, i=i: self.go_to(i))
                v.addWidget(b)
                self.nav_btns.append(b)
            v.addStretch(1)
            self.lbl_ff = QLabel()
            self.lbl_ff.setObjectName("sideStatus")
            self.lbl_ff.setWordWrap(True)
            v.addWidget(self.lbl_ff)
            return side

        def go_to(self, i, animate=True):
            self.stack.setCurrentIndex(i)
            for k, b in enumerate(self.nav_btns):
                b.setChecked(k == i)
            if animate:
                fade_in(self.stack.currentWidget(), enabled=bool(self.s["animations"]))

        def update_ffmpeg_status(self):
            f = find_ffmpeg()
            if f:
                self.lbl_ff.setText("● ffmpeg ready")
                self.lbl_ff.setStyleSheet("color: #3CC47E;")
            else:
                self.lbl_ff.setText("● ffmpeg not found\nOpen Settings to locate ffmpeg.exe")
                self.lbl_ff.setStyleSheet("color: #F0A04B;")

        # ---- settings page ---------------------------------------------------------
        @staticmethod
        def _grid(card):
            g = QGridLayout()
            g.setHorizontalSpacing(18)
            g.setVerticalSpacing(12)
            g.setColumnMinimumWidth(0, 240)
            g.setColumnStretch(2, 1)
            card.lay.addLayout(g)
            return g

        def _row(self, g, r, label, widget, hint="", span=False):
            g.addWidget(QLabel(label), r, 0)
            if span:
                g.addWidget(widget, r, 1, 1, 2)
                return
            if isinstance(widget, (QSpinBox, QDoubleSpinBox, QComboBox)) \
                    and widget.minimumWidth() != widget.maximumWidth():
                widget.setFixedWidth(self.sc(220))
            g.addWidget(widget, r, 1)
            if hint:
                g.addWidget(self._muted(hint), r, 2)

        def _combo(self, items):
            c = QComboBox()
            for text, data in items:
                c.addItem(text, data)
            return c

        def _spinbox(self, lo, hi, step=1, dec=None):
            w = QDoubleSpinBox() if dec is not None else QSpinBox()
            if dec is not None:
                w.setDecimals(dec)
            w.setRange(lo, hi)
            w.setSingleStep(step)
            return w

        def _folder_row(self, key, empty_text):
            w = QWidget()
            h = QHBoxLayout(w)
            h.setContentsMargins(0, 0, 0, 0)
            h.setSpacing(10)
            lab = QLabel(self.s[key] or empty_text)
            lab.setObjectName("path")
            lab.setWordWrap(True)
            pick = QPushButton("Choose…")
            clear = QPushButton("Reset")

            def do_pick():
                d = QFileDialog.getExistingDirectory(self, "Choose folder", self.s[key] or "")
                if d:
                    self.set_setting(key, d)
                    lab.setText(d)

            def do_clear():
                self.set_setting(key, "")
                lab.setText(empty_text)

            pick.clicked.connect(do_pick)
            clear.clicked.connect(do_clear)
            h.addWidget(lab, 1)
            h.addWidget(pick)
            h.addWidget(clear)
            w.label = lab
            w.empty_text = empty_text
            self._folder_rows = getattr(self, "_folder_rows", {})
            self._folder_rows[key] = w
            return w

        def _build_settings_page(self):
            page = QWidget()
            page.setObjectName("page")
            v = QVBoxLayout(page)
            self._margins(v)
            v.addWidget(self._title("Settings", "Everything is saved automatically."))

            c = Card("Video export")
            g = self._grid(c)
            q = self._combo([("1080p  (Full HD)", 1080), ("720p  (HD)", 720),
                             ("480p  (small files)", 480)])
            self._bind("height", q)
            self._row(g, 0, "Video quality", q, "720p is plenty for lectures and exports faster.")
            w = self._spinbox(5, 30)
            self._bind("fps", w)
            self._row(g, 1, "Frames per second", w, "Slides are still images, so 10 fps looks the same as 30.")
            w = self._spinbox(1, 120, 1, dec=1)
            self._bind("silent_sec", w)
            self._row(g, 2, "Slide length without audio (s)", w, "Used when a slide has no narration and no timing.")
            w = self._spinbox(1, 4)
            self._bind("workers", w)
            self._row(g, 3, "Files exported at once", w, "Each one opens its own PowerPoint. Start with 1.")
            w = self._combo([(p, p) for p in ("ultrafast", "veryfast", "fast", "medium")])
            self._bind("preset", w)
            self._row(g, 4, "Encoding speed", w, "Slower presets give slightly smaller files.")
            w = self._spinbox(18, 32)
            self._bind("crf", w)
            self._row(g, 5, "Video quality factor (CRF)", w, "Lower = sharper and bigger. 23 is a good default.")
            w = self._spinbox(0, 500)
            self._bind("restart_every", w)
            self._row(g, 6, "Restart PowerPoint every N files", w, "Keeps long batches stable. 0 = never.")
            v.addWidget(c)

            c = Card("Audio")
            g = self._grid(c)
            w = self._combo([(v_["label"], k_) for k_, v_ in AUDIO_PROFILES.items()])
            self._bind("audio_quality", w)
            w.setFixedWidth(self.sc(320))
            self._row(g, 0, "Sound size", w,
                      "Narration is voice: 64 kbps mono sounds the same and is half the size.")
            w = self._combo(list(zip(AUDIO_CONVERT_MODES.values(), AUDIO_CONVERT_MODES)))
            self._bind("audio_convert", w)
            w.setFixedWidth(self.sc(320))
            self._row(g, 1, "Convert audio files", w,
                      "mp4, ogg, flac … are turned into m4a (needs ffmpeg).")
            w = self._spinbox(0, 10, 0.1, dec=1)
            self._bind("pad_sec", w)
            self._row(g, 2, "Pause after each narration (s)", w, "Silence added at the end of every slide.")
            w = QCheckBox("Replace audio that is already on a slide")
            self._bind("replace_audio", w)
            self._row(g, 3, "Existing audio", w)
            w = QCheckBox("Set slide timings from the audio length")
            self._bind("set_timings", w)
            self._row(g, 4, "Timings", w, "Recommended: PowerPoint then advances slides automatically.")
            v.addWidget(c)

            c = Card("Folders and tools")
            g = self._grid(c)
            self._row(g, 0, "Merged presentations", self._folder_row(
                "deck_dir", "Same folder as the original file"), span=True)
            self._row(g, 1, "Exported videos", self._folder_row(
                "video_dir", "Choose on the Export page"), span=True)
            ff = QWidget()
            fh = QHBoxLayout(ff)
            fh.setContentsMargins(0, 0, 0, 0)
            fh.setSpacing(10)
            self.edt_ffmpeg = QLineEdit(self.s["ffmpeg_path"])
            self.edt_ffmpeg.setPlaceholderText("Automatic (PATH or next to this script)")
            self.edt_ffmpeg.editingFinished.connect(
                lambda: self.set_setting("ffmpeg_path", self.edt_ffmpeg.text().strip()))
            b1, b2 = QPushButton("Browse…"), QPushButton("Test")
            b1.clicked.connect(self._browse_ffmpeg)
            b2.clicked.connect(self._test_ffmpeg)
            fh.addWidget(self.edt_ffmpeg, 1)
            fh.addWidget(b1)
            fh.addWidget(b2)
            self._row(g, 2, "ffmpeg.exe", ff, span=True)
            v.addWidget(c)

            c = Card("Appearance")
            g = self._grid(c)
            w = self._combo([("Light", "light"), ("Dark", "dark")])
            self._bind("theme", w)
            self._row(g, 0, "Theme", w)
            w = QCheckBox("Smooth animations")
            self._bind("animations", w)
            self._row(g, 1, "Animations", w, "Page fades, gliding progress bars and notifications.")
            w = self._combo([("Automatic (fits your screen)", "auto"), ("Compact", "compact"),
                             ("Normal", "normal"), ("Large", "large")])
            self._bind("ui_scale", w)
            self._row(g, 2, "Interface size", w, "Makes text, buttons and fields smaller or bigger.")
            v.addWidget(c)

            r = QHBoxLayout()
            reset = QPushButton("Reset all settings")
            reset.clicked.connect(self.reset_defaults)
            r.addWidget(reset)
            r.addSpacing(12)
            r.addWidget(self._muted(f"Saved in {SETTINGS_FILE}"), 1)
            v.addLayout(r)
            v.addStretch(1)
            return page

        def _browse_ffmpeg(self):
            f, _ = QFileDialog.getOpenFileName(self, "Locate ffmpeg.exe", "",
                                               "ffmpeg (ffmpeg.exe);;All files (*)")
            if f:
                self.edt_ffmpeg.setText(f)
                self.set_setting("ffmpeg_path", f)

        def _test_ffmpeg(self):
            ff = find_ffmpeg()
            if not ff:
                self.toast.show_message("ffmpeg was not found", "err")
                return
            try:
                p = subprocess.run([ff, "-version"], capture_output=True, text=True,
                                   encoding="utf-8", errors="replace",
                                   creationflags=NOWIN, timeout=15)
                first = (p.stdout or "").splitlines()[0][:60] if p.stdout else "ok"
                self.toast.show_message("✔ " + first, "ok")
            except Exception as e:
                self.toast.show_message(f"ffmpeg failed: {e}", "err")

        def reset_defaults(self):
            if QMessageBox.question(self, "Reset settings",
                                    "Restore all settings to their defaults?") \
                    != QMessageBox.StandardButton.Yes:
                return
            self.s = dict(DEFAULT_SETTINGS)
            for key, w in self._bindings:
                self._load_widget(key, w)
            self.edt_ffmpeg.setText("")
            for key, w in getattr(self, "_folder_rows", {}).items():
                w.label.setText(w.empty_text)
            for key in DEFAULT_SETTINGS:
                self._on_setting(key)
            self._save_now()
            self.toast.show_message("Settings restored", "ok")

        # ---- heartbeat: spinner + elapsed time ------------------------------------------
        def _tick(self):
            self._spin = (self._spin + 1) % len(self.SPIN)
            glyph = self.SPIN[self._spin]
            if self._merge_running:
                self.lbl_merge_status.setText(f"{glyph}  {self._merge_stage}")
            if self._export_running:
                el = fmt_elapsed(time.time() - self._export_t0)
                self.lbl_export_status.setText(f"{glyph}  Exporting…   elapsed {el}")
            if self._compress_running:
                el = fmt_elapsed(time.time() - self._compress_t0)
                self.lbl_compress_status.setText(f"{glyph}  Compressing…   elapsed {el}")

        # ---- drag and drop ------------------------------------------------------------------
        def dragEnterEvent(self, e):
            if e.mimeData().hasUrls():
                e.acceptProposedAction()

        def dropEvent(self, e):
            self.handle_drop([u.toLocalFile() for u in e.mimeData().urls()
                              if u.isLocalFile()])

        def handle_drop(self, paths):
            paths = [Path(p) for p in paths]
            decks = [p for p in paths if p.suffix.lower() in (".pptx", ".pptm")]
            folders = [p for p in paths if p.is_dir()]
            audio = [p for p in paths if p.suffix.lower() in INPUT_AUDIO_EXT]
            if self.stack.currentIndex() == self.PAGE_COMPRESS:
                found = [p for p in paths if p.suffix.lower() in VIDEO_EXT]
                for d in folders:
                    found += sorted(x for x in d.iterdir() if x.suffix.lower() in VIDEO_EXT)
                self.add_compress_files(found)
                return
            on_export = self.stack.currentIndex() == self.PAGE_EXPORT
            if on_export:
                found = list(decks)
                for d in folders:
                    found += sorted(d.glob("*.pptx")) + sorted(d.glob("*.pptm"))
                self.add_export_decks(found)
                return
            self.go_to(self.PAGE_MERGE, animate=False)
            if decks:
                self.set_deck(decks[0])
            if audio or folders:
                self.add_audio(audio + folders)

        def closeEvent(self, e):
            busy = [w for w in (self.merge_worker, self.export_worker, self.compress_worker)
                    if w is not None and w.isRunning()]
            if busy:
                if QMessageBox.question(
                        self, "Work in progress",
                        "A task is still running. Cancel it and quit?") \
                        != QMessageBox.StandardButton.Yes:
                    e.ignore()
                    return
                for w in busy:
                    w.cancel()
                for w in busy:
                    w.wait(8000)
            self.dur_worker.stop()
            self.dur_worker.wait(2000)
            self._save_now()
            e.accept()

        def showEvent(self, e):
            super().showEvent(e)
            if not self._shown:
                self._shown = True
                if self.s["animations"]:
                    a = QPropertyAnimation(self, b"windowOpacity", self)
                    a.setDuration(300)
                    a.setStartValue(0.0)
                    a.setEndValue(1.0)
                    a.start(QAbstractAnimation.DeletionPolicy.DeleteWhenStopped)

        def resizeEvent(self, e):
            super().resizeEvent(e)
            if hasattr(self, "toast") and self.toast.isVisible():
                self.toast.reposition()


        # ======================= STEP 1: MERGE AUDIO =============================
        def _build_merge_page(self):
            page = QWidget()
            page.setObjectName("page")
            v = QVBoxLayout(page)
            self._margins(v)
            v.addWidget(self._title(
                "Merge audio into slides",
                "Choose a presentation and your audio files. Each audio file is placed "
                "on its own slide automatically, and the slide timings are set to match."))
            self._merge_controls = []

            c = Card("Presentation")
            r = QHBoxLayout()
            self.lbl_deck = QLabel("No presentation yet. Click the button, or drop a .pptx file here.")
            self.lbl_deck.setObjectName("path")
            self.lbl_deck.setWordWrap(True)
            b = QPushButton("Choose presentation…")
            b.clicked.connect(self.choose_deck)
            self._merge_controls.append(b)
            r.addWidget(self.lbl_deck, 1)
            r.addWidget(b)
            c.lay.addLayout(r)
            self.lbl_deck_info = self._muted("")
            c.lay.addWidget(self.lbl_deck_info)
            v.addWidget(c)

            c = Card("Audio files")
            r = QHBoxLayout()
            for text, fn in (("＋  Add audio files…", self.choose_audio_files),
                             ("＋  Add folder…", self.choose_audio_folder),
                             ("Clear", self.clear_audio)):
                b = QPushButton(text)
                b.clicked.connect(fn)
                self._merge_controls.append(b)
                r.addWidget(b)
            r.addStretch(1)
            self.lbl_audio_count = self._muted("0 audio files")
            r.addWidget(self.lbl_audio_count)
            c.lay.addLayout(r)
            r = QHBoxLayout()
            r.addWidget(QLabel("Match audio to slides:"))
            self.cmb_mode = self._combo([
                ("In order  ·  1st file → slide 1, 2nd file → slide 2 …", "order"),
                ("By number  ·  the last number in the file name is the slide number", "number")])
            self._bind("match_mode", self.cmb_mode)
            self._merge_controls.append(self.cmb_mode)
            r.addWidget(self.cmb_mode, 1)
            c.lay.addLayout(r)
            self.chk_skip = QCheckBox("Skip hidden slides (in order mode)")
            self._bind("skip_hidden", self.chk_skip)
            self._merge_controls.append(self.chk_skip)
            c.lay.addWidget(self.chk_skip)
            c.lay.addWidget(self._muted(
                "Tip: name the files 01, 02, 03 … so they sort correctly. Any audio or video "
                "file works (mp3, wav, m4a, mp4, ogg …). Files PowerPoint cannot use are "
                "converted automatically; only the sound of a video is kept."))
            v.addWidget(c)

            c = Card("Preview")
            self.lbl_summary = self._muted("")
            c.lay.addWidget(self.lbl_summary)
            self.lbl_preview_hint = self._muted("")
            c.lay.addWidget(self.lbl_preview_hint)
            t = QTableWidget(0, 4)
            t.setHorizontalHeaderLabels(["Slide", "Audio file", "Length", "Note"])
            for col in (0, 2):
                t.horizontalHeaderItem(col).setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            hd = t.horizontalHeader()
            hd.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            hd.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
            hd.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
            hd.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
            hd.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
            t.verticalHeader().setVisible(False)
            t.verticalHeader().setDefaultSectionSize(38)
            t.setAlternatingRowColors(True)
            t.setShowGrid(False)
            t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            t.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
            t.setMinimumHeight(300)
            self.tbl_preview = t
            c.lay.addWidget(t)
            self.lbl_warnings = self._muted("", warn=True)
            self.lbl_warnings.hide()
            c.lay.addWidget(self.lbl_warnings)
            v.addWidget(c)

            c = Card("Result")
            r = QHBoxLayout()
            r.addWidget(QLabel("After matching:"))
            self.cmb_output = self._combo([
                ("Save a presentation with the audio inside", "pptx"),
                ("Make the video directly  ·  fastest", "video"),
                ("Save the presentation, then export the video", "both")])
            self._bind("merge_output", self.cmb_output)
            self._merge_controls.append(self.cmb_output)
            r.addWidget(self.cmb_output, 1)
            c.lay.addLayout(r)
            r = QHBoxLayout()
            self.lbl_merge_out = QLabel("—")
            self.lbl_merge_out.setObjectName("path")
            self.lbl_merge_out.setWordWrap(True)
            b = QPushButton("Change…")
            b.clicked.connect(self.choose_merge_out)
            self._merge_controls.append(b)
            r.addWidget(self.lbl_merge_out, 1)
            r.addWidget(b)
            c.lay.addLayout(r)
            self.lbl_out_hint = self._muted("")
            c.lay.addWidget(self.lbl_out_hint)
            v.addWidget(c)

            r = QHBoxLayout()
            self.btn_merge = QPushButton("▶   Merge audio into slides")
            self.btn_merge.setObjectName("primary")
            self.btn_merge.setCursor(Qt.CursorShape.PointingHandCursor)
            self.btn_merge.setEnabled(False)
            self.btn_merge.clicked.connect(self.start_merge)
            self.btn_cancel_merge = QPushButton("Cancel")
            self.btn_cancel_merge.setObjectName("danger")
            self.btn_cancel_merge.setEnabled(False)
            self.btn_cancel_merge.clicked.connect(self.cancel_merge)
            self.btn_continue = QPushButton("Export video  →")
            self.btn_continue.hide()
            self.btn_continue.clicked.connect(
                lambda: self._send_to_export(self.last_merged, autostart=False))
            r.addWidget(self.btn_merge, 3)
            r.addWidget(self.btn_cancel_merge, 1)
            r.addWidget(self.btn_continue, 2)
            v.addLayout(r)
            self.merge_bar = self._bar()
            v.addWidget(self.merge_bar)
            self.lbl_merge_status = QLabel("")
            v.addWidget(self.lbl_merge_status)
            v.addStretch(1)
            self.pal = PALETTES[self.s["theme"]]
            self._on_merge_output_changed()
            self.refresh_preview()
            return page

        def _is_video_out(self):
            return self.s["merge_output"] == "video"

        def _on_merge_output_changed(self):
            if not hasattr(self, "btn_merge"):
                return
            video = self._is_video_out()
            self.btn_merge.setText("▶   Make the video" if video else "▶   Merge audio into slides")
            self.lbl_out_hint.setText(
                "The video is made straight from the slides and audio, so PowerPoint does not "
                "have to embed and save the sound. Your original file is not changed."
                if video else
                "Your original file is never changed. A new copy with the audio inside is saved.")
            if self.deck and not self.merge_out_custom:
                self.merge_out = self.default_merge_out(self.deck)
            if hasattr(self, "lbl_merge_out"):
                self._update_merge_out_label()
            self.btn_continue.hide()

        # ---- choosing files ------------------------------------------------------
        def choose_deck(self):
            start = str(self.deck.parent) if self.deck else ""
            f, _ = QFileDialog.getOpenFileName(self, "Choose presentation", start,
                                               "PowerPoint (*.pptx *.pptm)")
            if f:
                self.set_deck(Path(f))

        def default_merge_out(self, deck):
            if self._is_video_out():
                base = Path(self.s["video_dir"]) if self.s["video_dir"] else deck.parent
                return base / f"{deck.stem}.mp4"
            base = Path(self.s["deck_dir"]) if self.s["deck_dir"] else deck.parent
            suffix = ".pptm" if deck.suffix.lower() == ".pptm" else ".pptx"
            return base / f"{deck.stem}_narrated{suffix}"

        def set_deck(self, path):
            path = Path(path)
            try:
                info = inspect_deck(path)
            except Exception as e:
                self.toast.show_message(str(e), "err")
                return False
            self.deck, self.deck_info = path, info
            self.merge_out_custom = False
            self.merge_out = self.default_merge_out(path)
            self.last_merged = None
            self.btn_continue.hide()
            self.lbl_deck.setText(str(path))
            bits = [f"{info.n} slides"]
            if any(info.hidden):
                bits.append(f"{sum(info.hidden)} hidden")
            if any(info.has_audio):
                bits.append(f"{sum(info.has_audio)} already have audio")
            self.lbl_deck_info.setText("  ·  ".join(bits))
            self._update_merge_out_label()
            self.refresh_preview()
            return True

        def choose_audio_files(self):
            files, _ = QFileDialog.getOpenFileNames(
                self, "Choose audio files", "",
                "Audio and video (*.mp3 *.wav *.m4a *.mp4 *.wma *.aac *.ogg *.opus *.flac *.mov *.mkv *.webm);;All files (*)")
            if files:
                self.add_audio(files)

        def choose_audio_folder(self):
            d = QFileDialog.getExistingDirectory(self, "Choose a folder with audio files")
            if d:
                self.add_audio([d])

        def add_audio(self, paths):
            new = list_audio_files(paths)
            if not new:
                self.toast.show_message("No audio files found there", "warn")
                return
            have = {os.path.normcase(str(p)) for p in self.audio_files}
            added = [p for p in new if os.path.normcase(str(p)) not in have]
            self.audio_files = sorted(self.audio_files + added, key=natural_key)
            for p in added:
                if p not in self.dur_cache:
                    self.dur_worker.submit(p)
            self.toast.show_message(f"Added {len(added)} audio file(s)", "ok")
            self.refresh_preview()

        def clear_audio(self):
            self.audio_files = []
            self.refresh_preview()

        def choose_merge_out(self):
            if not self.deck:
                self.toast.show_message("Choose a presentation first", "warn")
                return
            video = self._is_video_out()
            f, _ = QFileDialog.getSaveFileName(
                self, "Save video as" if video else "Save merged presentation as",
                str(self.merge_out), "MP4 video (*.mp4)" if video else "PowerPoint (*.pptx *.pptm)")
            if f:
                p = Path(f)
                if video and p.suffix.lower() != ".mp4":
                    p = p.with_suffix(".mp4")
                elif not video and p.suffix.lower() not in (".pptx", ".pptm"):
                    p = p.with_suffix(".pptx")
                self.merge_out, self.merge_out_custom = p, True
                self._update_merge_out_label()

        def _update_merge_out_label(self):
            self.lbl_merge_out.setText(str(self.merge_out) if self.merge_out else "—")

        def _on_duration(self, path, dur):
            self.dur_cache[path] = dur
            self._preview_timer.start()

        # ---- preview table ------------------------------------------------------------
        def refresh_preview(self):
            t, info = self.tbl_preview, self.deck_info
            pal = getattr(self, "pal", PALETTES["light"])
            n_audio = len(self.audio_files)
            self.lbl_audio_count.setText(f"{n_audio} audio file{'' if n_audio == 1 else 's'}")
            if not info:
                t.setRowCount(0)
                t.setMinimumHeight(110)
                self.lbl_summary.setText("")
                self.lbl_preview_hint.setText(
                    "Choose a presentation to see which audio goes on which slide.")
                self.lbl_preview_hint.show()
                self.lbl_warnings.hide()
                self._mapping = {}
                self.btn_merge.setEnabled(False)
                return
            self.lbl_preview_hint.hide()
            mapping, warns = match_audio(self.audio_files, info.n, info.hidden,
                                         self.s["match_mode"], self.s["skip_hidden"])
            self._mapping = mapping
            muted, warn = QColor(pal["muted"]), QColor(pal["warn"])
            t.setRowCount(info.n)
            t.setMinimumHeight(52 + 38 * max(3, min(info.n, 10)))
            for i in range(1, info.n + 1):
                f = mapping.get(i)
                notes = []
                if info.hidden[i - 1]:
                    notes.append("hidden slide")
                if f and info.has_audio[i - 1]:
                    notes.append("replaces existing audio" if self.s["replace_audio"]
                                 else "old audio is kept too")
                if f and (f.suffix.lower() not in POWERPOINT_AUDIO_EXT
                          or self.s["audio_convert"] == "always"):
                    notes.append("will be converted")
                dur = self.dur_cache.get(f) if f else None
                dtxt = fmt_dur(dur) if dur else ("…" if f and f not in self.dur_cache else "")
                cells = (str(i), f.name if f else "—  no audio  —", dtxt, "  ·  ".join(notes))
                for col, text in enumerate(cells):
                    it = QTableWidgetItem(text)
                    if col in (0, 2):
                        it.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    if not f:
                        it.setForeground(muted)
                    elif col == 3 and text:
                        it.setForeground(warn)
                    t.setItem(i - 1, col, it)
            if self.audio_files:
                self.lbl_summary.setText(f"{len(mapping)} of {info.n} slides will get audio.")
            else:
                self.lbl_summary.setText("Add audio files to see the match.")
            if (any(p.suffix.lower() not in POWERPOINT_AUDIO_EXT for p in mapping.values())
                    or self.s["audio_convert"] == "always") and not find_ffmpeg():
                warns = warns + ["Some files need ffmpeg to be converted (see Settings)"]
            if warns:
                self.lbl_warnings.setText("\n".join("•  " + w for w in warns))
                self.lbl_warnings.show()
            else:
                self.lbl_warnings.hide()
            self.btn_merge.setEnabled(bool(mapping) and not self._merge_running)

        # ---- running the merge -----------------------------------------------------------
        def _check_platform(self):
            if sys.platform != "win32":
                QMessageBox.warning(self, "Windows only",
                                    "This step needs Windows with desktop PowerPoint installed.")
                return False
            return True

        def start_merge(self):
            if not (self.deck and self._mapping) or not self._check_platform():
                return
            out = self.merge_out
            if os.path.normcase(str(out)) == os.path.normcase(str(self.deck)):
                QMessageBox.warning(self, "Choose another name",
                                    "The merged file must not replace the original.")
                return
            if out.exists() and QMessageBox.question(
                    self, "Replace file?", f"“{out.name}” already exists. Replace it?") \
                    != QMessageBox.StandardButton.Yes:
                return
            self.btn_continue.hide()
            opts = dict(mode=self.s["match_mode"], skip_hidden=self.s["skip_hidden"],
                        pad=self.s["pad_sec"], replace_existing=self.s["replace_audio"],
                        set_timings=self.s["set_timings"],
                        durations={k: v for k, v in self.dur_cache.items() if v},
                        convert=self.s["audio_convert"], quality=self.s["audio_quality"])
            if self._is_video_out():
                if not find_ffmpeg():
                    self.go_to(self.PAGE_SETTINGS)
                    self.toast.show_message("ffmpeg.exe is needed to make the video", "warn")
                    return
                opts.update(output="video", height=self.s["height"], fps=self.s["fps"],
                            default_dur=self.s["silent_sec"], preset=self.s["preset"],
                            crf=self.s["crf"],
                            seg_workers=max(1, min(4, (os.cpu_count() or 2) // 2)))
            w = MergeWorker(self.deck, list(self.audio_files), out, opts)
            w.progress.connect(self._on_merge_progress)
            w.done.connect(self._on_merge_done)
            w.finished.connect(self._on_merge_thread_end)
            self.merge_worker = w
            self._merge_running = True
            self._merge_stage = "Starting…"
            self.lbl_merge_status.setStyleSheet("")
            self.merge_bar.set_target(0)
            self._set_merge_busy(True)
            w.start()

        def cancel_merge(self):
            if self.merge_worker:
                self.merge_worker.cancel()
                self._merge_stage = "Cancelling…"
            self.btn_cancel_merge.setEnabled(False)

        def _set_merge_busy(self, busy):
            for w in self._merge_controls:
                w.setEnabled(not busy)
            self.btn_cancel_merge.setEnabled(busy)
            self.btn_merge.setEnabled(not busy and bool(self._mapping))

        def _set_status(self, label, text, kind):
            color = {"ok": self.pal["ok"], "err": self.pal["err"]}.get(kind)
            label.setStyleSheet(f"color: {color}; font-weight: 700;" if color else "")
            label.setText(text)

        @Slot(str, int)
        def _on_merge_progress(self, stage, pct):
            self._merge_stage = stage + "…"
            self.merge_bar.set_target(pct)

        @Slot(object)
        def _on_merge_done(self, r):
            self._merge_running = False
            self._set_merge_busy(False)
            if r.success:
                self.merge_bar.set_target(100)
                self._set_status(self.lbl_merge_status,
                                 f"✔  {r.message}.  Saved as {r.out.name}  ({r.out.stat().st_size / 1e6:.1f} MB)", "ok")
                self.last_merged = r.out
                if r.warnings:
                    self.lbl_warnings.setText("\n".join("•  " + w for w in r.warnings))
                    self.lbl_warnings.show()
                self.toast.show_message(f"Audio merged into {r.matched} slides", "ok")
                mode = self.s["merge_output"]
                if mode == "both":
                    self._send_to_export(r.out, autostart=True)
                elif mode == "pptx":
                    self.btn_continue.show()
            elif r.message == "cancelled":
                self.merge_bar.set_target(0)
                self._set_status(self.lbl_merge_status, "Cancelled", "")
            else:
                self.merge_bar.set_target(0)
                self._set_status(self.lbl_merge_status, f"✖  {r.message}", "err")
                self.toast.show_message("Merge failed", "err")

        @Slot()
        def _on_merge_thread_end(self):
            self.merge_worker = None

        def _send_to_export(self, path, autostart):
            if not path:
                return
            if self._export_running:
                self.toast.show_message("An export is already running", "warn")
                return
            self.add_export_decks([Path(path)])
            self.go_to(self.PAGE_EXPORT)
            if autostart:
                if self.export_out is None:
                    self.export_out = Path(path).parent
                    self._update_export_out_label()
                QTimer.singleShot(500, self.start_export)


        # ======================= COMPRESS VIDEO ==================================
        def _build_compress_page(self):
            page = QWidget()
            page.setObjectName("page")
            v = QVBoxLayout(page)
            self._margins(v)
            v.addWidget(self._title(
                "Compress video",
                "Make finished videos much smaller with the same look and clear voice. "
                "Your originals are never changed; a new “…_small.mp4” is saved."))
            self._compress_controls = []

            c = Card("Videos")
            r = QHBoxLayout()
            for text, fn in (("＋  Add videos…", self.choose_compress_files),
                             ("＋  Add folder…", self.choose_compress_folder),
                             ("Clear", self.clear_compress)):
                b = QPushButton(text)
                b.clicked.connect(fn)
                self._compress_controls.append(b)
                r.addWidget(b)
            r.addStretch(1)
            self.lbl_compress_summary = self._muted("")
            r.addWidget(self.lbl_compress_summary)
            c.lay.addLayout(r)
            t = QTableWidget(0, 4)
            t.setHorizontalHeaderLabels(["File", "Status", "Progress", "Detail"])
            hd = t.horizontalHeader()
            hd.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            hd.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
            hd.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
            hd.setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
            hd.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
            t.setColumnWidth(2, self.sc(170))
            t.verticalHeader().setVisible(False)
            t.verticalHeader().setDefaultSectionSize(self.sc(46))
            t.setAlternatingRowColors(True)
            t.setShowGrid(False)
            t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            t.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
            t.setMinimumHeight(self.sc(240))
            self.tbl_compress = t
            c.lay.addWidget(t)
            self.lbl_compress_hint = self._muted(
                "Nothing here yet. Add videos, or drop .mp4 files or a folder onto this window.")
            c.lay.addWidget(self.lbl_compress_hint)
            v.addWidget(c)

            c = Card("Compression")
            g = self._grid(c)
            self.cmb_level = self._combo([(x["label"], k) for k, x in COMPRESS_LEVELS.items()])
            self.cmb_level.setCurrentIndex(1)
            self.cmb_level.setFixedWidth(self.sc(380))
            self.cmb_cheight = self._combo([("Keep the original size", 0),
                                            ("At most 1080p", 1080), ("At most 720p", 720),
                                            ("At most 480p", 480)])
            self.cmb_cheight.setFixedWidth(self.sc(380))
            self._compress_controls += [self.cmb_level, self.cmb_cheight]
            self._row(g, 0, "How small", self.cmb_level)
            self._row(g, 1, "Picture size", self.cmb_cheight)
            r = QHBoxLayout()
            self.lbl_compress_out = QLabel("Next to each original video")
            self.lbl_compress_out.setObjectName("path")
            self.lbl_compress_out.setWordWrap(True)
            b = QPushButton("Choose folder…")
            b.clicked.connect(self.choose_compress_out)
            b2 = QPushButton("Reset")
            b2.clicked.connect(self.reset_compress_out)
            self._compress_controls += [b, b2]
            r.addWidget(self.lbl_compress_out, 1)
            r.addWidget(b)
            r.addWidget(b2)
            w = QWidget()
            w.setLayout(r)
            r.setContentsMargins(0, 0, 0, 0)
            self._row(g, 2, "Save in", w, span=True)
            v.addWidget(c)

            r = QHBoxLayout()
            self.btn_compress = QPushButton("▶   Compress videos")
            self.btn_compress.setObjectName("primary")
            self.btn_compress.setCursor(Qt.CursorShape.PointingHandCursor)
            self.btn_compress.setEnabled(False)
            self.btn_compress.clicked.connect(self.start_compress)
            self.btn_cancel_compress = QPushButton("Cancel")
            self.btn_cancel_compress.setObjectName("danger")
            self.btn_cancel_compress.setEnabled(False)
            self.btn_cancel_compress.clicked.connect(self.cancel_compress)
            r.addWidget(self.btn_compress, 4)
            r.addWidget(self.btn_cancel_compress, 1)
            v.addLayout(r)
            self.compress_bar = self._bar()
            self.compress_bar.setRange(0, 1000)
            v.addWidget(self.compress_bar)
            self.lbl_compress_status = QLabel("")
            v.addWidget(self.lbl_compress_status)
            v.addStretch(1)
            self._refresh_compress_table()
            return page

        # ---- list handling ---------------------------------------------------------
        def choose_compress_files(self):
            files, _ = QFileDialog.getOpenFileNames(
                self, "Add videos", "", "Video (*.mp4 *.m4v *.mov *.mkv *.avi *.webm *.wmv)")
            self.add_compress_files([Path(f) for f in files])

        def choose_compress_folder(self):
            d = QFileDialog.getExistingDirectory(self, "Add a folder of videos")
            if d:
                found = sorted(x for x in Path(d).iterdir() if x.suffix.lower() in VIDEO_EXT)
                if not found:
                    self.toast.show_message("No videos in that folder", "warn")
                self.add_compress_files(found)

        def add_compress_files(self, paths):
            if self._compress_running:
                self.toast.show_message("Wait for the current job to finish", "warn")
                return
            for p in map(Path, paths):
                if (p.suffix.lower() in VIDEO_EXT and p not in self.compress_files
                        and not p.stem.endswith("_small")):
                    self.compress_files.append(p)
            self._refresh_compress_table()

        def clear_compress(self):
            if self._compress_running:
                return
            self.compress_files.clear()
            self.compress_bar.set_target(0)
            self.lbl_compress_status.setText("")
            self._refresh_compress_table()

        def choose_compress_out(self):
            d = QFileDialog.getExistingDirectory(self, "Folder for the smaller videos")
            if d:
                self.compress_out = Path(d)
                self.lbl_compress_out.setText(str(d))

        def reset_compress_out(self):
            self.compress_out = None
            self.lbl_compress_out.setText("Next to each original video")

        def _refresh_compress_table(self):
            t = self.tbl_compress
            t.setRowCount(0)
            self._compress_bars = []
            for p in self.compress_files:
                r = t.rowCount()
                t.insertRow(r)
                try:
                    size = f"{p.stat().st_size / 1e6:.1f} MB"
                except OSError:
                    size = ""
                t.setItem(r, 0, QTableWidgetItem(p.name))
                t.setItem(r, 1, QTableWidgetItem("Waiting"))
                t.setItem(r, 3, QTableWidgetItem(size))
                bar = SmoothBar(thin=True, animated=bool(self.s["animations"]))
                self._bars.append(bar)
                wrap = QWidget()
                lay = QHBoxLayout(wrap)
                lay.setContentsMargins(8, 0, 8, 0)
                lay.addWidget(bar)
                t.setCellWidget(r, 2, wrap)
                self._compress_bars.append(bar)
                t.item(r, 1).setForeground(QColor(self.pal["muted"]))
            n = len(self.compress_files)
            self.lbl_compress_hint.setVisible(n == 0)
            self.lbl_compress_summary.setText(f"{n} video{'' if n == 1 else 's'}")
            self.btn_compress.setEnabled(n > 0 and not self._compress_running)

        def _set_crow(self, i, status=None, detail=None, kind=None):
            t = self.tbl_compress
            if i >= t.rowCount():
                return
            if status is not None:
                it = t.item(i, 1)
                it.setText(status)
                it.setForeground(QColor({"ok": self.pal["ok"], "err": self.pal["err"],
                                         "work": self.pal["accent"]}.get(kind, self.pal["muted"])))
            if detail is not None:
                t.item(i, 3).setText(detail)

        # ---- running -----------------------------------------------------------------
        def start_compress(self):
            if self._compress_running or not self.compress_files:
                return
            ff = find_ffmpeg()
            if not ff:
                self.go_to(self.PAGE_SETTINGS)
                self.toast.show_message("ffmpeg.exe is needed. Locate it here.", "warn")
                return
            self._refresh_compress_table()
            self._compress_results = []
            w = CompressWorker(self.compress_files, self.compress_out, ff,
                               self.cmb_level.currentData(), None,
                               self.cmb_cheight.currentData())
            w.file_started.connect(lambda i: self._set_crow(i, "Working", "", "work"))
            w.file_progress.connect(self._on_c_progress)
            w.file_finished.connect(self._on_c_finished)
            w.overall.connect(lambda f: self.compress_bar.set_target(int(f * 1000)))
            w.finished.connect(self._on_compress_done)
            self.compress_worker = w
            self._compress_running = True
            self._compress_t0 = time.time()
            self.lbl_compress_status.setStyleSheet("")
            self.compress_bar.set_target(0)
            for b in self._compress_controls:
                b.setEnabled(False)
            self.btn_compress.setEnabled(False)
            self.btn_cancel_compress.setEnabled(True)
            w.start()

        def cancel_compress(self):
            if self.compress_worker:
                self.compress_worker.cancel()
            self.btn_cancel_compress.setEnabled(False)
            self.lbl_compress_status.setText("Cancelling…")

        @Slot(int, int)
        def _on_c_progress(self, i, pct):
            if i < len(self._compress_bars):
                self._compress_bars[i].set_target(pct)

        @Slot(int, bool, str, object)
        def _on_c_finished(self, i, ok, msg, out):
            self._compress_results.append((ok, out))
            if i < len(self._compress_bars):
                self._compress_bars[i].set_target(100 if ok else 0)
            if ok:
                self._set_crow(i, "✔  Done", msg, "ok")
            elif msg == "cancelled":
                self._set_crow(i, "Cancelled", "", None)
            else:
                self._set_crow(i, "✖  Failed", msg, "err")

        @Slot()
        def _on_compress_done(self):
            self._compress_running = False
            self.compress_worker = None
            for b in self._compress_controls:
                b.setEnabled(True)
            self.btn_cancel_compress.setEnabled(False)
            self.btn_compress.setEnabled(bool(self.compress_files))
            res = getattr(self, "_compress_results", [])
            ok = sum(1 for r in res if r[0])
            bad = sum(1 for r in res if not r[0])
            el = fmt_elapsed(time.time() - self._compress_t0)
            if ok and not bad:
                self.compress_bar.set_target(1000)
                self._set_status(self.lbl_compress_status, f"✔  {ok} video{'' if ok == 1 else 's'} done in {el}", "ok")
                self.toast.show_message("Compression finished", "ok")
            elif bad:
                self._set_status(self.lbl_compress_status, f"{ok} done, {bad} stopped. See the Detail column.", "err")
            else:
                self.lbl_compress_status.setText("Cancelled")


        # ======================= STEP 2: EXPORT VIDEO ==============================
        def _build_export_page(self):
            page = QWidget()
            page.setObjectName("page")
            v = QVBoxLayout(page)
            self._margins(v)
            v.addWidget(self._title(
                "Export video",
                "Turn presentations with narration into MP4 videos. Presentations "
                "merged on the first page appear here automatically."))
            self._export_controls = []

            c = Card("Presentations")
            r = QHBoxLayout()
            for text, fn in (("＋  Add files…", self.choose_export_files),
                             ("＋  Add folder…", self.choose_export_folder),
                             ("Clear", self.clear_export)):
                b = QPushButton(text)
                b.clicked.connect(fn)
                self._export_controls.append(b)
                r.addWidget(b)
            r.addStretch(1)
            self.lbl_export_summary = self._muted("")
            r.addWidget(self.lbl_export_summary)
            c.lay.addLayout(r)
            t = QTableWidget(0, 4)
            t.setHorizontalHeaderLabels(["File", "Status", "Progress", "Detail"])
            hd = t.horizontalHeader()
            hd.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            hd.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
            hd.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
            hd.setSectionResizeMode(2, QHeaderView.ResizeMode.Fixed)
            hd.setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
            t.setColumnWidth(2, self.sc(170))
            t.verticalHeader().setVisible(False)
            t.verticalHeader().setDefaultSectionSize(46)
            t.setAlternatingRowColors(True)
            t.setShowGrid(False)
            t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
            t.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
            t.setMinimumHeight(300)
            self.tbl_export = t
            c.lay.addWidget(t)
            self.lbl_export_hint = self._muted(
                "Nothing here yet. Add presentations, or drop .pptx files or a folder onto this window.")
            c.lay.addWidget(self.lbl_export_hint)
            v.addWidget(c)

            c = Card("Save videos in")
            r = QHBoxLayout()
            self.lbl_export_out = QLabel("—")
            self.lbl_export_out.setObjectName("path")
            self.lbl_export_out.setWordWrap(True)
            b = QPushButton("Choose…")
            b.clicked.connect(self.choose_export_out)
            self._export_controls.append(b)
            r.addWidget(self.lbl_export_out, 1)
            r.addWidget(b)
            c.lay.addLayout(r)
            self.lbl_export_opts = self._muted("")
            c.lay.addWidget(self.lbl_export_opts)
            v.addWidget(c)
            self._update_export_out_label()

            r = QHBoxLayout()
            self.btn_export = QPushButton("▶   Start export")
            self.btn_export.setObjectName("primary")
            self.btn_export.setCursor(Qt.CursorShape.PointingHandCursor)
            self.btn_export.clicked.connect(self.start_export)
            self.btn_cancel_export = QPushButton("Cancel")
            self.btn_cancel_export.setObjectName("danger")
            self.btn_cancel_export.setEnabled(False)
            self.btn_cancel_export.clicked.connect(self.cancel_export)
            r.addWidget(self.btn_export, 4)
            r.addWidget(self.btn_cancel_export, 1)
            v.addLayout(r)
            self.export_bar = self._bar()
            self.export_bar.setRange(0, 1000)
            self.export_bar.setFormat("%p%")
            v.addWidget(self.export_bar)
            self.lbl_export_status = QLabel("")
            v.addWidget(self.lbl_export_status)
            v.addStretch(1)
            self._refresh_export_table()
            return page

        def update_export_summary(self):
            if not hasattr(self, "lbl_export_opts"):
                return
            n = self.s["workers"]
            self.lbl_export_opts.setText(
                f"{self.s['height']}p  ·  {self.s['fps']} fps  ·  sound "
                f"{audio_profile(self.s['audio_quality'])['kbps']} kbps  ·  {n} file{'' if n == 1 else 's'} "
                f"at a time   (change in Settings)")

        def _update_export_out_label(self):
            if hasattr(self, "lbl_export_out"):
                self.lbl_export_out.setText(
                    str(self.export_out) if self.export_out
                    else "Not chosen yet. Click “Choose…”")

        # ---- list handling ---------------------------------------------------------------
        def choose_export_files(self):
            files, _ = QFileDialog.getOpenFileNames(
                self, "Add presentations", "", "PowerPoint (*.pptx *.pptm)")
            self.add_export_decks([Path(f) for f in files])

        def choose_export_folder(self):
            d = QFileDialog.getExistingDirectory(self, "Add a folder of presentations")
            if d:
                found = sorted(Path(d).glob("*.pptx")) + sorted(Path(d).glob("*.pptm"))
                if not found:
                    self.toast.show_message("No .pptx files in that folder", "warn")
                self.add_export_decks(found)

        def add_export_decks(self, paths):
            if self._export_running:
                self.toast.show_message("Wait for the current export to finish", "warn")
                return
            for p in map(Path, paths):
                if p.name.startswith("~$") or p.suffix.lower() not in (".pptx", ".pptm"):
                    continue
                if p not in self.export_decks:
                    self.export_decks.append(p)
            self._refresh_export_table()

        def clear_export(self):
            if self._export_running:
                return
            self.export_decks.clear()
            self.export_bar.set_target(0)
            self.lbl_export_status.setText("")
            self._refresh_export_table()

        def choose_export_out(self):
            d = QFileDialog.getExistingDirectory(
                self, "Folder for the videos", str(self.export_out or ""))
            if d:
                self.export_out, self.export_out_manual = Path(d), True
                self._update_export_out_label()

        def _refresh_export_table(self):
            t = self.tbl_export
            t.setRowCount(0)
            self._export_bars = []
            for d in self.export_decks:
                r = t.rowCount()
                t.insertRow(r)
                t.setItem(r, 0, QTableWidgetItem(d.name))
                t.setItem(r, 1, QTableWidgetItem("Waiting"))
                t.setItem(r, 3, QTableWidgetItem(""))
                bar = SmoothBar(thin=True, animated=bool(self.s["animations"]))
                self._bars.append(bar)
                wrap = QWidget()
                lay = QHBoxLayout(wrap)
                lay.setContentsMargins(8, 0, 8, 0)
                lay.addWidget(bar)
                t.setCellWidget(r, 2, wrap)
                self._export_bars.append(bar)
                t.item(r, 1).setForeground(QColor(self.pal["muted"]))
            n = len(self.export_decks)
            self.lbl_export_hint.setVisible(n == 0)
            self.lbl_export_summary.setText(f"{n} presentation{'' if n == 1 else 's'}")
            self.btn_export.setEnabled(n > 0 and not self._export_running)

        def _set_row(self, i, status=None, detail=None, kind=None):
            t = self.tbl_export
            if i >= t.rowCount():
                return
            if status is not None:
                it = t.item(i, 1)
                it.setText(status)
                color = {"ok": self.pal["ok"], "err": self.pal["err"],
                         "work": self.pal["accent"]}.get(kind, self.pal["muted"])
                it.setForeground(QColor(color))
            if detail is not None:
                t.item(i, 3).setText(detail)

        # ---- running the export -------------------------------------------------------------
        def start_export(self):
            if self._export_running or not self.export_decks:
                return
            if not self._check_platform():
                return
            ff = find_ffmpeg()
            if not ff:
                self.go_to(self.PAGE_SETTINGS)
                self.toast.show_message("ffmpeg.exe is needed. Locate it here.", "warn")
                return
            if self.export_out is None:
                self.choose_export_out()
                if self.export_out is None:
                    return
            self._refresh_export_table()
            self._export_results = []
            opts = dict(height=self.s["height"], fps=self.s["fps"],
                        default_dur=self.s["silent_sec"], preset=self.s["preset"],
                        crf=self.s["crf"], quality=self.s["audio_quality"],
                        convert="never",
                        seg_workers=max(1, min(4, (os.cpu_count() or 2) // 2)))
            w = ExportWorker(self.export_decks, self.export_out, ff,
                             self.s["workers"], self.s["restart_every"], opts)
            w.file_started.connect(self._on_ex_started)
            w.file_progress.connect(self._on_ex_progress)
            w.file_finished.connect(self._on_ex_finished)
            w.overall.connect(self._on_ex_overall)
            w.finished.connect(self._on_export_done)
            self.export_worker = w
            self._export_running = True
            self._export_t0 = time.time()
            self.lbl_export_status.setStyleSheet("")
            self.export_bar.set_target(0)
            for b in self._export_controls:
                b.setEnabled(False)
            self.btn_export.setEnabled(False)
            self.btn_cancel_export.setEnabled(True)
            w.start()

        def cancel_export(self):
            if self.export_worker:
                self.export_worker.cancel()
            self.btn_cancel_export.setEnabled(False)
            self.lbl_export_status.setText("Cancelling after the current slide…")

        @Slot(int)
        def _on_ex_started(self, i):
            self._set_row(i, "Starting…", "Opening PowerPoint", "work")

        @Slot(int, str, int)
        def _on_ex_progress(self, i, stage, pct):
            self._set_row(i, "Working", stage, "work")
            if i < len(self._export_bars):
                self._export_bars[i].set_target(pct)

        @Slot(object)
        def _on_ex_finished(self, r):
            self._export_results.append(r)
            if r.index < len(self._export_bars):
                self._export_bars[r.index].set_target(100 if r.success else 0)
            if r.success:
                self._set_row(r.index, "✔  Done",
                              f"{r.size_bytes / 1e6:.1f} MB  ·  {r.message}  ·  {r.elapsed_s:.0f}s", "ok")
            elif r.message == "cancelled":
                self._set_row(r.index, "Cancelled", "", None)
            else:
                self._set_row(r.index, "✖  Failed", r.message, "err")

        @Slot(int, int, float)
        def _on_ex_overall(self, done, total, frac):
            self.export_bar.set_target(int(frac * 1000))

        @Slot()
        def _on_export_done(self):
            self._export_running = False
            self.export_worker = None
            for b in self._export_controls:
                b.setEnabled(True)
            self.btn_cancel_export.setEnabled(False)
            self.btn_export.setEnabled(bool(self.export_decks))
            res = getattr(self, "_export_results", [])
            ok = sum(1 for r in res if r.success)
            bad = sum(1 for r in res if not r.success and r.message != "cancelled")
            el = fmt_elapsed(time.time() - self._export_t0)
            if ok and not bad:
                self.export_bar.set_target(1000)
                self._set_status(self.lbl_export_status,
                                 f"✔  {ok} video{'' if ok == 1 else 's'} ready in {el}", "ok")
                self.toast.show_message(f"Export finished: {ok} video(s)", "ok")
            elif bad:
                self._set_status(self.lbl_export_status,
                                 f"{ok} done, {bad} failed. See the Detail column.", "err")
                self.toast.show_message(f"{bad} file(s) failed", "err")
            else:
                self.lbl_export_status.setText("Cancelled")


# ===========================================================================
# GUI entry point
# ===========================================================================
def run_gui():
    if not HAVE_QT:
        print("The window needs PySide6:   pip install PySide6", file=sys.stderr)
        return 2
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    win = MainWindow()
    win.show()
    return app.exec()


# ===========================================================================
# CLI
# ===========================================================================
def _export_opts(a):
    return dict(height=a.height, fps=a.fps, default_dur=a.default_duration,
                preset=a.preset, crf=a.crf,
                quality=getattr(a, "audio_quality", "balanced"), convert="never",
                seg_workers=max(1, min(4, (os.cpu_count() or 2) // 2)))


def _add_video_args(p):
    p.add_argument("--height", type=int, default=1080, choices=[1080, 720, 480])
    p.add_argument("--fps", type=int, default=10)
    p.add_argument("--default-duration", type=float, default=5.0)
    p.add_argument("--preset", default="veryfast",
                   choices=["ultrafast", "veryfast", "fast", "medium"])
    p.add_argument("--crf", type=int, default=23)
    p.add_argument("--ffmpeg", type=str, default=None)
    p.add_argument("--audio-quality", choices=list(AUDIO_PROFILES), default="balanced",
                   help="sound size in the video (default balanced = 64 kbps mono)")


def run_merge_cli(argv):
    p = argparse.ArgumentParser(
        prog="pptx_fast.py merge",
        description="Step 1: put one audio file on each slide of a presentation.")
    p.add_argument("deck", type=Path)
    p.add_argument("audio", type=Path, nargs="+", help="audio files and/or folders")
    p.add_argument("-o", "--output", type=Path, default=None,
                   help="default: <deck>_narrated.pptx next to the original")
    p.add_argument("--mode", choices=["order", "number"], default="order")
    p.add_argument("--skip-hidden", action="store_true")
    p.add_argument("--pad", type=float, default=0.5, help="pause after narration (s)")
    p.add_argument("--keep-existing-audio", action="store_true")
    p.add_argument("--no-timings", action="store_true")
    p.add_argument("--export", type=Path, default=None,
                   help="Step 2 right away: also write this MP4")
    p.add_argument("--video-only", type=Path, default=None, metavar="MP4",
                   help="fastest: make this MP4 directly, without saving a merged presentation")
    p.add_argument("--convert", choices=list(AUDIO_CONVERT_MODES), default="smart",
                   help="convert audio files for PowerPoint: smart (default), always, never")
    _add_video_args(p)
    a = p.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    if a.ffmpeg:
        set_ffmpeg_path(a.ffmpeg)
    ff = find_ffmpeg()
    out = a.output or a.deck.with_name(a.deck.stem + "_narrated" + (
        ".pptm" if a.deck.suffix.lower() == ".pptm" else ".pptx"))
    ppt = PowerPointApp()
    try:
        if a.video_only:
            if not ff:
                log.error("ffmpeg not found (use --ffmpeg PATH)")
                return 2
            o = _export_opts(a)
            o.pop("convert")
            r = merge_deck_to_video(ppt, a.deck, a.audio, a.video_only, ff, mode=a.mode,
                                    skip_hidden=a.skip_hidden, pad=a.pad,
                                    replace_existing=not a.keep_existing_audio,
                                    set_timings=not a.no_timings, convert=a.convert, **o)
            for w in r.warnings:
                log.warning(w)
            log.info("%s: %s", "OK" if r.success else "FAILED", r.message)
            return 0 if r.success else 1
        r = merge_deck(ppt, a.deck, a.audio, out, ffmpeg=ff, mode=a.mode,
                       skip_hidden=a.skip_hidden, pad=a.pad,
                       replace_existing=not a.keep_existing_audio,
                       set_timings=not a.no_timings, convert=a.convert,
                       quality=a.audio_quality)
        for w in r.warnings:
            log.warning(w)
        if not r.success:
            log.error("Merge failed: %s", r.message)
            return 1
        log.info("Merged: %s (%s)", r.out, r.message)
        if a.export:
            if not ff:
                log.error("ffmpeg not found (use --ffmpeg PATH)")
                return 2
            v = convert_deck(ppt, r.out, a.export, ff, **_export_opts(a))
            log.info("%s: %s", "OK" if v.success else "FAILED", v.message)
            return 0 if v.success else 1
        return 0
    finally:
        ppt.close()


def run_compress_cli(argv):
    p = argparse.ArgumentParser(
        prog="pptx_fast.py compress",
        description="Make finished videos much smaller (originals are kept).")
    p.add_argument("videos", type=Path, nargs="+", help="video files and/or folders")
    p.add_argument("-o", "--output-dir", type=Path, default=None)
    p.add_argument("--level", choices=list(COMPRESS_LEVELS), default="normal")
    p.add_argument("--height", type=int, default=0, help="0 = keep the size")
    p.add_argument("--ffmpeg", type=str, default=None)
    a = p.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    if a.ffmpeg:
        set_ffmpeg_path(a.ffmpeg)
    ff = find_ffmpeg()
    if not ff:
        log.error("ffmpeg not found (use --ffmpeg PATH)")
        return 2
    files = []
    for x in a.videos:
        files += sorted(f for f in x.iterdir() if f.suffix.lower() in VIDEO_EXT) \
            if x.is_dir() else [x]
    bad = 0
    for f in files:
        dst = (a.output_dir or f.parent) / f"{f.stem}_small.mp4"
        try:
            ok, msg = compress_video(ff, f, dst, a.level, None, a.height)
            log.info("%s: %s", f.name, msg)
        except Exception as e:
            bad += 1
            log.error("%s: %s", f.name, e)
    return 1 if bad else 0


def run_cli(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] == "merge":
        return run_merge_cli(argv[1:])
    if argv and argv[0] == "compress":
        return run_compress_cli(argv[1:])
    p = argparse.ArgumentParser(description="Step 2: narrated PPTX -> MP4 (fast).",
                                epilog="Step 1 (merge audio):  pptx_fast.py merge --help")
    p.add_argument("input", nargs="?", type=Path)
    p.add_argument("output", nargs="?", type=Path)
    p.add_argument("--batch", action="store_true")
    p.add_argument("--workers", type=int, default=1)
    _add_video_args(p)
    a = p.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    if a.ffmpeg:
        set_ffmpeg_path(a.ffmpeg)
    ff = find_ffmpeg()
    if not ff:
        log.error("ffmpeg not found (use --ffmpeg PATH or put ffmpeg.exe next to the script)")
        return 2
    if a.input is None or a.output is None:
        log.error("Need INPUT and OUTPUT")
        return 2
    opts = _export_opts(a)
    if a.batch:
        decks = sorted(p for ext in ("*.pptx", "*.pptm")
                       for p in a.input.glob(ext) if not p.name.startswith("~$"))
        if not decks:
            log.error("No presentations in %s", a.input)
            return 1
        res = run_batch(decks, a.output, ff, workers=a.workers,
                        on_result=lambda r: log.info(
                            "[%s] %s %s", "OK" if r.success else "ERR",
                            r.pptx.name, r.message), **opts)
        ok = sum(r.success for r in res)
        log.info("Done: %d/%d succeeded", ok, len(res))
        return 0 if ok == len(res) else 1
    ppt = PowerPointApp()
    try:
        r = convert_deck(ppt, a.input, a.output, ff, **opts)
    finally:
        ppt.close()
    log.info("%s: %s", "OK" if r.success else "FAILED", r.message)
    return 0 if r.success else 1


# ===========================================================================
# v3.1 additions: log file + Logs panel in Settings, copyable errors,
# and a compressor that survives "Error muxing a packet" failures
# ===========================================================================
import collections as _collections
import logging.handlers as _lh

LOG_FILE = Path.home() / ".pptx_fast.log"


class _MemoryLog(logging.Handler):
    """Fallback copy of the log when the log file cannot be written."""

    def __init__(self):
        super().__init__()
        self.lines = _collections.deque(maxlen=3000)

    def emit(self, record):
        try:
            self.lines.append(self.format(record))
        except Exception:
            pass


MEMLOG = _MemoryLog()


def setup_logging():
    if getattr(log, "_v31", False):
        return
    log._v31 = True
    log.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%Y-%m-%d %H:%M:%S")
    MEMLOG.setFormatter(fmt)
    log.addHandler(MEMLOG)
    try:
        fh = _lh.RotatingFileHandler(LOG_FILE, maxBytes=1_000_000, backupCount=2,
                                     encoding="utf-8")
        fh.setFormatter(fmt)
        log.addHandler(fh)
    except Exception:
        pass

    def _hook(et, ev, tb):
        log.error("Uncaught error", exc_info=(et, ev, tb))
        sys.__excepthook__(et, ev, tb)
    sys.excepthook = _hook
    try:
        threading.excepthook = lambda a: log.error(
            "Uncaught error in thread %s", getattr(a.thread, "name", "?"),
            exc_info=(a.exc_type, a.exc_value, a.exc_traceback))
    except Exception:
        pass
    log.info("---- started  python %s  %s  ffmpeg: %s", sys.version.split()[0],
             sys.platform, find_ffmpeg() or "not found")


setup_logging()


def _cmd_text(cmd):
    return " ".join(f'"{c}"' if " " in str(c) else str(c) for c in cmd)


def _tail(text, n=1500):
    text = (text or "").strip()
    return text if len(text) <= n else "…" + text[-n:]


def _run(cmd):                                    # replaces the shorter original
    log.debug("ffmpeg: %s", _cmd_text(cmd))
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", creationflags=NOWIN)
    if p.returncode != 0:
        log.error("ffmpeg failed (exit %s)\n  command: %s\n  output: %s",
                  p.returncode, _cmd_text(cmd), (p.stderr or "").strip())
        raise RuntimeError("ffmpeg failed: " + _tail(p.stderr))


def _ffmpeg_stream(cmd, total, progress, cancel):
    """Run ffmpeg with -progress; raises RuntimeError with the real message."""
    cmd = list(cmd)
    cmd[1:1] = ["-nostats", "-progress", "pipe:1"]
    log.info("ffmpeg: %s", _cmd_text(cmd))
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            text=True, encoding="utf-8", errors="replace",
                            creationflags=NOWIN)
    err = []
    th = threading.Thread(target=lambda: err.append(proc.stderr.read()), daemon=True)
    th.start()
    for line in proc.stdout:
        if cancel():
            proc.kill()
            proc.wait()
            raise InterruptedError("cancelled")
        if line.startswith(("out_time_us=", "out_time_ms=")):
            try:
                t = int(line.split("=")[1]) / 1e6
            except ValueError:
                continue
            if progress and total:
                progress("Compressing", min(t, total), total)
    proc.wait()
    th.join(2)
    text = "".join(err)
    if proc.returncode != 0:
        log.error("ffmpeg failed (exit %s)\n  command: %s\n  output: %s",
                  proc.returncode, _cmd_text(cmd), text.strip())
        raise RuntimeError("ffmpeg failed: " + _tail(text))


def _video_info_lines(ffmpeg, src):
    """The 'Stream #' lines of a file, for the log and for error messages."""
    try:
        p = subprocess.run([ffmpeg, "-hide_banner", "-i", str(src)], capture_output=True,
                           text=True, encoding="utf-8", errors="replace", creationflags=NOWIN)
        return [l.strip() for l in p.stderr.splitlines()
                if "Stream #" in l or "Duration:" in l]
    except Exception:
        return []


def _guess_fps(lines):
    """A sensible constant frame rate for a source with odd timestamps."""
    for l in lines:
        if " Video:" in l:
            m = re.search(r"(\d+(?:\.\d+)?)\s*tbr", l) or re.search(r"(\d+(?:\.\d+)?)\s*fps", l)
            if m:
                v = float(m.group(1))
                if 1 <= v <= 60:
                    return int(min(30, max(5, round(v))))
    return 10


def compress_video(ffmpeg, src, dst, level="normal", quality=None, height=0,
                   progress=None, cancel=lambda: False):
    """Much smaller copy of a video. Several attempts, from the normal one to
    methods that repair odd timestamps (screen recordings with long still
    gaps break MP4's 32-bit time counters) and finally a .mkv. Returns (ok, message)."""
    src, dst = Path(src), Path(dst)
    compress_video.last_output = dst
    lv = COMPRESS_LEVELS.get(level, COMPRESS_LEVELS["normal"])
    quality = quality or {"light": "high", "normal": "balanced", "max": "small"}[level]
    prof = audio_profile(quality)
    info = probe_audio(ffmpeg, src)
    total = (info.get("duration") if info else None) or media_duration(ffmpeg, src) or 0
    lines = _video_info_lines(ffmpeg, src)
    fps = _guess_fps(lines)
    if height:
        vf = f"scale=-2:'min({int(height)},ih)'"
    else:
        vf = "scale=trunc(iw/2)*2:trunc(ih/2)*2"
    vf += ",format=yuv420p"
    vargs = ["-c:v", "libx264", "-preset", "slow", "-crf", str(lv["crf"]),
             "-tune", "stillimage", "-vf", vf]
    aargs = ["-c:a", "aac", "-b:a", f"{prof['kbps']}k", "-ac", str(prof["channels"]),
             "-ar", "44100"]
    has_audio = bool(info and info.get("codec"))
    log.info("compress: %s -> %s  level=%s audio=%s height=%s\n  source: %s",
             src, dst, level, quality, height or "keep", "\n          ".join(lines) or "unreadable")
    dst.parent.mkdir(parents=True, exist_ok=True)
    part = dst.with_name(dst.stem + ".part.mp4")
    base = [ffmpeg, "-y", "-hide_banner", "-loglevel", "error"]
    ts = ["-video_track_timescale", "90000"]          # keeps long gaps inside 32-bit counters
    tidy = ["-sn", "-dn", "-map_metadata", "-1", "-map_chapters", "-1",
            "-avoid_negative_ts", "make_zero", "-max_muxing_queue_size", "4096"]
    cfr = ["-fps_mode", "cfr", "-r", str(fps)]
    # (name, input options, output options)
    attempts = [
        ("standard", [], ["-sn", "-dn"] + ts),
        ("repaired timestamps", ["-fflags", "+genpts"], tidy + ts),
        (f"constant {fps} fps", ["-fflags", "+genpts"], tidy + ts + cfr),
    ]
    errors = []

    def finish(name, path, final):
        os.replace(path, final)
        compress_video.last_output = final
        msg = f"{src.stat().st_size / 1e6:.1f} MB → {final.stat().st_size / 1e6:.1f} MB"
        if final.suffix != dst.suffix:
            msg += f"  (saved as {final.suffix}: the MP4 writer refused this video)"
        log.info("compress OK (%s): %s", name, msg)
        return True, msg

    maps = ["-map", "0:v:0"] + (["-map", "0:a:0"] if has_audio else [])
    for name, pre, extra in attempts:
        if cancel():
            raise InterruptedError("cancelled")
        part.unlink(missing_ok=True)
        cmd = (base + pre + ["-i", str(src)] + maps + vargs
               + (aargs if has_audio else []) + extra
               + ["-movflags", "+faststart", str(part)])
        try:
            _ffmpeg_stream(cmd, total, progress, cancel)
            return finish(name, part, dst)
        except InterruptedError:
            part.unlink(missing_ok=True)
            raise
        except Exception as e:
            errors.append(f"[{name}] {e}")
            log.warning("compress attempt '%s' failed: %s", name, e)
            part.unlink(missing_ok=True)

    # last resorts: Matroska accepts timestamps MP4 cannot. First try to turn that
    # into an MP4 again, otherwise keep the .mkv (still much smaller).
    tmpd = Path(tempfile.mkdtemp(prefix="pptxcomp_"))
    mkv_final = dst.with_suffix(".mkv")
    try:
        mkv = tmpd / "v.mkv"
        cmd = (base + ["-fflags", "+genpts", "-i", str(src)] + maps + vargs
               + (aargs if has_audio else []) + ["-sn", "-dn"] + cfr + [str(mkv)])
        _ffmpeg_stream(cmd, total, progress, cancel)
        try:
            _run(base + ["-i", str(mkv), "-c", "copy"] + ts + ["-movflags", "+faststart", str(part)])
            return finish("via mkv", part, dst)
        except RuntimeError as e:
            errors.append(f"[mkv to mp4] {e}")
            part.unlink(missing_ok=True)
        shutil.copyfile(mkv, mkv.with_name("keep.mkv"))
        os.replace(mkv.with_name("keep.mkv"), mkv_final)
        compress_video.last_output = mkv_final
        msg = (f"{src.stat().st_size / 1e6:.1f} MB → {mkv_final.stat().st_size / 1e6:.1f} MB"
               f"  (saved as .mkv: the MP4 writer refused this video)")
        log.info("compress OK (mkv): %s", msg)
        return True, msg
    except InterruptedError:
        raise
    except Exception as e:
        errors.append(f"[mkv] {e}")
        log.error("compress failed for %s", src)
        raise RuntimeError("Compression failed (all attempts).\nSource: "
                           + " | ".join(lines[:3]) + "\n" + "\n".join(errors))
    finally:
        part.unlink(missing_ok=True)
        shutil.rmtree(tmpd, ignore_errors=True)


# ---------------------------------------------------------------------------
# Window additions (only when Qt is available)
# ---------------------------------------------------------------------------
if HAVE_QT:
    from PySide6.QtCore import QTimer as _QTimer, QUrl as _QUrl
    from PySide6.QtGui import QDesktopServices as _QDS, QFont as _QFont
    from PySide6.QtWidgets import QMenu as _QMenu, QPlainTextEdit as _QPlainTextEdit

    def _read_log_text(max_bytes=250_000):
        try:
            size = LOG_FILE.stat().st_size
            with open(LOG_FILE, "rb") as f:
                if size > max_bytes:
                    f.seek(size - max_bytes)
                    f.readline()
                return f.read().decode("utf-8", "replace")
        except OSError:
            return "\n".join(MEMLOG.lines)

    def _short(text, n=150):
        one = " ".join(str(text).split())
        return one if len(one) <= n else one[:n - 1] + "…"

    def _copy_text(self, text, note="Copied"):
        QApplication.clipboard().setText(text)
        self.toast.show_message(note, "ok")

    def _build_log_card(self):
        c = Card("Logs")
        c.lay.addWidget(self._muted(
            f"Everything the tool does is recorded here, including the complete ffmpeg "
            f"messages when something fails. The same text is saved in {LOG_FILE}"))
        box = _QPlainTextEdit()
        box.setReadOnly(True)
        box.setLineWrapMode(_QPlainTextEdit.LineWrapMode.NoWrap)
        f = _QFont("Consolas")
        f.setStyleHint(_QFont.StyleHint.Monospace)
        f.setPointSize(9)
        box.setFont(f)
        box.setMinimumHeight(self.sc(280))
        self.txt_log = box
        c.lay.addWidget(box)
        r = QHBoxLayout()
        self._log_last = None

        def refresh(force=False):
            try:
                st = LOG_FILE.stat()
                key = (st.st_size, st.st_mtime)
            except OSError:
                key = len(MEMLOG.lines)
            if not force and key == self._log_last:
                return
            self._log_last = key
            bar = box.verticalScrollBar()
            at_end = bar.value() >= bar.maximum() - 4
            box.setPlainText(_read_log_text())
            if at_end or force:
                bar.setValue(bar.maximum())

        def copy_all():
            self._copy_text(_read_log_text(), "Log copied")

        def copy_last_error():
            text = _read_log_text()
            i = text.rfind(" ERROR ")
            if i < 0:
                self.toast.show_message("No errors in the log", "ok")
                return
            i = text.rfind("\n", 0, i) + 1
            self._copy_text(text[i:], "Last error copied")

        def open_folder():
            _QDS.openUrl(_QUrl.fromLocalFile(str(LOG_FILE.parent)))

        def clear():
            try:
                open(LOG_FILE, "w", encoding="utf-8").close()
            except OSError:
                pass
            MEMLOG.lines.clear()
            refresh(True)

        for text, fn in (("Copy log", copy_all), ("Copy last error", copy_last_error),
                         ("Open folder", open_folder), ("Clear", clear)):
            b = QPushButton(text)
            b.clicked.connect(fn)
            r.addWidget(b)
        r.addStretch(1)
        c.lay.addLayout(r)
        t = _QTimer(self)
        t.setInterval(1000)
        t.timeout.connect(lambda: box.isVisible() and refresh())
        t.start()
        self._log_timer = t
        refresh(True)
        return c

    _orig_settings_page = MainWindow._build_settings_page

    def _settings_page_with_logs(self):
        page = _orig_settings_page(self)
        lay = page.layout()
        lay.insertWidget(max(0, lay.count() - 2), self._build_log_card())
        return page

    def _row_text(self, t, row):
        parts = [t.item(row, c).text() for c in (0, 1) if t.item(row, c)]
        it = t.item(row, 3)
        full = (it.data(Qt.ItemDataRole.UserRole) if it else None) or (it.text() if it else "")
        return "  —  ".join(parts + ([full] if full else []))

    def _copy_row(self, t, row):
        self._copy_text(self._row_text(t, row), "Details copied")

    def _wire_table(self, t):
        t.cellDoubleClicked.connect(lambda r_, c_, t=t: self._copy_row(t, r_))
        t.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)

        def menu(pos, t=t):
            row = t.rowAt(pos.y())
            if row < 0:
                return
            m = _QMenu(t)
            a = m.addAction("Copy details")
            if m.exec(t.viewport().mapToGlobal(pos)) is a:
                self._copy_row(t, row)
        t.customContextMenuRequested.connect(menu)

    def _wrap_page(orig, attr):
        def build(self):
            page = orig(self)
            self._wire_table(getattr(self, attr))
            return page
        return build

    def _wrap_detail(orig, attr):
        def setter(self, i, status=None, detail=None, kind=None):
            orig(self, i, status, detail, kind)
            t = getattr(self, attr)
            if detail and i < t.rowCount() and t.item(i, 3):
                it = t.item(i, 3)
                it.setData(Qt.ItemDataRole.UserRole, detail)
                it.setToolTip(detail if len(detail) < 1500 else detail[:1500] + "…")
                if len(detail) > 150 or "\n" in detail:
                    it.setText(_short(detail) + "   (double-click to copy all)")
        return setter

    def _wrap_slot(orig, sig, fmt):
        def slot(self, *a):
            try:
                fmt(self, *a)
            except Exception:
                pass
            return orig(self, *a)
        return slot

    def _log_export(self, r):
        (log.info if r.success else log.error)(
            "export %s: %s  %s", Path(r.pptx).name, "OK" if r.success else "FAILED", r.message)

    def _log_compress(self, i, ok, msg, out):
        name = self.compress_files[i].name if i < len(self.compress_files) else i
        (log.info if ok else log.error)("compress %s: %s  %s", name,
                                        "OK" if ok else "FAILED", msg)

    def _log_merge(self, r):
        (log.info if r.success else log.error)("merge: %s  %s", r.message,
                                               "; ".join(r.warnings or []))

    MainWindow._copy_text = _copy_text
    MainWindow._build_log_card = _build_log_card
    MainWindow._build_settings_page = _settings_page_with_logs
    MainWindow._copy_row = _copy_row
    MainWindow._wire_table = _wire_table
    MainWindow._build_export_page = _wrap_page(MainWindow._build_export_page, "tbl_export")
    MainWindow._build_compress_page = _wrap_page(MainWindow._build_compress_page, "tbl_compress")
    MainWindow._set_row = _wrap_detail(MainWindow._set_row, "tbl_export")
    MainWindow._set_crow = _wrap_detail(MainWindow._set_crow, "tbl_compress")
    MainWindow._on_ex_finished = _wrap_slot(MainWindow._on_ex_finished, (object,), _log_export)
    MainWindow._on_c_finished = _wrap_slot(MainWindow._on_c_finished,
                                           (int, bool, str, object), _log_compress)
    MainWindow._on_merge_done = _wrap_slot(MainWindow._on_merge_done, (object,), _log_merge)
    MainWindow._row_text = _row_text

# ===== end of v3.1 additions =====



if __name__ == "__main__":
    if len(sys.argv) == 1:
        sys.exit(run_gui())
    else:
        sys.exit(run_cli())
