#!/usr/bin/env python3
"""
photo_report.py - Build an Excel report describing every photo in a folder tree.

For each image found (recursively) the report lists:
  * file name, folder, full path, size, format, pixel dimensions
  * when it was taken and with what: camera, lens, focal length, aperture,
    shutter speed, ISO, exposure compensation, computed exposure value (EV),
    exposure program, metering, flash, white balance, GPS position
  * what is in it (via a vision AI model): the main subject, details about the
    subject, the setting, people, key objects, lighting, composition, mood,
    colours, technical-quality notes, a one-line "highlight" and keywords
  * an optional thumbnail embedded in the spreadsheet

Runs on Windows, macOS and Linux with Python 3.9+.

Quick start
-----------
    pip install -r requirements.txt
    # Cloud AI (best descriptions) - needs an Anthropic API key:
    set ANTHROPIC_API_KEY=sk-ant-...          (Windows)
    export ANTHROPIC_API_KEY=sk-ant-...       (macOS / Linux)
    python photo_report.py "D:\\Pictures"

    # Fully local / private AI via Ollama (https://ollama.com):
    ollama pull gemma3
    python photo_report.py ~/Pictures --analyzer ollama

    # Metadata only, no AI:
    python photo_report.py ~/Pictures --analyzer none

Run `python photo_report.py --help` for all options.
"""
from __future__ import annotations

import argparse
import base64
import concurrent.futures as cf
import datetime as dt
import io
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request
from collections import Counter
from pathlib import Path

__version__ = "1.1.0"

# --------------------------------------------------------------------------- #
# Required / optional dependencies
# --------------------------------------------------------------------------- #
try:
    from PIL import ExifTags, Image, ImageOps
except ImportError:  # pragma: no cover
    sys.exit("Missing dependency Pillow. Run:  pip install -r requirements.txt")
try:
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
except ImportError:  # pragma: no cover
    sys.exit("Missing dependency openpyxl. Run:  pip install -r requirements.txt")

try:  # HEIC / HEIF (iPhone photos)
    from pillow_heif import register_heif_opener

    register_heif_opener()
    HAVE_HEIF = True
except Exception:
    HAVE_HEIF = False

try:  # RAW files (CR2, NEF, ARW, DNG, ...)
    import rawpy

    HAVE_RAWPY = True
except Exception:
    HAVE_RAWPY = False

try:  # EXIF reader used for RAW files and as a fallback
    import logging

    import exifread

    logging.getLogger("exifread").setLevel(logging.CRITICAL)
    HAVE_EXIFREAD = True
except Exception:
    HAVE_EXIFREAD = False

try:
    from tqdm import tqdm

    HAVE_TQDM = True
except Exception:
    HAVE_TQDM = False

Image.MAX_IMAGE_PIXELS = 600_000_000  # allow very large panoramas

# --------------------------------------------------------------------------- #
# File types
# --------------------------------------------------------------------------- #
STANDARD_EXT = {".jpg", ".jpeg", ".jpe", ".png", ".tif", ".tiff", ".webp", ".bmp", ".gif"}
HEIF_EXT = {".heic", ".heif"}
RAW_EXT = {
    ".cr2", ".cr3", ".crw", ".nef", ".nrw", ".arw", ".srf", ".sr2", ".dng", ".orf",
    ".rw2", ".raf", ".pef", ".srw", ".x3f", ".3fr", ".iiq", ".rwl", ".erf", ".mef",
}
ALL_EXT = STANDARD_EXT | HEIF_EXT | RAW_EXT
SKIP_DIRS = {"@eaDir", "$RECYCLE.BIN", "System Volume Information", "__MACOSX", ".thumbnails"}

# --------------------------------------------------------------------------- #
# Lookup tables for EXIF enumerations
# --------------------------------------------------------------------------- #
EXPOSURE_PROGRAM = {
    0: "Not defined", 1: "Manual", 2: "Program AE", 3: "Aperture priority",
    4: "Shutter priority", 5: "Creative (slow speed)", 6: "Action (high speed)",
    7: "Portrait mode", 8: "Landscape mode",
}
METERING_MODE = {
    0: "Unknown", 1: "Average", 2: "Center-weighted", 3: "Spot", 4: "Multi-spot",
    5: "Matrix / evaluative", 6: "Partial", 255: "Other",
}
WHITE_BALANCE = {0: "Auto", 1: "Manual"}

# --------------------------------------------------------------------------- #
# AI prompt
# --------------------------------------------------------------------------- #
AI_PROMPT = """You are cataloguing a personal photo library. Look carefully at this photograph and return ONLY a JSON object (no markdown, no commentary) with exactly these keys:

{
  "subject": "the main subject in a few words, e.g. 'Golden retriever puppy' or 'Eiffel Tower at dusk'",
  "subject_details": "2-4 sentences of specific detail about the subject: species/breed/make/model if identifiable, what people are doing, clothing, expressions, condition, notable features",
  "scene": "the setting / location type, e.g. 'snowy mountain trail', 'kitchen interior', 'city street at night'",
  "people_count": 0,
  "objects": ["up to 8 other notable objects"],
  "lighting": "quality and direction of light, e.g. 'soft overcast daylight', 'harsh midday sun from above', 'warm backlight at golden hour'",
  "composition": "framing and composition notes, e.g. 'close-up, subject centred, shallow depth of field with blurred background'",
  "mood": "one to three words",
  "dominant_colors": ["up to 5 colour names"],
  "technical_quality": "honest notes on focus/sharpness, exposure (under/over/well exposed), noise, motion blur, tilt",
  "highlight": "one sentence on what makes this photo notable or worth keeping",
  "tags": ["8-15 lowercase search keywords"]
}

Do not identify real people by name. If something is uncertain, say so briefly rather than guessing."""

AI_FIELDS = [
    "subject", "subject_details", "scene", "people_count", "objects", "lighting",
    "composition", "mood", "dominant_colors", "technical_quality", "highlight", "tags",
]


# --------------------------------------------------------------------------- #
# Small value helpers
# --------------------------------------------------------------------------- #
def to_float(x):
    """Convert EXIF rationals / numbers / 'a/b' strings to float (or None)."""
    if x is None:
        return None
    if isinstance(x, (list, tuple)):
        return to_float(x[0]) if len(x) == 1 else None
    if isinstance(x, bytes):
        return None
    try:
        v = float(x)
    except (TypeError, ValueError, ZeroDivisionError):
        num, den = getattr(x, "num", None), getattr(x, "den", None)
        if num is not None and den:
            v = num / den
        elif isinstance(x, str) and "/" in x:
            try:
                a, b = x.split("/", 1)
                v = float(a) / float(b)
            except (ValueError, ZeroDivisionError):
                return None
        else:
            return None
    if math.isnan(v) or math.isinf(v):
        return None
    return v


def to_int(x):
    v = to_float(x)
    return int(round(v)) if v is not None else None


def to_str(x):
    if x is None:
        return None
    if isinstance(x, (list, tuple)):
        x = x[0] if len(x) == 1 else " ".join(str(i) for i in x)
    if isinstance(x, bytes):
        x = x.decode("utf-8", "ignore")
    s = str(x).replace("\x00", "").strip()
    return s or None


def parse_exif_date(s):
    s = to_str(s)
    if not s:
        return None
    s = s[:19]
    for fmt in ("%Y:%m:%d %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y:%m:%d %H:%M", "%Y-%m-%dT%H:%M:%S"):
        try:
            d = dt.datetime.strptime(s, fmt)
            return d if d.year > 1900 else None
        except ValueError:
            continue
    return None


def gps_to_decimal(dms, ref):
    if dms is None:
        return None
    try:
        parts = [to_float(p) for p in (dms if isinstance(dms, (list, tuple)) else [dms])]
        parts = [p for p in parts if p is not None]
        if not parts:
            return None
        deg = parts[0] + (parts[1] / 60 if len(parts) > 1 else 0) + (parts[2] / 3600 if len(parts) > 2 else 0)
    except Exception:
        return None
    ref = (to_str(ref) or "").upper()
    if ref in ("S", "W"):
        deg = -deg
    return round(deg, 6) if deg != 0 else None


def fmt_shutter(t):
    if t is None or t <= 0:
        return None
    if t >= 1:
        return f"{t:g} s"
    return f"1/{round(1 / t)} s"


def describe_flash(v):
    v = to_int(v)
    if v is None:
        return None
    if v & 0x20:
        return "No flash function"
    fired = "Fired" if v & 0x1 else "Did not fire"
    mode = (v >> 3) & 0x3
    mode_txt = {1: " (forced on)", 2: " (forced off)", 3: " (auto)"}.get(mode, "")
    red_eye = ", red-eye reduction" if v & 0x40 else ""
    return fired + mode_txt + red_eye


# --------------------------------------------------------------------------- #
# EXIF reading
# --------------------------------------------------------------------------- #
def exif_from_pillow(img) -> dict:
    """Flatten base IFD + Exif sub-IFD + GPS IFD into {tag_name: value}."""
    out = {}
    try:
        exif = img.getexif()
    except Exception:
        return out
    if not exif:
        return out
    for k, v in exif.items():
        out[ExifTags.TAGS.get(k, str(k))] = v
    for ifd_id, names in ((0x8769, ExifTags.TAGS), (0xA005, ExifTags.TAGS), (0x8825, ExifTags.GPSTAGS)):
        try:
            for k, v in exif.get_ifd(ifd_id).items():
                out.setdefault(names.get(k, str(k)), v)
        except Exception:
            pass
    return out


def exif_from_exifread(path: Path) -> dict:
    if not HAVE_EXIFREAD:
        return {}
    try:
        with open(path, "rb") as f:
            tags = exifread.process_file(f, details=False)
    except Exception:
        return {}
    out = {}
    for key, tag in tags.items():
        prefix, _, name = key.partition(" ")
        if prefix not in ("Image", "EXIF", "GPS") or not name:
            continue
        val = getattr(tag, "values", tag)
        if isinstance(val, list) and len(val) == 1:
            val = val[0]
        out.setdefault(name, val)
    return out


def exif_from_cr3(path: Path) -> dict:
    """Canon CR3 stores EXIF as TIFF blocks in boxes CMT1 (main), CMT2 (Exif), CMT4 (GPS)."""
    out = {}
    try:
        with open(path, "rb") as f:
            head = f.read(4 * 1_048_576)
    except OSError:
        return out
    for box, names in ((b"CMT1", ExifTags.TAGS), (b"CMT2", ExifTags.TAGS), (b"CMT4", ExifTags.GPSTAGS)):
        i = head.find(box)
        if i < 4:
            continue
        size = int.from_bytes(head[i - 4 : i], "big")
        tiff = head[i + 4 : i - 4 + size]
        if tiff[:4] not in (b"II*\x00", b"MM\x00*"):
            continue
        try:
            ex = Image.Exif()
            ex.load(tiff)
            for k, v in ex.items():
                out.setdefault(names.get(k, str(k)), v)
        except Exception:
            continue
    return out


def read_exif_any(path: Path) -> dict:
    if path.suffix.lower() == ".cr3":
        return exif_from_cr3(path) or exif_from_exifread(path)
    return exif_from_exifread(path)


_XMP_DATE = re.compile(
    rb"(?:exif:DateTimeOriginal|xmp:CreateDate|photoshop:DateCreated|xmp:DateCreated)"
    rb"(?:\s*=\s*[\"']|>)\s*(\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}(?::\d{2})?)?)"
)
_NAME_DATE = re.compile(
    r"(?<!\d)((?:19|20)\d{2})[-_.]?(0[1-9]|1[0-2])[-_.]?(0[1-9]|[12]\d|3[01])"
    r"(?:[-_ T.]?([01]\d|2[0-3])[-_.:h]?([0-5]\d)[-_.:m]?([0-5]\d))?"
)


def date_from_xmp(path: Path):
    try:
        with open(path, "rb") as f:
            data = f.read(4 * 1_048_576)
    except OSError:
        return None
    m = _XMP_DATE.search(data)
    if not m:
        return None
    s = m.group(1).decode()
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M", "%Y-%m-%d"):
        try:
            d = dt.datetime.strptime(s, fmt)
            return d if d.year > 1900 else None
        except ValueError:
            continue
    return None


def date_from_sidecar_json(path: Path):
    """Google Photos Takeout writes the capture time to a .json file next to each photo."""
    cands = [Path(str(path) + ".json"), Path(str(path) + ".supplemental-metadata.json"), path.with_suffix(".json")]
    for c in cands:
        if c.is_file():
            try:
                j = json.loads(c.read_text(encoding="utf-8"))
                ts = int(j["photoTakenTime"]["timestamp"])
                if ts > 0:
                    return dt.datetime.fromtimestamp(ts)
            except Exception:
                continue
    return None


def date_from_filename(name: str):
    """e.g. IMG_20230714_182205.jpg, PXL_20230714_182205123.jpg, 2023-07-14 18.22.05.jpg"""
    m = _NAME_DATE.search(name)
    if not m:
        return None
    y, mo, d, h, mi, s = m.groups()
    try:
        return dt.datetime(int(y), int(mo), int(d), int(h or 0), int(mi or 0), int(s or 0))
    except ValueError:
        return None


_EXIFTOOL = shutil.which("exiftool")


def date_from_exiftool(path: Path):
    if not _EXIFTOOL:
        return None
    try:
        out = subprocess.run(
            [_EXIFTOOL, "-j", "-n", "-DateTimeOriginal", "-CreateDate", "-MediaCreateDate", str(path)],
            capture_output=True, timeout=30, check=False,
        ).stdout
        j = json.loads(out or b"[{}]")[0]
    except Exception:
        return None
    for k in ("DateTimeOriginal", "CreateDate", "MediaCreateDate"):
        d = parse_exif_date(j.get(k))
        if d:
            return d
    return None


def find_capture_date(path: Path):
    """Fallbacks used when the photo has no EXIF capture date. Returns (datetime, source)."""
    for fn, label in (
        (date_from_xmp, "XMP metadata"),
        (date_from_sidecar_json, "Google Takeout .json"),
        (date_from_exiftool, "ExifTool"),
        (lambda p: date_from_filename(p.name), "File name"),
    ):
        d = fn(path)
        if d:
            return d, label
    return None, None


def interpret_exif(e: dict) -> dict:
    """Turn raw tag values into the report's photographic fields."""
    r = {}
    r["camera_make"] = to_str(e.get("Make"))
    r["camera_model"] = to_str(e.get("Model"))
    lens = to_str(e.get("LensModel"))
    lens_make = to_str(e.get("LensMake"))
    if lens and lens_make and lens_make.lower() not in lens.lower():
        lens = f"{lens_make} {lens}"
    r["lens"] = lens

    taken = (
        parse_exif_date(e.get("DateTimeOriginal"))
        or parse_exif_date(e.get("DateTimeDigitized"))
        or parse_exif_date(e.get("DateTime"))
    )
    r["date_taken"] = taken
    r["date_source"] = "EXIF" if taken else None
    r["utc_offset"] = to_str(e.get("OffsetTimeOriginal")) or to_str(e.get("OffsetTime"))

    fl = to_float(e.get("FocalLength"))
    r["focal_length"] = round(fl, 1) if fl else None
    fl35 = to_int(e.get("FocalLengthIn35mmFilm"))
    r["focal_length_35"] = fl35 or None

    n = to_float(e.get("FNumber"))
    if not n:
        av = to_float(e.get("ApertureValue"))
        n = 2 ** (av / 2) if av is not None else None
    r["aperture"] = round(n, 1) if n else None

    t = to_float(e.get("ExposureTime"))
    if not t:
        tv = to_float(e.get("ShutterSpeedValue"))
        t = 2 ** (-tv) if tv is not None else None
    r["exposure_time"] = t
    r["shutter"] = fmt_shutter(t)

    iso = e.get("ISOSpeedRatings", e.get("PhotographicSensitivity"))
    if isinstance(iso, (list, tuple)):
        iso = iso[0] if iso else None
    r["iso"] = to_int(iso)

    bias = to_float(e.get("ExposureBiasValue"))
    r["exposure_bias"] = round(bias, 2) if bias is not None else None

    if n and t:
        ev = math.log2(n * n / t)
        if r["iso"]:
            ev -= math.log2(r["iso"] / 100)
        r["ev100"] = round(ev, 1)
    else:
        r["ev100"] = None

    r["exposure_program"] = EXPOSURE_PROGRAM.get(to_int(e.get("ExposureProgram")))
    r["metering_mode"] = METERING_MODE.get(to_int(e.get("MeteringMode")))
    r["flash"] = describe_flash(e.get("Flash"))
    r["white_balance"] = WHITE_BALANCE.get(to_int(e.get("WhiteBalance")))
    r["software"] = to_str(e.get("Software"))
    r["orientation"] = to_int(e.get("Orientation"))

    lat = gps_to_decimal(e.get("GPSLatitude"), e.get("GPSLatitudeRef"))
    lon = gps_to_decimal(e.get("GPSLongitude"), e.get("GPSLongitudeRef"))
    r["gps_lat"], r["gps_lon"] = (lat, lon) if (lat is not None and lon is not None) else (None, None)
    alt = to_float(e.get("GPSAltitude"))
    if alt is not None:
        ref = e.get("GPSAltitudeRef")
        ref = ref[0] if isinstance(ref, (bytes, bytearray)) and ref else to_int(ref)
        alt = -alt if ref == 1 else alt
        r["gps_alt"] = round(alt, 1)
    else:
        r["gps_alt"] = None

    w = to_int(e.get("ExifImageWidth") or e.get("PixelXDimension") or e.get("ImageWidth"))
    h = to_int(e.get("ExifImageHeight") or e.get("PixelYDimension") or e.get("ImageLength"))
    r["_exif_w"], r["_exif_h"] = w, h
    return r


# --------------------------------------------------------------------------- #
# Image loading
# --------------------------------------------------------------------------- #
def flatten_rgb(img):
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, (255, 255, 255))
        bg.paste(img, mask=img.split()[-1])
        return bg
    return img.convert("RGB") if img.mode != "RGB" else img


def load_raw_preview(path: Path):
    """Return (preview PIL image, (width, height)) for a RAW file."""
    if not HAVE_RAWPY:
        # Many RAW formats are TIFF-based; Pillow may at least read the embedded preview.
        try:
            img = Image.open(path)
            img.load()
            return flatten_rgb(ImageOps.exif_transpose(img)), None
        except Exception:
            return None, None
    with rawpy.imread(str(path)) as raw:
        size = (raw.sizes.width, raw.sizes.height)
        if raw.sizes.flip in (5, 6):
            size = (size[1], size[0])
        try:
            thumb = raw.extract_thumb()
            if thumb.format == rawpy.ThumbFormat.JPEG:
                img = Image.open(io.BytesIO(thumb.data))
                img = ImageOps.exif_transpose(img)
            else:
                img = Image.fromarray(thumb.data)
        except Exception:
            img = Image.fromarray(raw.postprocess(half_size=True, use_camera_wb=True))
    return flatten_rgb(img), size


def encode_jpeg(img, max_px, quality):
    im = img.copy()
    im.thumbnail((max_px, max_px), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=quality, optimize=True)
    return buf.getvalue()


# --------------------------------------------------------------------------- #
# AI analyzers
# --------------------------------------------------------------------------- #
def parse_ai_json(text: str) -> dict:
    text = text.strip()
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text, flags=re.S)
    start, end = text.find("{"), text.rfind("}")
    if start == -1 or end == -1:
        raise ValueError("AI response contained no JSON object")
    return json.loads(text[start : end + 1])


class ClaudeAnalyzer:
    name = "claude"

    def __init__(self, model: str):
        try:
            import anthropic
        except ImportError:
            sys.exit("The 'anthropic' package is needed for --analyzer claude.  pip install anthropic")
        if not os.environ.get("ANTHROPIC_API_KEY"):
            sys.exit(
                "ANTHROPIC_API_KEY is not set. Get a key at https://console.anthropic.com and set it, e.g.\n"
                "  Windows:  set ANTHROPIC_API_KEY=sk-ant-...\n"
                "  macOS:    export ANTHROPIC_API_KEY=sk-ant-...\n"
                "or run with --analyzer ollama (local) or --analyzer none (metadata only)."
            )
        self.client = anthropic.Anthropic(max_retries=6, timeout=120)
        self.model = model
        self.id = f"claude:{model}"

    def _ask(self, jpeg_bytes: bytes, max_tokens: int):
        resp = self.client.messages.create(
            model=self.model,
            max_tokens=max_tokens,
            messages=[{
                "role": "user",
                "content": [
                    {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg",
                                                 "data": base64.b64encode(jpeg_bytes).decode()}},
                    {"type": "text", "text": AI_PROMPT},
                ],
            }],
        )
        text = "".join(getattr(b, "text", "") for b in resp.content)
        return text, getattr(resp, "stop_reason", None)

    def describe(self, jpeg_bytes: bytes) -> dict:
        text, stop = self._ask(jpeg_bytes, 1500)
        if stop == "max_tokens":
            # Busy photos (big groups, documents) can run past the limit; retry once with more room.
            text, stop = self._ask(jpeg_bytes, 3000)
        try:
            return parse_ai_json(text)
        except ValueError as ex:
            snippet = " ".join(text.split())[:200] or "(empty reply)"
            raise ValueError(f"{ex} [stop_reason={stop}; reply starts: {snippet}]") from None


class CacheOnlyAnalyzer:
    """Uses AI results already saved in the cache and never calls an AI service."""
    name = "cache-only"

    def __init__(self, analyzer_id: str):
        self.id = analyzer_id

    def describe(self, jpeg_bytes: bytes) -> dict:
        raise RuntimeError("no saved AI result for this photo (run without --cache-only to analyze it)")


class OllamaAnalyzer:
    name = "ollama"

    def __init__(self, model: str, host: str):
        self.model = model
        self.host = host.rstrip("/")
        self.id = f"ollama:{model}"
        try:
            with urllib.request.urlopen(f"{self.host}/api/tags", timeout=5) as r:
                names = [m.get("name", "") for m in json.load(r).get("models", [])]
        except Exception as ex:
            sys.exit(f"Cannot reach Ollama at {self.host} ({ex}). Is Ollama installed and running?")
        if not any(n == model or n.split(":")[0] == model for n in names):
            sys.exit(f"Ollama model '{model}' is not installed. Run:  ollama pull {model}")

    def describe(self, jpeg_bytes: bytes) -> dict:
        body = json.dumps({
            "model": self.model,
            "messages": [{"role": "user", "content": AI_PROMPT,
                          "images": [base64.b64encode(jpeg_bytes).decode()]}],
            "format": "json",
            "stream": False,
            "options": {"temperature": 0.2},
        }).encode()
        req = urllib.request.Request(f"{self.host}/api/chat", data=body,
                                     headers={"Content-Type": "application/json"})
        last = None
        for attempt in range(3):
            try:
                with urllib.request.urlopen(req, timeout=600) as r:
                    return parse_ai_json(json.load(r)["message"]["content"])
            except (urllib.error.URLError, ValueError, KeyError) as ex:
                last = ex
                time.sleep(2 * (attempt + 1))
        raise RuntimeError(f"Ollama failed: {last}")


# --------------------------------------------------------------------------- #
# Cache so re-runs don't pay for AI analysis twice
# --------------------------------------------------------------------------- #
class Cache:
    def __init__(self, path: Path | None):
        self.path = path
        self.lock = threading.Lock()
        self.data = {}
        self.dirty = 0
        if path and path.exists():
            try:
                self.data = json.loads(path.read_text(encoding="utf-8"))
            except Exception:
                self.data = {}

    @staticmethod
    def key(path: Path, st, analyzer_id: str) -> str:
        return f"{analyzer_id}|{path.resolve()}|{st.st_size}|{int(st.st_mtime)}"

    def merge_from(self, path: Path):
        try:
            other = json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return
        with self.lock:
            new = {k: v for k, v in other.items() if k not in self.data}
            if new:
                self.data.update(new)
                self.dirty += len(new)
                self._save_locked()

    def get(self, k):
        with self.lock:
            return self.data.get(k)

    def put(self, k, v):
        with self.lock:
            self.data[k] = v
            self.dirty += 1
            if self.dirty >= 20:
                self._save_locked()

    def save(self):
        with self.lock:
            self._save_locked()

    def _save_locked(self):
        if not self.path or not self.dirty:
            return
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.data, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, self.path)
        self.dirty = 0


# --------------------------------------------------------------------------- #
# Per-file processing
# --------------------------------------------------------------------------- #
def process_file(path: Path, root: Path, opts, analyzer, cache: Cache, thumb_dir: Path | None) -> dict:
    rec = {"file_name": path.name, "folder": str(path.parent), "full_path": str(path)}
    try:
        rel = path.parent.relative_to(root)
        rec["relative_folder"] = "." if str(rel) == "." else str(rel)
    except ValueError:
        rec["relative_folder"] = None
    status = []
    ext = path.suffix.lower()
    rec["file_type"] = ext.lstrip(".").upper()
    try:
        st = path.stat()
        rec["file_size_mb"] = round(st.st_size / 1_048_576, 2)
    except OSError as ex:
        rec["status"] = f"Cannot read file: {ex}"
        return rec

    exif, preview, size = {}, None, None
    try:
        if ext in RAW_EXT:
            exif = read_exif_any(path)
            preview, size = load_raw_preview(path)
        else:
            with Image.open(path) as img:
                exif = exif_from_pillow(img)
                size = img.size
                if ext in (".gif",):
                    img.seek(0)
                img.draft("RGB", (opts.ai_max_px * 2, opts.ai_max_px * 2))  # fast JPEG decode
                im = ImageOps.exif_transpose(img)
                preview = flatten_rgb(im)
            if not exif:
                exif = exif_from_exifread(path)
    except Exception as ex:
        status.append(f"Image read error: {type(ex).__name__}: {ex}")
        if not exif:
            exif = exif_from_exifread(path)

    info = interpret_exif(exif)
    if size is None and info["_exif_w"] and info["_exif_h"]:
        size = (info["_exif_w"], info["_exif_h"])
    if size and ext not in RAW_EXT and info.get("orientation") in (5, 6, 7, 8):
        size = (size[1], size[0])
    for k in ("_exif_w", "_exif_h", "orientation"):
        info.pop(k, None)
    rec.update(info)
    if size:
        rec["width"], rec["height"] = size
        rec["megapixels"] = round(size[0] * size[1] / 1e6, 1)
    if not rec.get("date_taken"):
        d, src = find_capture_date(path)
        if d:
            rec["date_taken"], rec["date_source"] = d.replace(microsecond=0), src
        else:
            rec["date_taken"] = dt.datetime.fromtimestamp(st.st_mtime).replace(microsecond=0)
            rec["date_source"] = "File modified date (no capture date in file)"
    if rec.get("gps_lat") is not None:
        rec["map_link"] = f"https://www.google.com/maps?q={rec['gps_lat']},{rec['gps_lon']}"

    if preview is not None and thumb_dir is not None:
        try:
            tp = thumb_dir / f"{abs(hash(str(path)))}.jpg"
            tp.write_bytes(encode_jpeg(preview, opts.thumb_px, 70))
            rec["_thumb"] = str(tp)
        except Exception:
            pass

    if analyzer is not None:
        if preview is None:
            status.append("AI skipped: image could not be decoded")
        else:
            ck = Cache.key(path, st, analyzer.id)
            ai = cache.get(ck)
            if ai is None:
                try:
                    ai = analyzer.describe(encode_jpeg(preview, opts.ai_max_px, 85))
                    cache.put(ck, ai)
                except Exception as ex:
                    status.append(f"AI error: {type(ex).__name__}: {str(ex)[:200]}")
                    ai = None
            if ai:
                for f in AI_FIELDS:
                    v = ai.get(f)
                    if isinstance(v, list):
                        v = ", ".join(str(i) for i in v if i not in (None, ""))
                    rec[f] = v if v not in ("", None) else None
                rec["people_count"] = to_int(rec.get("people_count"))

    rec["status"] = "; ".join(status) if status else "OK"
    return rec


# --------------------------------------------------------------------------- #
# Excel output
# --------------------------------------------------------------------------- #
# (key, header, width, kind)   kind: text | wrap | int | num1 | num2 | date | fnum | link
COLUMNS = [
    ("file_name", "File Name", 28, "text"),
    ("folder", "Folder", 40, "text"),
    ("subject", "Subject", 28, "wrap"),
    ("subject_details", "Subject Details", 60, "wrap"),
    ("scene", "Scene / Setting", 26, "wrap"),
    ("people_count", "People", 8, "int"),
    ("objects", "Other Objects", 32, "wrap"),
    ("highlight", "Photo Highlight", 45, "wrap"),
    ("lighting", "Lighting", 30, "wrap"),
    ("composition", "Composition", 36, "wrap"),
    ("technical_quality", "Technical Quality Notes", 40, "wrap"),
    ("mood", "Mood", 16, "wrap"),
    ("dominant_colors", "Dominant Colours", 24, "wrap"),
    ("tags", "Keywords", 40, "wrap"),
    ("date_taken", "Date / Time Taken", 20, "date"),
    ("utc_offset", "UTC Offset", 10, "text"),
    ("date_source", "Date Source", 22, "wrap"),
    ("camera_make", "Camera Make", 14, "text"),
    ("camera_model", "Camera Model", 22, "text"),
    ("lens", "Lens", 30, "text"),
    ("focal_length", "Focal Length (mm)", 11, "num1"),
    ("focal_length_35", "35mm Equiv. (mm)", 11, "int"),
    ("aperture", "Aperture", 10, "fnum"),
    ("shutter", "Shutter Speed", 12, "text"),
    ("iso", "ISO", 8, "int"),
    ("exposure_bias", "Exposure Comp. (EV)", 11, "num2"),
    ("ev100", "Exposure Value (EV100)", 12, "num1"),
    ("exposure_program", "Exposure Mode", 18, "text"),
    ("metering_mode", "Metering", 18, "text"),
    ("flash", "Flash", 22, "text"),
    ("white_balance", "White Balance", 11, "text"),
    ("width", "Width (px)", 10, "int"),
    ("height", "Height (px)", 10, "int"),
    ("megapixels", "Megapixels", 10, "num1"),
    ("file_type", "File Type", 9, "text"),
    ("file_size_mb", "Size (MB)", 9, "num2"),
    ("gps_lat", "GPS Latitude", 12, "num6"),
    ("gps_lon", "GPS Longitude", 12, "num6"),
    ("gps_alt", "GPS Altitude (m)", 11, "num1"),
    ("map_link", "Map", 10, "maplink"),
    ("software", "Software", 18, "text"),
    ("relative_folder", "Relative Folder", 30, "text"),
    ("full_path", "Full Path (click to open)", 60, "filelink"),
    ("status", "Status", 30, "wrap"),
]
AI_ONLY_KEYS = {"subject", "subject_details", "scene", "people_count", "objects", "highlight", "lighting",
                "composition", "technical_quality", "mood", "dominant_colors", "tags"}
NUM_FORMATS = {"int": "0", "num1": "0.0", "num2": "0.00", "num6": "0.000000",
               "date": "yyyy-mm-dd hh:mm:ss", "fnum": '"f/"0.0'}


def clean_text(v):
    """Remove control characters (often found in EXIF fields or AI text) that Excel files cannot hold."""
    if isinstance(v, str):
        return ILLEGAL_CHARACTERS_RE.sub("", v)
    return v


def write_workbook(records, out_path: Path, root: Path, opts, analyzer_id: str, elapsed: float):
    records = [{k: clean_text(v) for k, v in r.items()} for r in records]
    wb = Workbook()
    ws = wb.active
    ws.title = "Photos"
    cols = [c for c in COLUMNS if analyzer_id != "none" or c[0] not in AI_ONLY_KEYS]
    thumbs = opts.thumbnails
    offset = 1 if thumbs else 0

    header_fill = PatternFill("solid", fgColor="1F3A5F")
    header_font = Font(bold=True, color="FFFFFF")
    link_font = Font(color="0563C1", underline="single")
    wrap = Alignment(wrap_text=True, vertical="top")
    top = Alignment(vertical="top")

    headers = (["Preview"] if thumbs else []) + [c[1] for c in cols]
    ws.append(headers)
    for i, cell in enumerate(ws[1], start=1):
        cell.fill, cell.font = header_fill, header_font
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[1].height = 32
    if thumbs:
        ws.column_dimensions["A"].width = opts.thumb_px / 7 + 2
    for i, (_, _, width, _) in enumerate(cols, start=1 + offset):
        ws.column_dimensions[get_column_letter(i)].width = width

    for r, rec in enumerate(records, start=2):
        for i, (key, _, _, kind) in enumerate(cols, start=1 + offset):
            val = rec.get(key)
            if kind == "maplink":
                val = "Open map" if rec.get("map_link") else None
            cell = ws.cell(row=r, column=i, value=val)
            cell.alignment = wrap if kind == "wrap" else top
            if kind in NUM_FORMATS:
                cell.number_format = NUM_FORMATS[kind]
            if kind == "maplink" and rec.get("map_link"):
                cell.hyperlink, cell.font = rec["map_link"], link_font
            elif kind == "filelink" and val:
                try:
                    cell.hyperlink = Path(val).as_uri()
                    cell.font = link_font
                except ValueError:
                    pass
        if thumbs and rec.get("_thumb"):
            try:
                xi = XLImage(rec["_thumb"])
                ws.add_image(xi, f"A{r}")
                ws.row_dimensions[r].height = max(xi.height * 0.75 + 4, 15)
            except Exception:
                pass
        elif thumbs:
            ws.row_dimensions[r].height = 30

    ws.freeze_panes = ws.cell(row=2, column=offset + 3)  # keep preview, name, folder visible
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(len(records) + 1, 2)}"

    # ---------- Summary sheet ----------
    sm = wb.create_sheet("Summary")
    bold = Font(bold=True)
    title = Font(bold=True, size=14)
    sm.column_dimensions["A"].width = 38
    sm.column_dimensions["B"].width = 50
    sm.append(["Photo Library Report"])
    sm["A1"].font = title
    ok = sum(1 for r in records if r.get("status") == "OK")
    dates = [r["date_taken"] for r in records if r.get("date_source") == "EXIF" and r.get("date_taken")]
    rows = [
        ("Folder scanned", str(root)),
        ("Report generated", dt.datetime.now().replace(microsecond=0)),
        ("AI analyzer", analyzer_id),
        ("Photos in report", len(records)),
        ("Processed without issues", ok),
        ("With warnings / errors", len(records) - ok),
        ("Folders containing photos", len({r["folder"] for r in records})),
        ("Earliest EXIF date", min(dates) if dates else None),
        ("Latest EXIF date", max(dates) if dates else None),
        ("Photos with GPS location", sum(1 for r in records if r.get("gps_lat") is not None)),
        ("Total size (GB)", round(sum(r.get("file_size_mb") or 0 for r in records) / 1024, 2)),
        ("Processing time (min)", round(elapsed / 60, 1)),
    ]
    sm.append([])
    for k, v in rows:
        sm.append([k, v])
        sm.cell(row=sm.max_row, column=1).font = bold
        if isinstance(v, dt.datetime):
            sm.cell(row=sm.max_row, column=2).number_format = "yyyy-mm-dd hh:mm"
        sm.cell(row=sm.max_row, column=2).alignment = Alignment(horizontal="left")

    def table(title_txt, counter, limit=15):
        sm.append([])
        sm.append([title_txt, "Photos"])
        for c in sm[sm.max_row]:
            c.font, c.fill = header_font, header_fill
        for k, v in counter.most_common(limit):
            sm.append([k, v])
            sm.cell(row=sm.max_row, column=2).alignment = Alignment(horizontal="left")

    def cam_name(r):
        make, model = r.get("camera_make") or "", r.get("camera_model") or ""
        if make and model.lower().startswith(make.split()[0].lower()):
            make = ""  # model already includes the brand, e.g. "Canon EOS R5"
        return f"{make} {model}".strip() or "Unknown"

    cams = Counter(cam_name(r) for r in records)
    table("Cameras", cams)
    table("Lenses", Counter(r["lens"] for r in records if r.get("lens")))
    years = Counter(str(r["date_taken"].year) for r in records if r.get("date_taken"))
    sm.append([])
    sm.append(["Photos per year", "Photos"])
    for c in sm[sm.max_row]:
        c.font, c.fill = header_font, header_fill
    for y in sorted(years):
        sm.append([y, years[y]])
        sm.cell(row=sm.max_row, column=2).alignment = Alignment(horizontal="left")
    table("File types", Counter(r.get("file_type") for r in records))
    table("Where the date came from", Counter(r.get("date_source") or "Unknown" for r in records))
    if analyzer_id != "none":
        tags = Counter()
        for r in records:
            for t in (r.get("tags") or "").split(","):
                if t.strip():
                    tags[t.strip().lower()] += 1
        table("Most common keywords", tags, 25)
    problems = [r for r in records if r.get("status") != "OK"]
    if problems:
        table("Files with issues (see Status column)", Counter(r["status"].split(":")[0] for r in problems))

    wb.move_sheet("Summary", offset=-1)
    wb.active = 0
    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = out_path.with_name(out_path.stem + ".partial.xlsx")
    wb.save(tmp)  # write to a temporary name first so a failure never leaves a broken report
    os.replace(tmp, out_path)


def write_fallback_csv(records, out_path: Path) -> Path:
    """Last-resort copy of the results as CSV (opens in Excel) if the workbook can't be written."""
    import csv
    path = out_path.with_suffix(".csv")
    keys = [c[0] for c in COLUMNS]
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow([c[1] for c in COLUMNS])
        for r in records:
            w.writerow(["" if r.get(k) is None else clean_text(str(r.get(k))) for k in keys])
    return path


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def find_images(root: Path, include_hidden: bool, exclude: Path | None):
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(
            d for d in dirnames
            if d not in SKIP_DIRS and (include_hidden or not d.startswith("."))
        )
        for fn in sorted(filenames):
            if fn.startswith("._") or (not include_hidden and fn.startswith(".")):
                continue  # macOS resource-fork / hidden files
            p = Path(dirpath) / fn
            if p.suffix.lower() in ALL_EXT and p != exclude:
                yield p


def build_parser():
    p = argparse.ArgumentParser(
        description="Scan a folder (and all subfolders) of photos and write an Excel report "
                    "with subject descriptions and camera/exposure details.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    p.add_argument("folder", nargs="?", help="Folder to scan (you'll be asked if omitted)")
    p.add_argument("-o", "--output", help="Excel file to write (default: Photo Report <date>.xlsx in the current folder)")
    p.add_argument("--analyzer", choices=["claude", "ollama", "none"], default="claude",
                   help="How to describe photo contents: Claude API (cloud), Ollama (local), or none")
    p.add_argument("--model", help="AI model name (default: claude-haiku-5-5 for claude, gemma3 for ollama)")
    p.add_argument("--ollama-host", default=os.environ.get("OLLAMA_HOST", "http://localhost:11434"))
    p.add_argument("--workers", type=int, help="Parallel workers (default: 4, or 1 for ollama)")
    p.add_argument("--ai-max-px", type=int, default=1568, help="Longest side of the image sent to the AI")
    p.add_argument("--thumb-px", type=int, default=120, help="Thumbnail size in the spreadsheet")
    p.add_argument("--no-thumbnails", dest="thumbnails", action="store_false", help="Don't embed thumbnails")
    p.add_argument("--no-cache", action="store_true", help="Ignore/do not write the AI results cache")
    p.add_argument("--cache", help="AI results cache file (default: .photo_report_cache.json next to this script)")
    p.add_argument("--cache-only", action="store_true",
                   help="Only use AI results already in the cache; never call the AI service (no cost)")
    p.add_argument("--include-hidden", action="store_true", help="Also scan hidden files and folders")
    p.add_argument("--limit", type=int, help="Only process the first N photos (for a test run)")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv=None):
    opts = build_parser().parse_args(argv)
    folder = opts.folder
    if not folder:
        folder = input("Folder of photos to scan: ").strip().strip('"').strip("'")
    root = Path(os.path.expanduser(folder)).resolve()
    if not root.is_dir():
        sys.exit(f"Not a folder: {root}")

    stamp = dt.datetime.now().strftime("%Y-%m-%d %H%M")
    out = Path(opts.output).expanduser() if opts.output else Path.cwd() / f"Photo Report {stamp}.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")
    out = out.resolve()

    analyzer = None
    if opts.cache_only and opts.analyzer != "none":
        default_model = "claude-haiku-5-5" if opts.analyzer == "claude" else "gemma3"
        analyzer = CacheOnlyAnalyzer(f"{opts.analyzer}:{opts.model or default_model}")
    elif opts.analyzer == "claude":
        analyzer = ClaudeAnalyzer(opts.model or "claude-haiku-5-5")
    elif opts.analyzer == "ollama":
        analyzer = OllamaAnalyzer(opts.model or "gemma3", opts.ollama_host)
    analyzer_id = analyzer.id if analyzer else "none"
    workers = opts.workers or (1 if opts.analyzer == "ollama" else 4)

    if opts.no_cache:
        cache_path = None
    elif opts.cache:
        cache_path = Path(opts.cache).expanduser().resolve()
    else:
        # A fixed location, so re-runs find earlier (paid) results wherever the report is saved.
        cache_path = Path(__file__).resolve().parent / ".photo_report_cache.json"
    cache = Cache(cache_path)
    old_cache = out.parent / ".photo_report_cache.json"
    if cache_path and old_cache != cache_path and old_cache.exists():
        cache.merge_from(old_cache)  # results saved next to an earlier report

    print(f"Scanning {root} ...")
    files = list(find_images(root, opts.include_hidden, out))
    if opts.limit:
        files = files[: opts.limit]
    if not files:
        sys.exit("No photos found.")
    missing = []
    if not HAVE_HEIF and any(f.suffix.lower() in HEIF_EXT for f in files):
        missing.append("pillow-heif (for HEIC photos)")
    if not HAVE_RAWPY and any(f.suffix.lower() in RAW_EXT for f in files):
        missing.append("rawpy (for RAW previews/AI)")
    if not HAVE_EXIFREAD and any(f.suffix.lower() in RAW_EXT for f in files):
        missing.append("exifread (for RAW camera data)")
    if missing:
        print("Note: optional packages not installed: " + ", ".join(missing))
    print(f"Found {len(files)} photos. Analyzer: {analyzer_id}. Workers: {workers}.")

    start = time.time()
    records = [None] * len(files)
    with tempfile.TemporaryDirectory(prefix="photo_report_") as tmp:
        thumb_dir = Path(tmp) if opts.thumbnails else None
        bar = tqdm(total=len(files), unit="photo") if HAVE_TQDM else None
        done = 0
        interrupted = False
        ex = cf.ThreadPoolExecutor(max_workers=workers)
        try:
            futs = {ex.submit(process_file, f, root, opts, analyzer, cache, thumb_dir): i
                    for i, f in enumerate(files)}
            for fut in cf.as_completed(futs):
                i = futs[fut]
                try:
                    records[i] = fut.result()
                except Exception as e:  # should not happen, but never lose the run
                    records[i] = {"file_name": files[i].name, "folder": str(files[i].parent),
                                  "full_path": str(files[i]), "status": f"Unexpected error: {e}"}
                done += 1
                if bar:
                    bar.update(1)
                elif done % 25 == 0 or done == len(files):
                    print(f"  {done}/{len(files)}")
        except KeyboardInterrupt:
            interrupted = True
            print("\nInterrupted - writing a partial report with what has been processed so far...")
            for f in futs:
                f.cancel()
        finally:
            ex.shutdown(wait=not interrupted, cancel_futures=True)
            if bar:
                bar.close()
            cache.save()

        records = [r for r in records if r]
        print(f"Writing {out} ...")
        try:
            write_workbook(records, out, root, opts, analyzer_id, time.time() - start)
        except Exception as e:
            csv_path = write_fallback_csv(records, out)
            print(f"\nCould not write the Excel report ({type(e).__name__}: {e}).")
            print(f"The results were saved as {csv_path} instead.")
            if cache_path:
                print(f"AI results are kept in {cache_path}; re-running will not pay for them again.")
            sys.exit(1)

    issues = sum(1 for r in records if r.get("status") != "OK")
    print(f"Done: {len(records)} photos in {time.time() - start:.0f}s"
          + (f" ({issues} with warnings - see Status column)" if issues else ""))
    print(f"Report: {out}")


if __name__ == "__main__":
    main()
