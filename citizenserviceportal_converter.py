#!/usr/bin/env python3
"""
Karnataka Electoral Rolls (PDF) -> Excel Converter (Time-Bounded & Resumable)
=============================================================================
Features:
- Reliable Page-1 Polling Station & Address extraction (handles wrapped/colon lines)
- Full-run wall-clock time budget (default 7.5h within a 7-8h window) + per-PDF timeout
- Crash-safe cache (.summary_cache.jsonl), Summary.xlsx, conversion_log.txt
- Optional consolidated Excel output (e.g., D:\BANGALORE_URBAN_Consolidated_2026.xlsx)

Usage:
    python citizenserviceportal_converter.py
    python citizenserviceportal_converter.py --max-hours 7.5 --workers 8
    python citizenserviceportal_converter.py --only "BANGALORE URBAN" --consolidated "D:\BANGALORE_URBAN_Consolidated_2026.xlsx"
    python citizenserviceportal_converter.py --overwrite --redo-check
Requirements & Setup
====================
1. Python Version:
   - Python 3.8+

2. Python Packages (install via pip):
   pip install numpy openpyxl pillow pytesseract pymupdf

3. System / External Dependencies:
   - Tesseract OCR (required):
     * Windows: Download & install from https://github.com/UB-Mannheim/tesseract/wiki
       (Default checked paths: C:\\Program Files\\Tesseract-OCR\\tesseract.exe
        or set environment variable TESSERACT_CMD)
     * Linux (Debian/Ubuntu): sudo apt install tesseract-ocr
     * macOS: brew install tesseract
   - Poppler (optional fallback ONLY if `pymupdf` is not installed):
     * Provides `pdfinfo` and `pdftoppm` on PATH

4. Optional Performance Folder:
   - `tessdata_fast/` folder containing `eng.traineddata` placed next to this script
     or in the current working directory (automatically used if present).
"""

import os

os.environ["OMP_THREAD_LIMIT"] = "1"


def _use_fast_model():
    here = os.path.dirname(os.path.abspath(__file__))
    for base in (here, os.getcwd()):
        d = os.path.join(base, "tessdata_fast")
        if os.path.exists(os.path.join(d, "eng.traineddata")):
            os.environ["TESSDATA_PREFIX"] = d
            return d
    return None


FAST_MODEL_DIR = _use_fast_model()

import argparse
from bisect import bisect_right
from collections import Counter, deque
from concurrent.futures import FIRST_COMPLETED, ProcessPoolExecutor, wait
from datetime import datetime, timedelta
import difflib
import glob
import json
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import time
import warnings

warnings.filterwarnings("ignore", message=".*fitz.*")
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image
import pytesseract

# --------------------------------------------------------------------------
# DEFAULT SETTINGS
# --------------------------------------------------------------------------
INPUT_FOLDER = r"D:\Python__\Electoral roll 2026\Electoral roll pdf"
OUTPUT_FOLDER = r"D:\Python__\Electoral roll 2026\Electoral roll excel"
SUMMARY_NAME = "Summary.xlsx"
LOG_FILENAME = "conversion_log.txt"
CACHE_JSON = ".summary_cache.json"
CACHE_JOURNAL = ".summary_cache.jsonl"
STATE_NAME = ".conversion_state.json"
LEGACY_STATE = ".session_state.json"

UPPERCASE_NAMES = False
DEFAULT_RENDER_WIDTH = 1700
DEFAULT_MAX_HOURS = 7.5        # Fits inside a 7-8 hour conversion window
DEFAULT_PDF_TIMEOUT = 120      # Max seconds allowed per PDF before timing out
OCR_TIMEOUT = 90               # Max seconds per Tesseract call
CHUNK_PAGES = 10
WORKERS = max(1, (os.cpu_count() or 2) - 1)

for _p in (
    os.environ.get("TESSERACT_CMD"),
    r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
):
    if _p and os.path.exists(_p) and not shutil.which("tesseract"):
        pytesseract.pytesseract.tesseract_cmd = _p
        break

# Card geometry scaled relative to RENDER_WIDTH = 1983 baseline
BASE_W = 1983.0
BASE_COL_X = [(47, 665), (680, 1299), (1314, 1932)]
BASE_CARD_H = 249.0
BASE_BODY_RIGHT = 458.0

EPIC_RE = re.compile(r"[A-Z]{3}\d{7}")
GENDERS = ("Male", "Female", "Third Gender")
NAME_OK = re.compile(r"[A-Za-z .,'\-]+")
HOUSE_OK = re.compile(r"[A-Za-z0-9 #/.,\-()&]+")
EPIC_WL = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"


def geom_for_width(render_width: int):
    s = render_width / BASE_W
    col_x = [(int(round(a * s)), int(round(b * s))) for a, b in BASE_COL_X]
    card_h = BASE_CARD_H * s
    body_right = int(round(BASE_BODY_RIGHT * s))
    return col_x, card_h, body_right


# --------------------------------------------------------------------------
# TIME / LOG / SESSION BOOKKEEPING
# --------------------------------------------------------------------------
def fmt_ts(ts):
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")


def fmt_dur(sec):
    sec = int(round(max(0, sec)))
    h, r = divmod(sec, 3600)
    m, s = divmod(r, 60)
    return f"{h}h {m:02d}m {s:02d}s"


def log_event(out_root, message, echo=True):
    os.makedirs(out_root, exist_ok=True)
    line = f"[{fmt_ts(time.time())}] {message}"
    with open(os.path.join(out_root, LOG_FILENAME), "a", encoding="utf-8") as f:
        f.write(line + "\n")
    if echo:
        print("LOG: " + line)


def _atomic_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f)
    os.replace(tmp, path)


class Session:
    def __init__(self, out_root):
        self.out_root = out_root
        self.path = os.path.join(out_root, STATE_NAME)
        self.state = None
        self.last_hb = 0.0
        self.imported = None
        if os.path.exists(self.path):
            try:
                st = json.load(open(self.path, encoding="utf-8"))
                if isinstance(st, dict) and "sessions" in st:
                    self.state = st
            except Exception:
                self.state = None
        if self.state is None:
            self.state = self._import_legacy()

    def _import_legacy(self):
        starts, last_active, last_pdf, first_state = [], None, "", None
        log = os.path.join(self.out_root, LOG_FILENAME)
        if os.path.exists(log):
            for line in open(log, encoding="utf-8", errors="replace"):
                m = re.search(
                    r"SESSION STARTED \(First Start Time: (\d{4}-\d\d-\d\d \d\d:\d\d:\d\d)\)",
                    line,
                )
                if m:
                    try:
                        starts.append(
                            datetime.strptime(m.group(1), "%Y-%m-%d %H:%M:%S").timestamp()
                        )
                    except ValueError:
                        pass
        lp = os.path.join(self.out_root, LEGACY_STATE)
        if os.path.exists(lp):
            try:
                st = json.load(open(lp, encoding="utf-8"))
                last_active = st.get("last_active_time")
                last_pdf = st.get("last_pdf", "")
                first_state = st.get("first_start_time")
            except Exception:
                pass
        if first_state and (not starts or first_state > starts[-1] + 1):
            starts.append(first_state)
        if not starts:
            return None
        starts.sort()
        sessions = []
        for i, t in enumerate(starts):
            last = i + 1 == len(starts)
            end = (
                (last_active if (last and last_active and last_active >= t) else t)
                if last
                else starts[i + 1]
            )
            sessions.append(
                dict(
                    start_ts=t,
                    end_ts=end,
                    status="terminated",
                    last_heartbeat_ts=end,
                    in_progress=[last_pdf] if (last and last_pdf) else [],
                    done=0,
                    legacy=True,
                )
            )
        self.imported = dict(
            runs=len(starts),
            first=starts[0],
            last_active=sessions[-1]["end_ts"],
            last_pdf=last_pdf,
        )
        return dict(cycle_start_ts=starts[0], completed=False, sessions=sessions)

    def _save(self):
        _atomic_json(self.path, self.state)

    def _end(self, s):
        return s.get("end_ts") or s["last_heartbeat_ts"]

    def waiting_seconds(self):
        s = self.state["sessions"]
        return sum(
            max(0.0, s[i]["start_ts"] - self._end(s[i - 1])) for i in range(1, len(s))
        )

    def running_seconds(self):
        return sum(max(0.0, self._end(x) - x["start_ts"]) for x in self.state["sessions"])

    def interruptions(self):
        return sum(
            1
            for x in self.state["sessions"]
            if x["status"] in ("interrupted", "terminated")
        )

    def begin(self, pending, total, max_hours):
        now = time.time()
        st = self.state
        if st and st.get("completed") and pending:
            log_event(self.out_root, "-" * 70, echo=False)
            log_event(
                self.out_root,
                f"NEW CONVERSION CYCLE: {pending} PDF(s) still to convert (cap: {max_hours:.2f}h).",
            )
            st = None
        if st and not st.get("completed") and self.imported:
            log_event(
                self.out_root,
                f"CONTINUING from prior run: {self.imported['runs']} earlier start(s), "
                f"first start {fmt_ts(self.imported['first'])}; last activity {fmt_ts(self.imported['last_active'])}.",
            )
            self.imported = None
        if st and not st.get("completed"):
            last = st["sessions"][-1]
            if last["status"] == "running":
                last["end_ts"] = last["last_heartbeat_ts"]
                last["status"] = "terminated"
                inprog = ", ".join(last.get("in_progress") or []) or "(none recorded)"
                log_event(
                    self.out_root,
                    f"TERMINATED earlier run at {fmt_ts(last['end_ts'])}. In progress: {inprog}.",
                )
            gap = now - self._end(last)
            log_event(
                self.out_root,
                f"RESTARTED at {fmt_ts(now)} (gap: {fmt_dur(gap)}, time cap: {max_hours:.2f}h). "
                f"Pending: {pending} of {total} PDF(s).",
            )
        elif not st:
            st = dict(cycle_start_ts=now, completed=False, sessions=[])
            log_event(
                self.out_root,
                f"STARTED at {fmt_ts(now)} (time cap: {max_hours:.2f}h). "
                f"PDFs found: {total}, to convert: {pending}.",
            )
        st["sessions"].append(
            dict(
                start_ts=now,
                end_ts=None,
                status="running",
                last_heartbeat_ts=now,
                in_progress=[],
                done=0,
            )
        )
        self.state = st
        self.last_hb = now
        self._save()

    def heartbeat(self, in_progress, done, force=False):
        now = time.time()
        if not force and now - self.last_hb < 8:
            return
        cur = self.state["sessions"][-1]
        cur["last_heartbeat_ts"] = now
        cur["in_progress"] = list(in_progress)
        cur["done"] = done
        self.last_hb = now
        self._save()

    def time_limit_reached(self, in_progress, done, total_done, total, elapsed_sec):
        now = time.time()
        cur = self.state["sessions"][-1]
        cur.update(
            end_ts=now,
            status="time_cap_reached",
            last_heartbeat_ts=now,
            in_progress=list(in_progress),
            done=done,
        )
        self._save()
        log_event(
            self.out_root,
            f"TIME BUDGET REACHED after {fmt_dur(elapsed_sec)} at {fmt_ts(now)}. "
            f"Converted this run: {done}; finished overall: {total_done}/{total}.",
        )

    def interrupted(self, in_progress, done, total_done, total):
        now = time.time()
        cur = self.state["sessions"][-1]
        cur.update(
            end_ts=now,
            status="interrupted",
            last_heartbeat_ts=now,
            in_progress=list(in_progress),
            done=done,
        )
        self._save()
        n = self.interruptions()
        log_event(
            self.out_root,
            f"STOPPED (interruption #{n}) by user at {fmt_ts(now)}. "
            f"Active PDFs: {'; '.join(in_progress) or '(none)'}. "
            f"Finished overall: {total_done}/{total} PDF(s).",
        )

    def completed(self):
        now = time.time()
        cur = self.state["sessions"][-1]
        cur.update(end_ts=now, status="completed", last_heartbeat_ts=now, in_progress=[])
        self.state["completed"] = True
        self.state["end_ts"] = now
        self._save()
        return self.final_report()

    def paused_without_finishing(self):
        now = time.time()
        cur = self.state["sessions"][-1]
        cur.update(end_ts=now, status="ended", last_heartbeat_ts=now, in_progress=[])
        self._save()

    def final_report(self, log=True):
        st = self.state
        start, end = st["cycle_start_ts"], st["end_ts"]
        running, waiting = self.running_seconds(), self.waiting_seconds()
        lines = [
            "CONVERSION COMPLETED.",
            f"   First start          : {fmt_ts(start)}",
            f"   Final end            : {fmt_ts(end)}",
            f"   Total running time   : {fmt_dur(running)}",
            f"   Total waiting time   : {fmt_dur(waiting)}",
            f"   GRAND TOTAL          : {fmt_dur(running + waiting)}",
            f"   Interruptions        : {self.interruptions()}",
        ]
        msg = "\n".join(lines)
        if log:
            log_event(self.out_root, msg, echo=False)
        return msg


# --------------------------------------------------------------------------
# PDF -> IMAGE
# --------------------------------------------------------------------------
class PageReader:
    def __init__(self, pdf, render_width):
        self.pdf = pdf
        self.render_width = render_width
        self.doc = None
        try:
            import pymupdf as fitz
        except ImportError:
            try:
                import fitz
            except ImportError:
                fitz = None
        self.fitz = fitz
        if fitz is not None and hasattr(fitz, "open") and hasattr(fitz, "Matrix"):
            try:
                self.doc = fitz.open(pdf)
            except Exception as e:
                raise ValueError(
                    f"PDF cannot be opened - file is corrupt or not a valid PDF ({e})"
                )
        else:
            self.fitz = None

    def count(self):
        if self.doc is not None:
            return len(self.doc)
        res = subprocess.run(["pdfinfo", self.pdf], capture_output=True, text=True)
        m = re.search(r"Pages:\s+(\d+)", res.stdout)
        if not m:
            raise ValueError("PDF cannot be opened - file is corrupt or not a valid PDF")
        return int(m.group(1))

    def render(self, pageno):
        if self.doc is not None:
            pg = self.doc[pageno - 1]
            z = self.render_width / pg.rect.width
            matrix = self.fitz.Matrix(z, z)
            gray = getattr(self.fitz, "csGRAY", 1)
            pix = pg.get_pixmap(matrix=matrix, colorspace=gray, alpha=False)
            return Image.frombytes("L", (pix.width, pix.height), pix.samples)
        with tempfile.TemporaryDirectory() as tmp:
            base = os.path.join(tmp, "p")
            subprocess.run(
                [
                    "pdftoppm",
                    "-f",
                    str(pageno),
                    "-l",
                    str(pageno),
                    "-gray",
                    "-png",
                    "-scale-to-x",
                    str(self.render_width),
                    "-scale-to-y",
                    "-1",
                    self.pdf,
                    base,
                ],
                check=True,
                capture_output=True,
            )
            f = glob.glob(base + "*.png")[0]
            return Image.open(f).convert("L").copy()

    def close(self):
        if self.doc is not None:
            try:
                self.doc.close()
            except Exception:
                pass


def ocr(img, psm, whitelist=None):
    cfg = f"--psm {psm}"
    if whitelist:
        cfg += f" -c tessedit_char_whitelist={whitelist}"
    return pytesseract.image_to_string(img, config=cfg, timeout=OCR_TIMEOUT).strip()


# --------------------------------------------------------------------------
# PAGE 1 PARSING & CARD GEOMETRY
# --------------------------------------------------------------------------
FIELD_LABELS = {
    "Main Town or Village": r"Main\s*Town\s*or\s*Village",
    "Ward": r"\bWard",
    "Post Office": r"Post\s*Office",
    "Police Station": r"Police\s*Station",
    "District": r"\bDistrict",
}


def _first_value(text, pattern):
    for rx in (
        r"^[ \t]*" + pattern + r"[ \t]*[:>;]?[ \t]*(.*)$",
        pattern + r"[ \t]*[:>;][ \t]*(.*)$",
    ):
        for m in re.finditer(rx, text, re.I | re.M):
            value = re.sub(r"^[\s:>;|]+", "", m.group(1)).strip()
            if value:
                return value
    return ""


def find_page1_fields(info, text):
    for key, pattern in FIELD_LABELS.items():
        if not info.get(key):
            info[key] = _first_value(text, pattern)
    if not info.get("Pin Code"):
        m = re.search(r"Pin[ \t]*code[ \t]*[:>;]?[ \t]*(\d{6})", text, re.I)
        info["Pin Code"] = m.group(1) if m else ""


def extract_polling_station(lines, full_text):
    """Extracts 'No. and Name of Polling Station' reliably across formats."""
    i0 = next(
        (
            i
            for i, l in enumerate(lines)
            if re.search(r"(?:No\.?\s*and\s*)?Name\s*of\s*Polling\s*Station", l, re.I)
        ),
        None,
    )
    if i0 is not None:
        # 1. Check inline after ':' on the same line
        inline = re.sub(
            r"^.*?(?:No\.?\s*and\s*)?Name\s*of\s*Polling\s*Station\s*[:\-]?\s*",
            "",
            lines[i0],
            flags=re.I,
        ).strip(" :;-")
        if inline and not re.match(r"^address\s*of\s*polling\s*station", inline, re.I):
            # If next line continues the station name before 'Address of Polling Station'
            parts = [inline]
            for l in lines[i0 + 1 : i0 + 5]:
                if re.search(
                    r"Address\s*of\s*Polling\s*Station|^4\.\s*NUMBER\s*OF\s*ELECTORS",
                    l,
                    re.I,
                ):
                    break
                if re.match(r"^\d+\s*-\s*\S", l):
                    break
                if l.strip():
                    parts.append(l.strip())
            return re.sub(r"\s+", " ", " ".join(parts)).strip()

        # 2. Otherwise inspect subsequent lines until 'Address of Polling Station'
        parts = []
        for l in lines[i0 + 1 : i0 + 8]:
            if re.search(
                r"Address\s*of\s*Polling\s*Station|^4\.\s*NUMBER\s*OF\s*ELECTORS",
                l,
                re.I,
            ):
                break
            if l.strip():
                parts.append(l.strip())
        if parts:
            return re.sub(r"\s+", " ", " ".join(parts)).strip(" :;-")

    # 3. Regex fallback directly over full Page-1 text
    m = re.search(
        r"(?:No\.?\s*and\s*)?Name\s*of\s*Polling\s*Station\s*[:\-]?\s*(.+?)(?=\n\s*Address\s*of\s*Polling\s*Station|\n\s*4\.\s*NUMBER\s*OF\s*ELECTORS|\Z)",
        full_text,
        re.I | re.S,
    )
    if m:
        val = re.sub(r"\s+", " ", m.group(1)).strip(" :;-")
        if val:
            return val
    return ""


def parse_page1(img):
    big = img.resize((img.width * 3 // 2, img.height * 3 // 2), Image.LANCZOS)
    lines = [l.strip() for l in ocr(big, 4).splitlines() if l.strip()]
    text = "\n".join(lines)
    info = {}

    def grab(label, pattern, default=""):
        m = re.search(pattern, text, re.I | re.M)
        info[label] = m.group(1).strip() if m else default

    m = re.search(
        r"Reservation Status of Assembly Constituency[ \t]*:[ \t]*(.+?)(?:[ \t]*\|?[ \t]*Part[ \t]*No.*)?$",
        text,
        re.I | re.M,
    )
    info["Assembly Constituency"] = m.group(1).strip() if m else ""
    grab("Date of Updation", r"Date of Updation\s*[:\-]?\s*(\d{2}-\d{2}-\d{4})")
    find_page1_fields(info, text)
    if any(not info.get(k) for k in (*FIELD_LABELS, "Pin Code")):
        W, H = img.size
        right = img.crop((int(W * 0.42), int(H * 0.22), W, int(H * 0.78)))
        right = right.resize((right.width * 3 // 2, right.height * 3 // 2), Image.LANCZOS)
        find_page1_fields(info, ocr(right, 6))
    grab("Patwari", r"^Patwari[ \t]*[:>]?[ \t]*(.*)$")
    m = re.search(r"^Tehsil[ \t]*[:>]?[ \t]*(.*)$", text, re.I | re.M)
    info["Tehsil"] = m.group(1).strip() if m else ""
    if info["Tehsil"].lower().startswith(("district", "pin")):
        info["Tehsil"] = ""

    info["Polling Station"] = extract_polling_station(lines, text)

    addr = []
    i1 = next(
        (i for i, l in enumerate(lines) if re.search(r"Address of Polling Station", l, re.I)),
        None,
    )
    if i1 is not None:
        for l in lines[i1 + 1 :]:
            if re.match(r"^4\.", l) or re.search(r"NUMBER OF ELECTORS", l, re.I):
                break
            addr.append(l)
    info["Polling Station Address"] = " ".join(addr).replace(" ,", ",")

    sections = {}
    i2 = next(
        (i for i, l in enumerate(lines) if re.search(r"name of sections", l, re.I)),
        None,
    )
    if i2 is not None:
        for l in lines[i2 + 1 :]:
            if re.match(r"^Main Town", l, re.I):
                break
            m = re.match(r"^(\d+)\s*-\s*(.+)$", l)
            if m:
                section_name = re.sub(r"[\s.]*\d+\s*$", "", m.group(2).strip())
                sections[int(m.group(1))] = f"{m.group(1)}-{section_name}"
    info["_sections"] = sections
    return info


def _hlines(dark, frac=0.9):
    rows = np.where(dark.sum(axis=1) > frac * dark.shape[1])[0]
    if len(rows) == 0:
        return []
    g, s, p = [], rows[0], rows[0]
    for y in rows[1:]:
        if y - p > 2:
            g.append((s + p) // 2)
            s = y
        p = y
    g.append((s + p) // 2)
    return g


def _row_crops(img):
    arr = np.array(img)
    for thr in (140, 190):
        ys = _hlines(arr < thr)
        crops, k = [], len(ys) - 1
        while k >= 1 and len(crops) < 3:
            if 40 <= ys[k] - ys[k - 1] <= 200:
                crop = arr[ys[k - 1] + 4 : ys[k] - 3, :].copy()
                d = crop < 140
                for x in np.where(d.sum(axis=0) > 0.8 * d.shape[0])[0]:
                    crop[:, max(0, x - 2) : x + 3] = 255
                crops.append(crop)
            k -= 1
        if crops:
            return crops
    return []


def last_row_numbers(img, scales=(2,)):
    crops = _row_crops(img)
    if not crops:
        return []
    with tempfile.TemporaryDirectory(prefix="roll_") as tmp:
        paths = []
        for ci, crop in enumerate(crops):
            for sc in scales:
                im = Image.fromarray(crop).resize(
                    (crop.shape[1] * sc, crop.shape[0] * sc), Image.LANCZOS
                )
                p = os.path.join(tmp, f"r{ci}_{sc}.png")
                im.save(p, compress_level=1)
                paths.append(p)
        words = tess_batch(paths, 7, "0123456789")
    return [
        [int(t) for _cy, _x, t in sorted(w, key=lambda z: z[1]) if t.isdigit()]
        for w in words
    ]


def declared_counts(page1_img, get_last_img):
    sources = [("page1", lambda: page1_img), ("last", get_last_img)]
    for scales in ((2,), (2, 3)):
        votes = Counter()
        for _name, get_img in sources:
            try:
                for nums in last_row_numbers(get_img(), scales):
                    for i in range(len(nums) - 3):
                        m, f, t, total = nums[i : i + 4]
                        if total > 0 and m + f + t == total and t <= min(m, f):
                            votes[(total, m, f, t)] += 1
            except Exception:
                continue
            if votes:
                break
        if votes:
            total, male, female, third = votes.most_common(1)[0][0]
            return dict(total=total, male=male, female=female, third=third)
    return None


def extract_official_summary(img):
    w, h = img.size
    row_bands = {
        "mother": (286 / 1448, 422 / 1448),
        "included": (422 / 1448, 516 / 1448),
        "deleted": (516 / 1448, 610 / 1448),
        "gender_mod": (610 / 1448, 661 / 1448),
        "net": (661 / 1448, 712 / 1448),
    }
    col_bands = [
        (663 / 1024, 747 / 1024),
        (747 / 1024, 832 / 1024),
        (832 / 1024, 917 / 1024),
        (917 / 1024, 1002 / 1024),
    ]
    out = {}
    for row_name, (yt, yb) in row_bands.items():
        vals = []
        for xl, xr in col_bands:
            x0 = int((xl + 0.05 * (xr - xl)) * w)
            x1 = int((xr - 0.05 * (xr - xl)) * w)
            y0 = int((yt + 0.10 * (yb - yt)) * h)
            y1 = int((yb - 0.10 * (yb - yt)) * h)
            cell = img.crop((x0, y0, x1, y1)).resize(
                (max(1, (x1 - x0) * 2), max(1, (y1 - y0) * 2)), Image.LANCZOS
            )
            text = pytesseract.image_to_string(
                cell, config="--psm 6 -c tessedit_char_whitelist=0123456789"
            ).strip()
            m = re.search(r"\d+", text)
            vals.append(int(m.group()) if m else None)
        out[row_name] = vals
    if any(v is None for vals in out.values() for v in vals):
        return None
    for vals in out.values():
        if vals[0] + vals[1] + vals[2] != vals[3]:
            return None
    for j in range(4):
        if (
            out["mother"][j]
            + out["included"][j]
            - out["deleted"][j]
            + out["gender_mod"][j]
            != out["net"][j]
        ):
            return None
    return out


def _line_centres(dark, x0, x1):
    sub = dark[:, x0 + 8 : x1 - 8]
    hits = np.where(sub.sum(axis=1) > 0.85 * sub.shape[1])[0]
    if len(hits) == 0:
        return []
    groups, s, p = [], hits[0], hits[0]
    for y in hits[1:]:
        if y - p > 2:
            groups.append((s + p) // 2)
            s = y
        p = y
    groups.append((s + p) // 2)
    return groups


def find_cards(img, col_x, card_h):
    dark = np.array(img) < 120
    boxes = []
    for c, (x0, x1) in enumerate(col_x):
        ys = _line_centres(dark, x0, x1)
        i, r = 0, 0
        while i < len(ys) - 1:
            if 0.85 * card_h <= ys[i + 1] - ys[i] <= 1.15 * card_h:
                boxes.append((r, c, x0, ys[i], x1, ys[i + 1] + 1))
                r += 1
                i += 2
            else:
                i += 1
    boxes.sort()
    return boxes


# --------------------------------------------------------------------------
# CARD PARSING & VALIDATION
# --------------------------------------------------------------------------
REL = {
    "father": "Father",
    "husband": "Husband",
    "mother": "Mother",
    "other": "Other",
}
_LETTER_FIX = {
    "0": ("O", "o"),
    "1": ("I", "l"),
    "|": ("I", "l"),
    "!": ("I", "l"),
    "5": ("S", "s"),
    "8": ("B", "b"),
}


def fix_name_letters(s):
    s = re.sub(r"[\[\]]", "", s)
    firsts = [t[0] for t in s.split() if t[0].isalpha()]
    style_lower = bool(firsts) and all(c.islower() for c in firsts)
    out, n = [], len(s)
    for i, ch in enumerate(s):
        if ch in _LETTER_FIX:
            right, j = "", i + 1
            while j < n and (s[j].isalpha() or s[j] in _LETTER_FIX):
                if s[j].isalpha():
                    right = s[j]
                    break
                j += 1
            left = out[-1] if out and out[-1].isalpha() else ""
            if right.islower() and not left:
                lower = style_lower
            else:
                lower = right.islower() or left.islower()
            out.append(_LETTER_FIX[ch][1 if lower else 0])
        else:
            out.append(ch)
    t = "".join(out)
    t = re.sub(r"^[^A-Za-z]+", "", t)
    t = re.sub(r"[,\s]+$", "", t)
    return t.strip()


def fuzzy_label(label):
    key = re.sub(r"[^a-z]", "", label.lower())
    if not key:
        return None
    candidates = {
        "name": ["name"],
        "house": ["housenumber", "houseno"],
        "age": ["age"],
        "father": ["fathersname", "fathername"],
        "husband": ["husbandsname", "husbandname"],
        "mother": ["mothersname", "mothername"],
        "other": ["othersname", "othername", "others", "otherrelationname"],
    }
    best, best_score = None, 0.0
    for field, names in candidates.items():
        for n in names:
            score = difflib.SequenceMatcher(None, key, n).ratio()
            if score > best_score:
                best, best_score = field, score
    return best if best_score >= 0.72 else None


def split_fuzzy(line):
    m = re.match(r"^([^:;=]{1,30}?)\s*[:;=]\s*(.*)$", line)
    if m:
        field = fuzzy_label(m.group(1))
        if field:
            return field, m.group(2)
    return None, line


def parse_body(text):
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    fields = []
    for l in lines:
        if re.match(
            r"^(Name|Father'?s? Name|Husband'?s? Name|Mother'?s? Name|Other'?s? Name|Others?|House Number|Age)\s*[:;.]?",
            l,
            re.I,
        ):
            fields.append(l)
        elif split_fuzzy(l)[0]:
            fields.append(l)
        elif fields:
            fields[-1] += " " + l
    name = rel_t = rel = house = age = gender = ""
    for f in fields:
        m = re.match(r"^Name\s*[:;.]?\s*(.*)$", f, re.I)
        if m and not name and not re.match(
            r"^(Fathers?|Husbands?|Mothers?|Others?)\s*(Name)?\s*[:;.]", f, re.I
        ):
            name = m.group(1).strip()
            continue
        m = re.match(
            r"^(Father\'?s?|Husband\'?s?|Mother\'?s?|Other\'?s?)\s*(?:Name)?\s*[:;.=]\s*(.*)$",
            f,
            re.I,
        )
        if m:
            rel_key = m.group(1).lower().replace("'", "").rstrip("s")
            rel_t, rel = REL[rel_key], m.group(2).strip()
            continue
        m = re.match(r"^House\s*Number\s*[:;.]?\s*(.*)$", f, re.I)
        if m:
            house = m.group(1).strip()
            continue
        m = re.match(
            r"^Age\s*[:;.]?\s*(\d+)?\s*(?:Gender\s*[:;.]?\s*(\w+))?", f, re.I
        )
        if m:
            age, gender = (m.group(1) or ""), (m.group(2) or "")
            continue
        kind, value = split_fuzzy(f)
        if kind == "name" and not name:
            name = value
        elif kind in REL and not rel:
            rel_t, rel = REL[kind], value
        elif kind == "house" and not house:
            house = value
    if not age:
        m = re.search(r"Age\s*[:;.]?\s*(\d+)", text, re.I)
        age = m.group(1) if m else ""
    if not gender:
        m = re.search(r"\b(Male|Female|Third)\b", text, re.I)
        gender = m.group(1) if m else ""
    g = gender.lower()
    if g.startswith("male") or g == "m":
        gender = "Male"
    elif g.startswith("fem") or g == "f":
        gender = "Female"
    elif g.startswith(("third", "other", "tg")):
        gender = "Third Gender"
    else:
        gender = ""

    def clean(s):
        s = re.sub(r"^[=:;\s]+", "", s)
        return re.sub(r"\s{2,}", " ", s).strip()

    name, rel = fix_name_letters(clean(name)), fix_name_letters(clean(rel))
    if UPPERCASE_NAMES:
        name, rel = name.upper(), rel.upper()
    house = re.sub(r"\b(?:Photo|Available)\b", "", clean(house), flags=re.I)
    house = re.sub(r"\s{2,}", " ", house).strip(" ,;:")
    return dict(
        name=name,
        rel_type=rel_t,
        rel_name=rel,
        house=house,
        age=age,
        gender=gender,
    )


_TO_LETTER = {"0": "O", "1": "I", "2": "Z", "4": "A", "5": "S", "6": "G", "8": "B"}
_TO_DIGIT = {
    "O": "0",
    "Q": "0",
    "D": "0",
    "I": "1",
    "L": "1",
    "Z": "2",
    "S": "5",
    "G": "6",
    "B": "8",
}


def normalize_epic(raw):
    s = re.sub(r"[^A-Z0-9]", "", (raw or "").upper())
    if EPIC_RE.fullmatch(s):
        return s
    best = None
    for start in range(0, max(0, len(s) - 10) + 1):
        w = s[start : start + 10]
        if len(w) < 10:
            continue
        fixes, out, ok = 0, [], True
        for i, ch in enumerate(w):
            if i < 3:
                if ch.isalpha():
                    out.append(ch)
                elif ch in _TO_LETTER:
                    out.append(_TO_LETTER[ch])
                    fixes += 1
                else:
                    ok = False
                    break
            else:
                if ch.isdigit():
                    out.append(ch)
                elif ch in _TO_DIGIT:
                    out.append(_TO_DIGIT[ch])
                    fixes += 1
                else:
                    ok = False
                    break
        if ok and (best is None or fixes < best[0]):
            best = (fixes, "".join(out))
    return best[1] if best else s


def field_ok(field, d):
    if field == "epic":
        return bool(EPIC_RE.fullmatch(d.get("epic", "")))
    if field == "name":
        v = d.get("name", "")
        return bool(v) and bool(NAME_OK.fullmatch(v))
    if field == "rel":
        v = d.get("rel_name", "")
        return bool(v) and bool(NAME_OK.fullmatch(v))
    if field == "house":
        v = d.get("house", "")
        return bool(v) and v not in ("-", "_") and bool(HOUSE_OK.fullmatch(v))
    if field == "age":
        a = d.get("age", "")
        return a.isdigit() and 18 <= int(a) <= 110
    if field == "gender":
        return d.get("gender", "") in GENDERS
    return True


HARD = ("epic", "name", "gender")
SOFT = ("rel", "house", "age")


def card_problems(d):
    hard = [f for f in HARD if not field_ok(f, d)]
    soft = [f for f in SOFT if not field_ok(f, d)]
    a = d.get("age", "")
    if "age" in soft and not a.isdigit():
        soft.remove("age")
        hard.append("age")
    if "rel" in soft and d.get("rel_name") and not NAME_OK.fullmatch(d["rel_name"]):
        soft.remove("rel")
        hard.append("rel")
    return hard, soft


def merge_reading(old, new, fields):
    out = dict(old)
    groups = {
        "epic": ["epic"],
        "name": ["name"],
        "rel": ["rel_type", "rel_name"],
        "house": ["house"],
        "age": ["age"],
        "gender": ["gender"],
    }
    for f in fields:
        if field_ok(f, out):
            continue
        if field_ok(f, new) or (not out.get(groups[f][-1]) and new.get(groups[f][-1])):
            for k in groups[f]:
                if new.get(k):
                    out[k] = new[k]
    return out


# --------------------------------------------------------------------------
# BATCHED OCR
# --------------------------------------------------------------------------
_counter = [0]


def _stack(parts, gap, pad=10):
    W = max(p.width for p in parts) + 2 * pad
    spans, y = [], gap // 2
    for p in parts:
        spans.append((y, y + p.height))
        y += p.height + gap
    canvas = Image.new("L", (W, y + gap // 2), 255)
    for p, (y0, _y1) in zip(parts, spans):
        canvas.paste(p, (pad, y0))
    return canvas, spans


def _scaled(im, scale):
    return im if scale == 1 else im.resize((im.width * scale, im.height * scale), Image.LANCZOS)


def _epic_strip(cr):
    w = cr.size[0]
    return cr.crop((int(w * 0.5), 4, w - 2, 50))


def _body_strip(cr, body_right):
    w, h = cr.size
    return cr.crop((4, 54, min(body_right, w - 4), h - 2))


def tess_batch(paths, psm, whitelist=None):
    listing = paths[0] + ".list.txt"
    with open(listing, "w", encoding="utf-8") as f:
        f.write("\n".join(paths) + "\n")
    cmd = [
        pytesseract.pytesseract.tesseract_cmd,
        listing,
        "stdout",
        "--psm",
        str(psm),
    ]
    if whitelist:
        cmd += ["-c", f"tessedit_char_whitelist={whitelist}"]
    cmd.append("tsv")
    words = [[] for _ in paths]
    try:
        res = subprocess.run(
            cmd, capture_output=True, timeout=OCR_TIMEOUT * max(2, len(paths))
        )
        if res.returncode != 0:
            raise RuntimeError(res.stderr.decode("utf-8", "replace")[:200])
        for line in res.stdout.decode("utf-8", "replace").splitlines()[1:]:
            f = line.split("\t")
            if len(f) < 12 or f[0] != "5":
                continue
            t = "\t".join(f[11:]).strip()
            pg = int(f[1]) - 1
            if t and 0 <= pg < len(paths):
                words[pg].append((int(f[7]) + int(f[9]) / 2.0, int(f[6]), t))
        return words
    except Exception:
        cfg = f"--psm {psm}" + (
            f" -c tessedit_char_whitelist={whitelist}" if whitelist else ""
        )
        out = []
        for p in paths:
            d = pytesseract.image_to_data(
                Image.open(p),
                config=cfg,
                output_type=pytesseract.Output.DICT,
                timeout=OCR_TIMEOUT,
            )
            out.append([
                (d["top"][i] + d["height"][i] / 2.0, d["left"][i], str(t).strip())
                for i, t in enumerate(d["text"])
                if str(t).strip()
            ])
        return out


def _slots_from_words(words, spans, scale):
    words = sorted(words)
    lines, thr = [], 10.0 * scale
    for cy, left, t in words:
        if lines and cy - lines[-1][0] <= thr:
            lines[-1][1].append((left, t))
            lines[-1][0] = (lines[-1][0] + cy) / 2.0
        else:
            lines.append([cy, [(left, t)]])
    starts = [s[0] for s in spans]
    slots = [[] for _ in spans]
    for cy, ws in lines:
        k = max(0, bisect_right(starts, cy) - 1)
        slots[k].append(" ".join(t for _l, t in sorted(ws)))
    return slots


def run_canvases(items, psm, whitelist, scale, tmp):
    paths = []
    for cv, _sp in items:
        _counter[0] += 1
        p = os.path.join(tmp, f"c{_counter[0]}.png")
        cv.save(p, compress_level=1)
        paths.append(p)
    words = tess_batch(paths, psm, whitelist)
    out = [_slots_from_words(w, sp, scale) for w, (_cv, sp) in zip(words, items)]
    for p in paths:
        try:
            os.remove(p)
        except OSError:
            pass
    return out


def card_items(crops, scale, kind, body_right, per=24):
    items = []
    for i in range(0, len(crops), per):
        part = crops[i : i + per]
        strips = [
            _scaled(
                _epic_strip(c) if kind == "epic" else _body_strip(c, body_right),
                scale,
            )
            for c in part
        ]
        items.append(_stack(strips, 14 * scale))
    return items


def ocr_cards(crops, scale, psm, kind, body_right, tmp):
    if not crops:
        return []
    items = card_items(crops, scale, kind, body_right)
    slots = run_canvases(items, psm, EPIC_WL if kind == "epic" else None, scale, tmp)
    flat = [s for sl in slots for s in sl]
    if kind == "epic":
        return [normalize_epic("".join(s)) for s in flat]
    return [parse_body("\n".join(s)) for s in flat]


# --------------------------------------------------------------------------
# NOTES & EXCEL
# --------------------------------------------------------------------------
PAGE1_REQUIRED = [
    "Assembly Constituency",
    "Date of Updation",
    "Main Town or Village",
    "Ward",
    "Post Office",
    "Police Station",
    "District",
    "Pin Code",
    "Polling Station",
    "Polling Station Address",
]


def fmt_serials(serials, limit=8):
    s = ", ".join(str(x) for x in serials[:limit])
    return s + (f" (+{len(serials) - limit} more)" if len(serials) > limit else "")


def build_notes(records, page1, declared, errors, found_pages, full_run):
    notes = list(errors)
    if not found_pages:
        notes.append("No voter-card pages found")
    for k in PAGE1_REQUIRED:
        if not str(page1.get(k, "")).strip():
            notes.append(f"Page-1 detail missing: {k}")
    if declared is None:
        notes.append("Could not read the elector totals printed in the PDF")

    n = len(records)
    male = sum(r["gender"] == "Male" for r in records)
    female = sum(r["gender"] == "Female" for r in records)
    third = sum(r["gender"] == "Third Gender" for r in records)
    if declared and full_run:
        if n != declared["total"]:
            notes.append(f"Cards read {n} but roll total is {declared['total']}")
        for lab, got, exp in (
            ("Male", male, declared["male"]),
            ("Female", female, declared["female"]),
            ("Third gender", third, declared["third"]),
        ):
            if got != exp:
                notes.append(f"{lab} read {got} but roll says {exp}")

    def serials(pred):
        return [r["serial"] for r in records if pred(r)]

    checks = [
        ("Name missing", lambda r: not r["name"]),
        (
            "Name has digits/symbols (names are letters only)",
            lambda r: r["name"] and not NAME_OK.fullmatch(r["name"]),
        ),
        ("Relative's name missing", lambda r: not r["rel_name"]),
        (
            "Relative's name has digits/symbols",
            lambda r: r["rel_name"] and not NAME_OK.fullmatch(r["rel_name"]),
        ),
        ("House No. missing", lambda r: not r["house"]),
        (
            "House No. is '-' or '_' (kept as in PDF)",
            lambda r: r["house"] in ("-", "_"),
        ),
        (
            "House No. contains non-standard characters",
            lambda r: r["house"] not in ("", "-", "_")
            and not HOUSE_OK.fullmatch(r["house"]),
        ),
        ("Age missing", lambda r: not r["age"]),
        (
            "Age under 18 (kept as read)",
            lambda r: r["age"].isdigit() and int(r["age"]) < 18,
        ),
        (
            "Age out of range (>110)",
            lambda r: r["age"].isdigit() and int(r["age"]) > 110,
        ),
        ("Gender missing", lambda r: not r["gender"]),
        ("EPIC ID missing/invalid", lambda r: not EPIC_RE.fullmatch(r["epic"])),
    ]
    for label, pred in checks:
        s = serials(pred)
        if s:
            notes.append(f"{label}: {len(s)} card(s), serial {fmt_serials(s)}")
    seen = {}
    for r in records:
        if r["epic"]:
            seen.setdefault(r["epic"], []).append(r["serial"])
    dup = sorted(s for ss in seen.values() if len(ss) > 1 for s in ss)
    if dup:
        notes.append(f"Duplicate EPIC ID: serial {fmt_serials(dup)}")
    odd = [r["serial"] for r in records if r.get("epic_prefix_odd")]
    if odd:
        notes.append(f"Unusual EPIC prefix (verify): serial {fmt_serials(odd)}")
    return notes


HEADERS = [
    "SI. NO.",
    "Assembly Constituency",
    "Date of Updation",
    "Main Town or Village",
    "Ward",
    "Post Office",
    "Police Station",
    "Patwari",
    "Tehsil",
    "District",
    "Pin Code",
    "Polling Station",
    "Polling Station Address",
    "Section No and Name",
    "Name",
    "Relation",
    "Relative's Name",
    "House No.",
    "Age",
    "Gender",
    "EPIC ID",
]
WIDTHS = [
    10, 34, 14, 22, 12, 16, 26, 10, 10, 18, 10, 38, 60, 52, 30, 10, 30, 14, 6, 9, 14
]
DATA_ROW_HEIGHT = 34

HEAD_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
HEAD_FILL = PatternFill("solid", fgColor="1F4E78")
THIN = Side(style="thin", color="BFBFBF")
_F, _B = Font(name="Arial", size=10), Border(bottom=THIN)
_A_V = Alignment(vertical="center")
_A_C = Alignment(horizontal="center", vertical="center")
_A_W = Alignment(vertical="center", wrap_text=True)


def blank(v):
    return None if v == "" else v


def build_voter_rows(page1, records):
    p1 = [
        page1.get(k, "")
        for k in (
            "Assembly Constituency",
            "Date of Updation",
            "Main Town or Village",
            "Ward",
            "Post Office",
            "Police Station",
            "Patwari",
            "Tehsil",
            "District",
            "Pin Code",
            "Polling Station",
            "Polling Station Address",
        )
    ]
    pin = p1[9]
    p1[9] = int(pin) if str(pin).isdigit() else pin
    rows = []
    for rec in records:
        row = [
            rec["serial"],
            *p1,
            rec["section"],
            rec["name"],
            rec["rel_type"],
            rec["rel_name"],
            rec["house"],
            int(rec["age"]) if str(rec["age"]).isdigit() else rec["age"],
            rec["gender"],
            rec["epic"],
        ]
        rows.append([blank(v) for v in row])
    return rows


def write_voter_excel(path, page1, records):
    wb = Workbook()
    ws = wb.active
    ws.title = "Electors"
    ws.append(HEADERS)
    for row in build_voter_rows(page1, records):
        ws.append(row)

    for c in ws[1]:
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
    ws.row_dimensions[1].height = 32
    for row in ws.iter_rows(min_row=2):
        ws.row_dimensions[row[0].row].height = DATA_ROW_HEIGHT
        for c in row:
            c.font, c.border, c.alignment = _F, _B, _A_V
        for idx in (0, 10, 18, 19):
            row[idx].alignment = _A_C
        row[12].alignment = _A_W
        row[17].number_format = "@"
        row[17].alignment = _A_W
    for i, w in enumerate(WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{max(ws.max_row, 1)}"
    tmp = path + ".tmp"
    wb.save(tmp)
    os.replace(tmp, path)


SUMMARY_HEADERS = [
    "S. No.",
    "District Name",
    "AC Name",
    "Part Name",
    "Status",
    "Mother Roll - Male",
    "Mother Roll - Female",
    "Mother Roll - Third Gender",
    "Included - Male",
    "Included - Female",
    "Included - Third Gender",
    "Deleted - Male",
    "Deleted - Female",
    "Deleted - Third Gender",
    "Net Electors - Male",
    "Net Electors - Female",
    "Net Electors - Third Gender",
    "Grand Total",
    "Note",
]
SUMMARY_WIDTHS = [
    10, 26, 36, 44, 12, 15, 16, 20, 14, 16, 20, 14, 16, 20, 17, 18, 22, 14, 75
]


def natural_key(s):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", s)]


def write_summary(path, rows):
    rows = sorted(
        rows,
        key=lambda r: (
            natural_key(r.get("district", "")),
            natural_key(r.get("ac", "")),
            natural_key(r.get("pdf", "")),
        ),
    )
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    for col, title in enumerate(SUMMARY_HEADERS[:5], 1):
        ws.cell(1, col, title).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
    groups = [
        (6, 8, "Mother Roll"),
        (9, 11, "Included"),
        (12, 14, "Deleted"),
        (15, 17, "Net Electors"),
    ]
    for a, b, title in groups:
        ws.merge_cells(start_row=1, start_column=a, end_row=1, end_column=b)
        ws.cell(1, a, title)
    ws.merge_cells(start_row=1, start_column=18, end_row=2, end_column=18)
    ws.cell(1, 18, "Grand Total")
    ws.merge_cells(start_row=1, start_column=19, end_row=2, end_column=19)
    ws.cell(1, 19, "Note")
    subheads = ["Male", "Female", "Third Gender"] * 4
    for i, title in enumerate(subheads, 6):
        ws.cell(2, i, title)
    for i, r in enumerate(rows, 1):
        counts = r.get("official", {}) or {}
        mother = counts.get("mother", [None] * 4)
        included = counts.get("included", [None] * 4)
        deleted = counts.get("deleted", [None] * 4)
        net = counts.get(
            "net",
            [r.get("male"), r.get("female"), r.get("third"), r.get("total")],
        )
        vals = [
            i,
            r.get("district", ""),
            r.get("ac", ""),
            r.get("pdf", ""),
            r.get("status", "CHECK"),
            *mother[:3],
            *included[:3],
            *deleted[:3],
            *net[:3],
            net[3],
            r.get("note", ""),
        ]
        ws.append(vals)
    for row in ws.iter_rows(min_row=1, max_row=2, max_col=len(SUMMARY_HEADERS)):
        for c in row:
            c.font, c.fill = HEAD_FONT, HEAD_FILL
            c.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
            c.border = _B
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 28
    ok_fill = PatternFill("solid", fgColor="E2EFDA")
    chk_fill = PatternFill("solid", fgColor="FCE4D6")
    top = Alignment(vertical="top")
    centered = Alignment(horizontal="center", vertical="top")
    wrapped = Alignment(vertical="top", wrap_text=True)
    bold = Font(name="Arial", size=10, bold=True)
    for row in ws.iter_rows(min_row=3):
        for c in row:
            c.font, c.border, c.alignment = _F, _B, top
        for idx in list(range(1, 2)) + list(range(6, 19)):
            row[idx - 1].alignment = centered
        row[3].alignment = wrapped
        row[4].fill = ok_fill if row[4].value == "OK" else chk_fill
        row[4].font = bold
        row[18].alignment = wrapped
    for i, width in enumerate(SUMMARY_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "F3"
    ws.auto_filter.ref = (
        f"A2:{get_column_letter(len(SUMMARY_HEADERS))}{max(ws.max_row, 2)}"
    )
    tmp = path + ".tmp"
    wb.save(tmp)
    os.replace(tmp, path)


def write_consolidated_excel(cons_path, excel_paths):
    """Combines individual voter Excel workbooks into one consolidated workbook."""
    if not cons_path:
        return
    os.makedirs(os.path.dirname(os.path.abspath(cons_path)), exist_ok=True)
    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Consolidated Electors"
    cons_headers = ["Source File", *HEADERS]
    ws_out.append(cons_headers)

    for c in ws_out[1]:
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
    ws_out.row_dimensions[1].height = 32

    from openpyxl import load_workbook

    for xp in excel_paths:
        if not os.path.exists(xp):
            continue
        wb_in = load_workbook(xp, read_only=True)
        ws_in = wb_in.active
        src_name = os.path.basename(xp)
        for row in ws_in.iter_rows(min_row=2, values_only=True):
            if any(v is not None for v in row):
                ws_out.append([src_name, *row])
        wb_in.close()

    ws_out.freeze_panes = "C2"
    ws_out.auto_filter.ref = (
        f"A1:{get_column_letter(len(cons_headers))}{max(ws_out.max_row, 1)}"
    )
    tmp = cons_path + ".tmp"
    wb_out.save(tmp)
    os.replace(tmp, cons_path)


# --------------------------------------------------------------------------
# ONE PDF PROCESSING (WORKER)
# --------------------------------------------------------------------------
def _worker_init():
    os.environ["OMP_THREAD_LIMIT"] = "1"
    try:
        signal.signal(signal.SIGINT, signal.SIG_IGN)
    except Exception:
        pass


def _read_pages(reader, pages, col_x, card_h, body_right, tmp, deadline):
    out = []
    for i in range(0, len(pages), CHUNK_PAGES):
        if time.time() > deadline:
            raise TimeoutError("Per-PDF time limit exceeded during page OCR")
        chunk, items_b, items_e, metas = pages[i : i + CHUNK_PAGES], [], [], []
        for p in chunk:
            img = reader.render(p)
            boxes = find_cards(img, col_x, card_h)
            if not boxes:
                continue
            crops = [img.crop((b[2], b[3], b[4], b[5])) for b in boxes]
            header = img.crop((0, 0, img.width // 2, max(90, int(img.height * 0.06))))
            items_b.append(
                _stack([header] + [_body_strip(c, body_right) for c in crops], 14)
            )
            items_e.append(_stack([_epic_strip(c) for c in crops], 14))
            metas.append((p, boxes))
        if not metas:
            continue
        slots_b = run_canvases(items_b, 6, None, 1, tmp)
        slots_e = run_canvases(items_e, 6, EPIC_WL, 1, tmp)
        for (p, boxes), sb, se in zip(metas, slots_b, slots_e):
            header_text = "\n".join(sb[0])
            m = re.search(
                r"Section\s*No\.?\s*and\s*Name\s*[:\-]?\s*(.+)", header_text, re.I
            )
            if m:
                section_raw = m.group(1).strip()
            elif re.search(r"list\s+of\s+additions", header_text, re.I):
                section_raw = "1 - List of Additions"
            else:
                continue
            cards = []
            for k, b in enumerate(boxes):
                d = parse_body("\n".join(sb[k + 1]))
                d["epic"] = normalize_epic("".join(se[k]))
                d["row"], d["col"] = b[0], b[1]
                cards.append(d)
            out.append(dict(p=p, boxes=boxes, section_raw=section_raw, cards=cards))
    return out


def _crops_for(reader, pages_data, refs):
    crops, by_page = {}, {}
    for pi, ci in refs:
        by_page.setdefault(pi, []).append(ci)
    for pi, cis in by_page.items():
        img = reader.render(pages_data[pi]["p"])
        for ci in cis:
            b = pages_data[pi]["boxes"][ci]
            crops[(pi, ci)] = img.crop((b[2], b[3], b[4], b[5]))
    return crops


def _recheck(reader, pages_data, body_right, tmp, deadline, fast_mode=False):
    passes = [(2, 6)] if fast_mode else [(2, 6), (3, 6)]
    for k, (scale, psm) in enumerate(passes):
        if time.time() > deadline:
            return
        need_b, need_e = [], []
        for pi, pd in enumerate(pages_data):
            for ci, d in enumerate(pd["cards"]):
                hard, soft = card_problems(d)
                if "epic" in hard:
                    need_e.append((pi, ci))
                if [h for h in hard if h != "epic"] or (soft and k == 0):
                    need_b.append((pi, ci))
        if not need_b and not need_e:
            return
        crops = _crops_for(reader, pages_data, set(need_b) | set(need_e))
        if need_b:
            new = ocr_cards([crops[r] for r in need_b], scale, psm, "body", body_right, tmp)
            for r, nb in zip(need_b, new):
                d = pages_data[r[0]]["cards"][r[1]]
                pages_data[r[0]]["cards"][r[1]] = merge_reading(
                    d, nb, ("name", "rel", "house", "age", "gender")
                )
        if need_e:
            new = ocr_cards([crops[r] for r in need_e], scale, 6, "epic", body_right, tmp)
            for r, ne in zip(need_e, new):
                if EPIC_RE.fullmatch(ne):
                    pages_data[r[0]]["cards"][r[1]]["epic"] = ne


def _epic_votes(reader, pages_data, refs, body_right, tmp):
    votes = {r: Counter() for r in refs}
    if not refs:
        return votes
    crops = _crops_for(reader, pages_data, refs)
    ordered = list(refs)
    for scale, psm in ((2, 6), (3, 6)):
        try:
            res = ocr_cards([crops[r] for r in ordered], scale, psm, "epic", body_right, tmp)
        except Exception:
            continue
        for r, e in zip(ordered, res):
            if EPIC_RE.fullmatch(e):
                votes[r][e] += 1
    return votes


def _make_epics_unique(reader, pages_data, body_right, tmp):
    cards = lambda: [
        ((pi, ci), d) for pi, pd in enumerate(pages_data) for ci, d in enumerate(pd["cards"])
    ]
    by_epic = {}
    for ref, d in cards():
        by_epic.setdefault(d["epic"], []).append(ref)
    dup_refs = [r for e, rs in by_epic.items() if e and len(rs) > 1 for r in rs]
    used = set(by_epic)
    if dup_refs:
        votes = _epic_votes(reader, pages_data, dup_refs, body_right, tmp)
        for ref in dup_refs:
            d = pages_data[ref[0]]["cards"][ref[1]]
            if votes[ref]:
                best, _n = votes[ref].most_common(1)[0]
                if best != d["epic"] and best not in used:
                    d["epic"] = best
                    used.add(best)


def convert_pdf(job):
    t0 = time.time()
    pdf, xlsx = job["pdf"], job["xlsx"]
    test_pages = job.get("test_pages")
    render_width = job.get("render_width", DEFAULT_RENDER_WIDTH)
    pdf_timeout = job.get("pdf_timeout", DEFAULT_PDF_TIMEOUT)
    fast_mode = job.get("fast_mode", False)
    deadline = t0 + pdf_timeout

    col_x, card_h, body_right = geom_for_width(render_width)
    errors, major = [], []
    reader, tmp = None, tempfile.mkdtemp(prefix="roll_")
    try:
        reader = PageReader(pdf, render_width)
        total = reader.count()
        if total < 3:
            raise ValueError(f"PDF has only {total} page(s)")
        page1_img = reader.render(1)
        page1 = parse_page1(page1_img)
        sections = page1.pop("_sections", {})
        last_img = reader.render(total)
        declared = declared_counts(page1_img, lambda: last_img)
        official = extract_official_summary(last_img)
        if official is None:
            errors.append(
                "Could not reliably extract/reconcile Mother Roll, Included, Deleted and Net Electors from last-page summary"
            )

        pages = list(range(2, total))
        if test_pages:
            a, _, b = test_pages.partition("-")
            pages = list(range(max(2, int(a)), min(int(b or a), total - 1) + 1))

        try:
            pages_data = _read_pages(reader, pages, col_x, card_h, body_right, tmp, deadline)
            _recheck(reader, pages_data, body_right, tmp, deadline, fast_mode=fast_mode)
            _make_epics_unique(reader, pages_data, body_right, tmp)
        except TimeoutError as e:
            msg = f"PDF time cap ({pdf_timeout}s) reached; partial pages kept ({e})"
            errors.append(msg)
            major.append(msg)
            pages_data = []
        except Exception as e:
            msg = f"PDF not entirely read ({type(e).__name__}: {e})"
            errors.append(msg)
            major.append(msg)
            pages_data = []

        records, serial = [], 0
        for pd in pages_data:
            m = re.match(r"\s*(\d+)\s*-", pd["section_raw"])
            section = sections.get(int(m.group(1))) if m else None
            if not section:
                section = re.sub(r"\s+", " ", pd["section_raw"])
                errors.append(f"Page {pd['p']}: section name not found on page 1")
            for d in sorted(pd["cards"], key=lambda x: (x["row"], x["col"])):
                serial += 1
                d["serial"], d["section"], d["page"] = serial, section, pd["p"]
                records.append(d)

        notes = build_notes(
            records, page1, declared, errors, len(pages_data), test_pages is None
        )
        os.makedirs(os.path.dirname(xlsx), exist_ok=True)
        write_voter_excel(xlsx, page1, records)
        male = sum(r["gender"] == "Male" for r in records)
        female = sum(r["gender"] == "Female" for r in records)
        third = sum(r["gender"] == "Third Gender" for r in records)
        vals = (
            (
                declared["total"],
                declared["male"],
                declared["female"],
                declared["third"],
            )
            if declared
            else (len(records), male, female, third)
        )
    except Exception as e:
        notes = [
            f"CORRUPT/UNREADABLE PDF: {e}"
            if isinstance(e, ValueError)
            else f"CORRUPT/UNREADABLE PDF: {type(e).__name__}: {e}"
        ]
        major = [notes[0]]
        vals = (None, None, None, None)
        try:
            if os.path.exists(xlsx):
                os.remove(xlsx)
        except Exception:
            pass
    finally:
        if reader:
            reader.close()
        shutil.rmtree(tmp, ignore_errors=True)

    row = dict(
        district=job["district"],
        ac=job["ac"],
        pdf=os.path.basename(pdf),
        status="CHECK" if notes else "OK",
        total=(official["net"][3] if official else vals[0]),
        male=(official["net"][0] if official else vals[1]),
        female=(official["net"][1] if official else vals[2]),
        third=(official["net"][2] if official else vals[3]),
        official=official,
        note="; ".join(notes),
    )
    return dict(rel=job["rel"], xlsx=xlsx, row=row, major=major, seconds=time.time() - t0)


# --------------------------------------------------------------------------
# MAIN
# --------------------------------------------------------------------------
def find_input(arg):
    here = os.path.dirname(os.path.abspath(__file__))
    cand = [arg] if arg else []
    cand += [
        INPUT_FOLDER,
        os.path.join(os.getcwd(), INPUT_FOLDER),
        os.path.join(here, INPUT_FOLDER),
    ]
    for c in cand:
        if c and os.path.isdir(c):
            return os.path.abspath(c)
    sys.exit(
        f'Input folder not found. Put "{INPUT_FOLDER}" next to this script, or pass its path.'
    )


def _load_json_dict(path):
    try:
        return json.load(open(path, encoding="utf-8"))
    except Exception:
        try:
            text = open(path, encoding="utf-8", errors="replace").read()
            i = text.rfind('}, "')
            if i > 0:
                return json.loads(text[: i + 1] + "}")
        except Exception:
            pass
    return {}


def load_cache(out_root):
    cache = {}
    p = os.path.join(out_root, CACHE_JSON)
    if os.path.exists(p):
        cache.update(_load_json_dict(p))
    j = os.path.join(out_root, CACHE_JOURNAL)
    if os.path.exists(j):
        for line in open(j, encoding="utf-8", errors="replace"):
            try:
                d = json.loads(line)
                cache[d["rel"]] = d["row"]
            except Exception:
                continue
    return cache


def progress_line(done, total, t_run, window, base=0, grand=None):
    el = time.time() - t_run
    if len(window) >= 10 and window[-1] - window[0] >= 120:
        rate = (len(window) - 1) / (window[-1] - window[0])
    else:
        rate = done / max(1e-6, el) if done else 0
    overall = (
        f"overall {base + done}/{grand} ({100.0 * (base + done) / grand:.1f}%)"
        if grand
        else ""
    )
    if rate <= 0:
        return f"PROGRESS {overall} | elapsed {fmt_dur(el)} | ETA calculating ..."
    eta = (total - done) / rate
    fin = datetime.now() + timedelta(seconds=eta)
    return (
        f"PROGRESS {overall} | this run {done}/{total} | elapsed {fmt_dur(el)} | "
        f"speed {3600 * rate:.0f} PDFs/hour | ETA {fmt_dur(eta)} | expected finish {fin.strftime('%Y-%m-%d %H:%M')}"
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input", nargs="?", default=None)
    ap.add_argument("--output", default=None)
    ap.add_argument("--consolidated", default=None, help="optional path for combined .xlsx")
    ap.add_argument("--max-hours", type=float, default=DEFAULT_MAX_HOURS, help="wall-clock time cap in hours (e.g., 7.5)")
    ap.add_argument("--pdf-timeout", type=int, default=DEFAULT_PDF_TIMEOUT, help="max seconds per PDF")
    ap.add_argument("--render-width", type=int, default=DEFAULT_RENDER_WIDTH, help="page render width in px")
    ap.add_argument("--fast", action="store_true", help="single recheck pass for faster completion")
    ap.add_argument("--overwrite", action="store_true", help="redo PDFs that already have an Excel")
    ap.add_argument("--only", default=None, help="only PDFs whose path contains this text")
    ap.add_argument("--redo-check", action="store_true", help="also redo PDFs whose earlier status was CHECK")
    ap.add_argument("--workers", type=int, default=WORKERS, help="parallel worker count")
    ap.add_argument("--test-pages", default=None, help="only these page numbers, e.g. 3-5")
    ap.add_argument("--limit", type=int, default=None, help="optional limit on number of PDFs")
    args = ap.parse_args()

    inp = find_input(args.input)
    out_root = (
        os.path.abspath(args.output)
        if args.output
        else os.path.join(os.path.dirname(inp), OUTPUT_FOLDER)
    )
    os.makedirs(out_root, exist_ok=True)
    try:
        pytesseract.get_tesseract_version()
    except Exception:
        sys.exit("Tesseract OCR is not installed / not on PATH.")

    pdfs = []
    for root, _dirs, files in os.walk(inp):
        for f in files:
            if f.lower().endswith(".pdf"):
                full = os.path.join(root, f)
                if not args.only or args.only.lower() in full.lower():
                    pdfs.append(full)
    pdfs.sort(key=lambda p: natural_key(os.path.relpath(p, inp)))
    if not pdfs:
        sys.exit(f"No PDF files found under {inp}")

    if args.limit is not None:
        if args.limit < 1:
            sys.exit("--limit must be at least 1")
        pdfs = pdfs[: args.limit]

    cache = load_cache(out_root)
    jobs, excel_paths, rows_done = [], [], 0
    for pdf in pdfs:
        rel = os.path.relpath(pdf, inp)
        parts = rel.split(os.sep)
        xlsx = os.path.join(out_root, os.path.splitext(rel)[0] + ".xlsx")
        excel_paths.append(xlsx)
        has_new_summary = rel in cache and isinstance(cache[rel].get("official"), dict)
        if (
            os.path.exists(xlsx)
            and rel in cache
            and has_new_summary
            and not args.overwrite
            and not (args.redo_check and cache[rel].get("status") == "CHECK")
        ):
            rows_done += 1
            continue
        jobs.append(
            dict(
                pdf=pdf,
                rel=rel,
                xlsx=xlsx,
                test_pages=args.test_pages,
                render_width=args.render_width,
                pdf_timeout=args.pdf_timeout,
                fast_mode=args.fast,
                district=parts[0] if len(parts) > 1 else "",
                ac=parts[1] if len(parts) > 2 else "",
            )
        )

    summary_path = os.path.join(out_root, SUMMARY_NAME)

    def write_all_summary():
        rows = [
            cache[os.path.relpath(p, inp)]
            for p in pdfs
            if os.path.relpath(p, inp) in cache
        ]
        if rows:
            write_summary(summary_path, rows)
        return len(rows)

    session = Session(out_root)
    print(
        f"Input      : {inp}\nOutput     : {out_root}\n"
        f"PDFs       : {len(pdfs)}  (already done: {rows_done}, to convert: {len(jobs)})\n"
        f"Workers    : {args.workers} | Time cap : {args.max_hours:.2f}h | Width : {args.render_width}px"
    )

    if not jobs:
        n = write_all_summary()
        if args.consolidated:
            write_consolidated_excel(args.consolidated, excel_paths)
        print(f"Nothing to convert. Summary refreshed ({n} PDFs).")
        return

    session.begin(len(jobs), len(pdfs), args.max_hours)
    t_run = time.time()
    max_sec = max(60.0, args.max_hours * 3600.0)
    done_now, interrupted, timed_out = 0, False, False
    inflight, window = {}, deque(maxlen=60)
    journal = open(os.path.join(out_root, CACHE_JOURNAL), "a", encoding="utf-8")
    pool = ProcessPoolExecutor(max_workers=args.workers, initializer=_worker_init)
    queue = list(jobs)
    n_total = len(jobs)

    def submit_more():
        if time.time() - t_run >= max_sec:
            return
        while queue and len(inflight) < args.workers * 2:
            j = queue.pop(0)
            inflight[pool.submit(convert_pdf, j)] = j

    try:
        submit_more()
        last_summary = last_status = time.time()
        while inflight:
            if time.time() - t_run >= max_sec:
                timed_out = True
                queue.clear()
                print(
                    f"\nReached {args.max_hours:.2f}h time budget. Finishing active tasks & saving..."
                )
                break

            done, _ = wait(list(inflight), timeout=5, return_when=FIRST_COMPLETED)
            session.heartbeat(
                [j["rel"] for f, j in inflight.items() if f.running()], done_now
            )
            for fut in done:
                j = inflight.pop(fut)
                try:
                    res = fut.result()
                except Exception as e:
                    row = dict(
                        district=j["district"],
                        ac=j["ac"],
                        pdf=os.path.basename(j["pdf"]),
                        status="CHECK",
                        total=None,
                        male=None,
                        female=None,
                        third=None,
                        official=None,
                        note=f"CORRUPT/UNREADABLE PDF: worker failed ({type(e).__name__}: {e})",
                    )
                    res = dict(rel=j["rel"], row=row, major=[row["note"]], seconds=0)
                for m in res["major"]:
                    log_event(out_root, f"ERROR in '{res['rel']}': {m}")
                cache[res["rel"]] = res["row"]
                journal.write(json.dumps(dict(rel=res["rel"], row=res["row"])) + "\n")
                journal.flush()
                done_now += 1
                window.append(time.time())
                r = res["row"]
                print(
                    f"[{done_now}/{n_total}] {res['rel']}  -> {r['status']}  ({res['seconds']:.0f}s)"
                    + (f"\n      {r['note'][:300]}" if r["note"] else "")
                )
                print(
                    "   "
                    + progress_line(
                        done_now, n_total, t_run, window, rows_done, len(pdfs)
                    )
                )
                last_status = time.time()
            submit_more()
            if time.time() - last_status > 60:
                print(
                    "   "
                    + progress_line(
                        done_now, n_total, t_run, window, rows_done, len(pdfs)
                    )
                )
                last_status = time.time()
            if time.time() - last_summary > 600:
                write_all_summary()
                last_summary = time.time()
    except KeyboardInterrupt:
        try:
            signal.signal(signal.SIGINT, signal.SIG_IGN)
        except Exception:
            pass
        interrupted = True
        print("\nStopping ... (finished PDFs kept; unfinished will resume next time)")
        running = [j["rel"] for f, j in inflight.items() if f.running()] or [
            j["rel"] for j in inflight.values()
        ]
        session.interrupted(running, done_now, rows_done + done_now, len(pdfs))
    finally:
        try:
            pool.shutdown(wait=not interrupted, cancel_futures=True)
            if interrupted:
                for p in list(getattr(pool, "_processes", {}).values()):
                    try:
                        p.terminate()
                    except Exception:
                        pass
        except Exception:
            pass
        journal.close()
        n = write_all_summary()
        if args.consolidated:
            write_consolidated_excel(args.consolidated, excel_paths)
            print(f"Consolidated: {args.consolidated}")
        print(f"\nSummary : {summary_path}  ({n} PDFs)")

    if interrupted:
        sys.exit(130)

    if timed_out:
        session.time_limit_reached(
            [], done_now, rows_done + done_now, len(pdfs), time.time() - t_run
        )
        return

    all_done = all(os.path.relpath(p, inp) in cache for p in pdfs)
    if all_done and not args.only:
        print("\n" + session.completed())
    else:
        session.paused_without_finishing()
        log_event(
            out_root,
            f"Run ended: {done_now} PDF(s) converted in this run "
            f"({fmt_dur(time.time() - t_run)}). Some PDFs still pending.",
        )


if __name__ == "__main__":
    main()
