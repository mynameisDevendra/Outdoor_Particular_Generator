import base64
import datetime
import hashlib
import hmac
import importlib.util
import inspect
import io
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from PIL import Image, ImageFilter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, landscape
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas

try:
    from reportlab.graphics.barcode import qr as rl_qr
    from reportlab.graphics.shapes import Drawing as RLDrawing
    from reportlab.graphics import renderPDF as rl_renderPDF
    HAS_RL_QR = True
except ImportError:
    rl_qr = None
    RLDrawing = None
    rl_renderPDF = None
    HAS_RL_QR = False

try:
    import pypdf as _pypdf
    HAS_PYPDF = True
except ImportError:
    _pypdf = None
    HAS_PYPDF = False

try:
    import pypdfium2 as pdfium
    HAS_PYPDFIUM2 = True
except ImportError:
    pdfium = None
    HAS_PYPDFIUM2 = False

try:
    import numpy as np
    HAS_NUMPY = True
except ImportError:
    np = None
    HAS_NUMPY = False

try:
    import requests as _requests
    HAS_REQUESTS = True
except ImportError:
    _requests = None
    HAS_REQUESTS = False

# Lazy-load heavy CAD modules on first DXF/DWG export to speed up cold boot & page refreshes
ezdxf = None
TextEntityAlignment = None
odafc = None
ezdwg = None
HAS_EZDXF = importlib.util.find_spec("ezdxf") is not None
HAS_EZDWG = importlib.util.find_spec("ezdwg") is not None


def _ensure_ezdxf_loaded() -> bool:
    global ezdxf, TextEntityAlignment, odafc, HAS_EZDXF
    if ezdxf is not None:
        return True
    if not HAS_EZDXF:
        return False
    try:
        import ezdxf as _ezdxf_mod
        from ezdxf.enums import TextEntityAlignment as _tea
        from ezdxf.addons import odafc as _odafc
        ezdxf = _ezdxf_mod
        TextEntityAlignment = _tea
        odafc = _odafc
        return True
    except ImportError:
        HAS_EZDXF = False
        return False


def _ensure_ezdwg_loaded() -> bool:
    global ezdwg, HAS_EZDWG
    if ezdwg is not None:
        return True
    if not HAS_EZDWG:
        return False
    try:
        import ezdwg as _ezdwg_mod
        ezdwg = _ezdwg_mod
        return True
    except ImportError:
        HAS_EZDWG = False
        return False

# ---------------------------------------------------------------------------
# Configuration & Constants
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="CTR Studio — Signaling Termination Workbench",
    page_icon="▣",
    layout="wide",
    initial_sidebar_state="collapsed",
)

PAGE_WIDTH, PAGE_HEIGHT = landscape(A3)  # ~1190.55 x 841.89 pt (420 x 297 mm)
PT_TO_MM = 25.4 / 72.0
MARGIN = 22.0
ALT_COL_W = 88.0
FOOTER_H = 74.0
SPECIAL_KEYWORDS = {"SPARE", "SP", "NI"}
BLANK_KEYWORDS = {"BLANK", "EMPTY", "GAP", "@SP"}
BUILTIN_PIN_SYMBOL = "PINS"
BUILTIN_SPLIT_LINK_SYMBOL = "SPLIT_LINK"
BUILTIN_SYMBOLS = {BUILTIN_PIN_SYMBOL, BUILTIN_SPLIT_LINK_SYMBOL}
IGNORED_EXCEL_SHEETS = {"INSTRUCTIONS", "README", "GUIDE", "HELP", "_SYMBOLS", "SYMBOLLIST"}

# Permanent symbol library folder (matches GitHub Symbol_Library/ next to app.py)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SYMBOLS_DIR = os.path.join(BASE_DIR, "Symbol_Library")
ALLOWED_SYMBOL_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

TERMINAL_COLUMNS = ["RowID", "Start", "End", "Function", "GroupHeader", "TopCable", "Looped", "CableDetail", "Symbol"]
ALT_COLUMNS = ["AltNo", "Date", "Particulars", "Sign"]

META_KEYS = {
    "HEADING",
    "RAILWAY",
    "DIVISION",
    "STATION",
    "LOCATION",
    "TITLE",
    "SIP_REF",
    "SIP",
    "DRG_NO",
    "DRG_SUB",
    "SHEET",
    "PREPARED_BY",
    "DRAWN_BY",
    "CHECKED_1",
    "CHECKED_2",
    "APPROVED_BY",
    "PINS_PER_ROW",
}

DEFAULT_META = {
    "HEADING": "CTR-3 CONT....",
    "RAILWAY": "E.Co.R.",
    "DIVISION": "DIV-KUR",
    "STATION": "MERAMANDALI",
    "LOCATION": "RELAY ROOM CTR-3",
    "TITLE": "CABLE LAYOUT & TERMINATION DETAILS",
    "SIP_REF": "TO SUIT SIP No. SIP.ECOR.KUR.MRDL.01 & PCSTE's REFERENCE No.21423",
    "DRG_NO": "OD.ECOR.KUR.MRDL.01",
    "DRG_SUB": "OD",
    "SHEET": "005",
    "PREPARED_BY": "THAKUR ENTERPRISES",
    "DRAWN_BY": "",
    "CHECKED_1": "SSE/S/C/HND",
    "CHECKED_2": "ASTE/C/BBS",
    "APPROVED_BY": "DY.CSTE/C/BBS",
    "PINS_PER_ROW": "36",
    "FILENAME": "Sheet_005_CTR3",
}


# ---------------------------------------------------------------------------
# Lightweight Content-Hashed Artifact Cache (Saves RAM/CPU & Keeps Exports Fresh)
# ---------------------------------------------------------------------------
def _sheets_fingerprint(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    alterations: Optional[List[Dict[str, str]]] = None,
    extra_parts: Optional[Tuple] = None,
) -> str:
    h = hashlib.sha256()
    for meta, df in sheets:
        h.update(repr(sorted((str(k), str(v)) for k, v in (meta or {}).items())).encode("utf-8"))
        if df is not None and not df.empty:
            h.update(df.to_csv(index=False).encode("utf-8"))
        else:
            h.update(b"<EMPTY_DF>")
    for alt in (alterations or []):
        h.update(repr(sorted((str(k), str(v)) for k, v in alt.items())).encode("utf-8"))
    if extra_parts is not None:
        h.update(repr(extra_parts).encode("utf-8"))
    return h.hexdigest()


def _symbols_fingerprint(symbol_library: Dict[str, Image.Image]) -> Tuple:
    items = []
    for k in sorted(symbol_library.keys()):
        img = symbol_library[k]
        # Fast fingerprint without copying full pixel buffer on every rerun
        items.append((k, img.size, img.mode, id(img)))
    return tuple(items)


def _get_cached_artifact(slot: str, key: str, builder_fn):
    """Store only the latest generated bytes per slot in session_state to stay lean on RAM."""
    cache = st.session_state.setdefault("_artifact_cache", {})
    entry = cache.get(slot)
    if entry is not None and entry[0] == key:
        return entry[1]
    val = builder_fn()
    cache[slot] = (key, val)
    return val


# ---------------------------------------------------------------------------
# Data Normalization & Sanitization (Keeps Live Editing Crash-Free)
# ---------------------------------------------------------------------------
def _clean_str(val) -> str:
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    return str(val).strip()


def normalize_editor_df(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure consistent column order and clean dtypes for st.data_editor."""
    if df is None or df.empty:
        return pd.DataFrame(
            {
                "RowID": pd.Series(dtype="object"),
                "Start": pd.Series(dtype="Int64"),
                "End": pd.Series(dtype="Int64"),
                "Function": pd.Series(dtype="object"),
                "GroupHeader": pd.Series(dtype="object"),
                "TopCable": pd.Series(dtype="object"),
                "Looped": pd.Series(dtype="bool"),
                "CableDetail": pd.Series(dtype="object"),
                "Symbol": pd.Series(dtype="object"),
            }
        )

    out = df.copy()
    for col in TERMINAL_COLUMNS:
        if col not in out.columns:
            out[col] = False if col == "Looped" else (pd.NA if col in ("Start", "End") else "")
    out = out[TERMINAL_COLUMNS].reset_index(drop=True)

    for txt_col in ("RowID", "Function", "GroupHeader", "TopCable", "CableDetail"):
        out[txt_col] = out[txt_col].apply(_clean_str)
    # Normalize Symbol to uppercase string so SelectboxColumn always matches cleanly
    out["Symbol"] = out["Symbol"].apply(lambda v: _clean_str(v).upper())

    out["Start"] = pd.to_numeric(out["Start"], errors="coerce").astype("Int64")
    out["End"] = pd.to_numeric(out["End"], errors="coerce").astype("Int64")
    out["Looped"] = out["Looped"].apply(_is_truthy_checkbox)
    return out


def _is_blank_row_id(row_id: str) -> bool:
    """Return True if RowID denotes an unlabeled completely blank row (e.g. BLANK, BLANK_1, @SP)."""
    clean = str(row_id or "").strip().upper()
    if not clean:
        return False
    return re.fullmatch(r"(?:BLANK|EMPTY|GAP|@SP)(?:[_\-\s]*\d+)?", clean) is not None


def _is_blank_entry(row_id: str, start_val, end_val, func_text: str, sym_val: str) -> bool:
    """Return True if an entry represents an intentional blank row or blank terminal gap."""
    f_up = str(func_text or "").strip().upper()
    s_up = str(sym_val or "").strip().upper()
    if f_up in BLANK_KEYWORDS or s_up in BLANK_KEYWORDS:
        return True
    start_missing = False
    if start_val is None:
        start_missing = True
    else:
        try:
            start_missing = pd.isna(start_val) or int(start_val) <= 0
        except Exception:
            start_missing = True
    if start_missing and _is_blank_row_id(row_id):
        return True
    return False


def _next_blank_row_id(existing_ids: List[str]) -> str:
    used = {str(x).strip().upper() for x in existing_ids if str(x).strip()}
    n = 1
    while f"BLANK_{n}" in used:
        n += 1
    return f"BLANK_{n}"


def sanitize_for_render(df: pd.DataFrame) -> pd.DataFrame:
    """Produce a render-safe copy of edited terminal data (supports blank rows & blank terminal gaps).

    If a newly added rack row (e.g. Row H / Row J) has blank Start/End placeholder rows in the
    editable Excel sheet and no explicit pins entered yet, renders it in PDF/DXF as bare numbered
    pins (1..N, Symbol='PINS') at its exact vertical position so the new row is immediately visible.
    """
    norm = normalize_editor_df(df)

    # Detect non-blank rack rows whose entries currently all have blank Start/End (e.g. newly added 30-row slots)
    rid_has_explicit_pin = set()
    rid_has_blank_marker = set()
    rid_empty_slot_counts: Dict[str, int] = {}
    for _, r0 in norm.iterrows():
        rid0 = str(r0["RowID"] or "").strip()
        if not rid0 or _is_blank_row_id(rid0):
            continue
        fn0 = str(r0["Function"] or "").strip().upper()
        sym0 = str(r0["Symbol"] or "").strip().upper()
        if pd.notna(r0["Start"]):
            rid_has_explicit_pin.add(rid0)
        elif fn0 in BLANK_KEYWORDS or sym0 in BLANK_KEYWORDS:
            rid_has_blank_marker.add(rid0)
        else:
            rid_empty_slot_counts[rid0] = rid_empty_slot_counts.get(rid0, 0) + 1

    unallotted_new_rows = {
        rid0: min(36, max(1, cnt0))
        for rid0, cnt0 in rid_empty_slot_counts.items()
        if rid0 not in rid_has_explicit_pin and rid0 not in rid_has_blank_marker
    }
    emitted_unallotted = set()

    records = []
    last_row_id = ""
    used_blank_ids: List[str] = []
    for _, r in norm.iterrows():
        raw_rid = r["RowID"]
        fn_str = r["Function"]
        sym_str = r["Symbol"].upper()
        is_start_na = pd.isna(r["Start"])

        # Blank whole row with empty RowID (e.g., Function='BLANK' and blank Start) gets its own BLANK_n row
        if not raw_rid and is_start_na and (fn_str.strip().upper() in BLANK_KEYWORDS or sym_str in BLANK_KEYWORDS):
            row_id = _next_blank_row_id(used_blank_ids)
            used_blank_ids.append(row_id)
        else:
            row_id = raw_rid or last_row_id

        if not row_id and is_start_na and not fn_str and not sym_str:
            continue
        if raw_rid and not _is_blank_row_id(raw_rid):
            last_row_id = raw_rid
        elif not last_row_id and not _is_blank_row_id(row_id):
            last_row_id = row_id

        is_blank = _is_blank_entry(row_id, r["Start"], r["End"], fn_str, sym_str)
        if is_start_na:
            if is_blank:
                if _is_blank_row_id(row_id):
                    used_blank_ids.append(row_id)
                records.append(
                    {
                        "RowID": row_id,
                        "Start": 0,
                        "End": 0,
                        "Function": "BLANK",
                        "GroupHeader": "",
                        "TopCable": "",
                        "Looped": False,
                        "CableDetail": "",
                        "Symbol": "",
                    }
                )
            elif row_id in unallotted_new_rows and row_id not in emitted_unallotted:
                emitted_unallotted.add(row_id)
                records.append(
                    {
                        "RowID": row_id,
                        "Start": 1,
                        "End": unallotted_new_rows[row_id],
                        "Function": "",
                        "GroupHeader": "",
                        "TopCable": "",
                        "Looped": False,
                        "CableDetail": "",
                        "Symbol": BUILTIN_PIN_SYMBOL,
                    }
                )
            continue

        s = int(r["Start"])
        e = int(r["End"]) if pd.notna(r["End"]) else s
        if is_blank:
            records.append(
                {
                    "RowID": row_id,
                    "Start": s,
                    "End": e,
                    "Function": "BLANK",
                    "GroupHeader": "",
                    "TopCable": "",
                    "Looped": False,
                    "CableDetail": "",
                    "Symbol": "",
                }
            )
            continue

        records.append(
            {
                "RowID": row_id,
                "Start": s,
                "End": e,
                "Function": fn_str.replace("\\n", "\n"),
                "GroupHeader": r["GroupHeader"].replace("\\n", "\n"),
                "TopCable": r["TopCable"].replace("\\n", "\n"),
                "Looped": bool(r["Looped"]),
                "CableDetail": r["CableDetail"],
                "Symbol": sym_str,
            }
        )
    return pd.DataFrame(records, columns=TERMINAL_COLUMNS)


def normalize_alterations_df(alts) -> pd.DataFrame:
    """Ensure clean string columns for the Alterations table."""
    if isinstance(alts, pd.DataFrame):
        df = alts.copy()
    else:
        df = pd.DataFrame(alts or [], columns=ALT_COLUMNS)
    for col in ALT_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df = df[ALT_COLUMNS].reset_index(drop=True)
    for col in ALT_COLUMNS:
        df[col] = df[col].apply(_clean_str)
    return df


def extract_clean_alterations(alts_df: pd.DataFrame) -> List[Dict[str, str]]:
    """Return non-empty alteration dictionaries for rendering."""
    clean_df = normalize_alterations_df(alts_df)
    records = []
    for _, r in clean_df.iterrows():
        rec = {col: r[col] for col in ALT_COLUMNS}
        if any(rec.values()):
            records.append(rec)
    return records


# ---------------------------------------------------------------------------
# Permanent Symbol Library Loader (Strictly GitHub Symbol_Library/ + Uploads)
# ---------------------------------------------------------------------------


def _dir_has_symbol_files(folder_path: str) -> bool:
    """Return True if folder_path (or a subfolder) contains at least one supported symbol asset."""
    valid_exts = ALLOWED_SYMBOL_EXTS | {".dxf"}
    for _, dirnames, filenames in os.walk(folder_path):
        dirnames[:] = [d for d in dirnames if not d.startswith(".")]
        for fname in filenames:
            if fname.startswith("."):
                continue
            if os.path.splitext(fname)[1].lower() in valid_exts:
                return True
    return False


def find_permanent_symbols_dirs(preferred_dir: str = SYMBOLS_DIR) -> List[str]:
    """Locate permanent symbol folders across Windows & case-sensitive Linux cloud hosts.

    Supports `Symbol_Library`, `symbol_library`, `symbols`, `Symbols`, `Symbol`, `symbol_lib`,
    or any top-level folder matching common symbol-library names. Prioritizes folders that
    actually contain symbol assets so an empty `symbols/` folder never shadows `Symbol_Library/`.
    """
    candidates: List[str] = []
    seen_real = set()

    def _add_candidate(path: str):
        if not path or not os.path.isdir(path):
            return
        real = os.path.realpath(path)
        if real in seen_real:
            return
        seen_real.add(real)
        candidates.append(path)

    _add_candidate(preferred_dir)

    known_norm_names = {
        "symbollibrary",
        "symbolslibrary",
        "symbols",
        "symbol",
        "symbollib",
        "symbolslib",
    }
    search_roots = []
    for root in (BASE_DIR, os.getcwd()):
        if root and root not in search_roots and os.path.isdir(root):
            search_roots.append(root)

    for root in search_roots:
        try:
            for entry in sorted(os.listdir(root)):
                if entry.startswith("."):
                    continue
                norm = re.sub(r"[^a-z0-9]", "", entry.lower())
                if norm in known_norm_names or "symbol" in entry.lower():
                    _add_candidate(os.path.join(root, entry))
        except OSError:
            continue

    non_empty = [d for d in candidates if _dir_has_symbol_files(d)]
    return non_empty if non_empty else candidates


def find_permanent_symbols_dir(preferred_dir: str = SYMBOLS_DIR) -> Optional[str]:
    """Return the primary permanent symbol folder (preferring populated folders like Symbol_Library)."""
    dirs = find_permanent_symbols_dirs(preferred_dir)
    return dirs[0] if dirs else None


def _symbols_dir_signature(symbols_dir: str) -> Tuple:
    if not symbols_dir or not os.path.isdir(symbols_dir):
        return ()
    sig = []
    for dirpath, dirnames, filenames in os.walk(symbols_dir):
        dirnames[:] = sorted(d for d in dirnames if not d.startswith("."))
        for fname in sorted(filenames):
            if fname.startswith("."):
                continue
            full_path = os.path.join(dirpath, fname)
            if os.path.isfile(full_path):
                st_info = os.stat(full_path)
                rel = os.path.relpath(full_path, symbols_dir)
                sig.append((rel, st_info.st_size, st_info.st_mtime_ns))
    return tuple(sig)


def _trim_symbol_image(img: Image.Image, pad_px: int = 2) -> Image.Image:
    """Auto-crop blank transparent or white outer margins so symbols fill their CTR slot cleanly."""
    rgba = img.convert("RGBA")
    w, h = rgba.size
    if w <= 4 or h <= 4:
        return rgba

    # 1. First trim fully transparent outer border
    alpha = rgba.getchannel("A")
    alpha_bbox = alpha.getbbox()
    if alpha_bbox is None:
        return rgba

    # 2. Also detect non-white ink pixels so white-background PNGs are cropped tightly too
    #    (vectorized NumPy fast path — 20-50x faster than Python pixel loops)
    x0, y0, x1, y1 = alpha_bbox
    if HAS_NUMPY:
        sub_arr = np.asarray(rgba.crop(alpha_bbox))
        ink_bool = (sub_arr[:, :, 3] >= 16) & (
            (sub_arr[:, :, 0] < 244) | (sub_arr[:, :, 1] < 244) | (sub_arr[:, :, 2] < 244)
        )
        ys, xs = np.nonzero(ink_bool)
        if ys.size == 0:
            crop_box = alpha_bbox
        else:
            crop_box = (
                max(0, x0 + int(xs.min()) - pad_px),
                max(0, y0 + int(ys.min()) - pad_px),
                min(w, x0 + int(xs.max()) + 1 + pad_px),
                min(h, y0 + int(ys.max()) + 1 + pad_px),
            )
        return rgba.crop(crop_box)

    px = rgba.load()
    min_x, min_y = x1, y1
    max_x, max_y = x0 - 1, y0 - 1
    for y in range(y0, y1):
        for x in range(x0, x1):
            r, g, b, a = px[x, y]
            if a >= 16 and (r < 244 or g < 244 or b < 244):
                if x < min_x:
                    min_x = x
                if x > max_x:
                    max_x = x
                if y < min_y:
                    min_y = y
                if y > max_y:
                    max_y = y

    if max_x < min_x or max_y < min_y:
        crop_box = alpha_bbox
    else:
        crop_box = (
            max(0, min_x - pad_px),
            max(0, min_y - pad_px),
            min(w, max_x + 1 + pad_px),
            min(h, max_y + 1 + pad_px),
        )
    return rgba.crop(crop_box)


@st.cache_resource(show_spinner=False)
def _load_permanent_symbols_cached(resolved_dirs_tuple: Tuple[str, ...], dir_sig: Tuple) -> Dict[str, Image.Image]:
    loaded: Dict[str, Image.Image] = {}
    for dpath in reversed(resolved_dirs_tuple):
        for dirpath, dirnames, filenames in os.walk(dpath):
            dirnames[:] = sorted(d for d in dirnames if not d.startswith("."))
            for fname in sorted(filenames):
                stem, ext = os.path.splitext(fname)
                if ext.lower() not in ALLOWED_SYMBOL_EXTS or fname.startswith("."):
                    continue
                full_path = os.path.join(dirpath, fname)
                if not os.path.isfile(full_path):
                    continue
                try:
                    with Image.open(full_path) as img:
                        loaded[stem.strip().upper()] = _trim_symbol_image(img)
                except Exception:
                    continue
    return dict(sorted(loaded.items()))


def load_permanent_symbols(symbols_dir: Optional[str] = None) -> Dict[str, Image.Image]:
    """Load all PNG/JPG/WEBP/BMP symbols from Symbol_Library (or any symbols folder) shared across sessions."""
    if symbols_dir:
        resolved_dirs = [symbols_dir] if os.path.isdir(symbols_dir) else []
    else:
        resolved_dirs = find_permanent_symbols_dirs(SYMBOLS_DIR)
    if not resolved_dirs:
        return {}
    dir_sig = tuple((d, _symbols_dir_signature(d)) for d in resolved_dirs)
    return _load_permanent_symbols_cached(tuple(resolved_dirs), dir_sig)


def load_permanent_dxf_symbols(symbols_dir: Optional[str] = None) -> Dict[str, str]:
    """Return mapping of UPPERCASE symbol names to .dxf file paths inside permanent symbol folders."""
    if symbols_dir:
        resolved_dirs = [symbols_dir] if os.path.isdir(symbols_dir) else []
    else:
        resolved_dirs = find_permanent_symbols_dirs(SYMBOLS_DIR)
    dxf_map: Dict[str, str] = {}
    if not resolved_dirs:
        return dxf_map

    for dpath in reversed(resolved_dirs):
        for dirpath, dirnames, filenames in os.walk(dpath):
            dirnames[:] = sorted(d for d in dirnames if not d.startswith("."))
            for fname in sorted(filenames):
                stem, ext = os.path.splitext(fname)
                if ext.lower() == ".dxf" and not fname.startswith("."):
                    full_path = os.path.join(dirpath, fname)
                    if os.path.isfile(full_path):
                        dxf_map[stem.strip().upper()] = full_path
    return dict(sorted(dxf_map.items()))


def _is_dark_background(rgba: Image.Image) -> bool:
    """Detect dark-mode CAD screenshots (opaque dark border around light lines)."""
    w, h = rgba.size
    px = rgba.load()
    samples = []
    step_x = max(1, w // 20)
    step_y = max(1, h // 20)
    for x in range(0, w, step_x):
        samples.append(px[x, 0])
        samples.append(px[x, h - 1])
    for y in range(0, h, step_y):
        samples.append(px[0, y])
        samples.append(px[w - 1, y])
    opaque = [p for p in samples if p[3] >= 200]
    if len(opaque) < len(samples) * 0.7:
        return False
    dark_cnt = sum(1 for r, g, b, _ in opaque if ((77 * r + 150 * g + 29 * b) >> 8) < 55)
    return dark_cnt >= len(opaque) * 0.8


def _enhance_symbol_ink(img: Image.Image, mode: str = "dark_crisp") -> Image.Image:
    """Reinforce symbol ink darkness and thin strokes to match crisp A3 vector ARA links & text."""
    rgba = img.convert("RGBA")
    if mode == "original":
        return rgba
    w, h = rgba.size
    if w <= 4 or h <= 4:
        return rgba

    # Normalize dark-mode CAD screenshots (white/light lines on dark background -> black on transparent)
    if _is_dark_background(rgba):
        r_c, g_c, b_c, a_c = rgba.split()
        inv_lut = [255 if v <= 55 else int(round((255 - v) * 255.0 / 200.0)) for v in range(256)]
        rgba = Image.merge("RGBA", (r_c.point(inv_lut), g_c.point(inv_lut), b_c.point(inv_lut), a_c))

    # Add small transparent margin so stroke reinforcement never clips at image edges
    margin = max(6, int(round(max(w, h) * 0.035)))
    padded = Image.new("RGBA", (w + 2 * margin, h + 2 * margin), (255, 255, 255, 0))
    padded.paste(rgba, (margin, margin))
    pw, ph = padded.size

    # Extract monochrome ink strength (0..255) handling white-bg, transparent-bg, gray, & colored CAD lines
    noise_floor = 16
    sat_cut = 115 if mode == "dark_crisp" else 95
    gamma = 0.42 if mode == "dark_crisp" else 0.35
    span = float(max(1, sat_cut - noise_floor))

    boost_lut = [0] * 256
    for v in range(256):
        if v <= noise_floor:
            boost_lut[v] = 0
        elif v >= sat_cut:
            boost_lut[v] = 255
        else:
            t = (v - noise_floor) / span
            boost_lut[v] = min(255, int(round(255.0 * (t ** gamma))))

    if HAS_NUMPY:
        arr = np.asarray(padded, dtype=np.int32)
        r_a, g_a, b_a, a_a = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2], arr[:, :, 3]
        lum = (77 * r_a + 150 * g_a + 29 * b_a) >> 8
        lum_ink = 255 - lum
        min_rgb = np.minimum(np.minimum(r_a, g_a), b_a)
        col_ink = ((255 - min_rgb) * 85) // 100
        raw_ink = np.maximum(lum_ink, col_ink)
        raw_ink = np.where(a_a < 255, (raw_ink * a_a) // 255, raw_ink)
        raw_ink = np.where(a_a < 14, 0, np.clip(raw_ink, 0, 255))
        lut_np = np.array(boost_lut, dtype=np.uint8)
        ink_mask = Image.fromarray(lut_np[raw_ink], mode="L")
    else:
        r_ch, g_ch, b_ch, a_ch = padded.split()
        r_bytes = r_ch.tobytes()
        g_bytes = g_ch.tobytes()
        b_bytes = b_ch.tobytes()
        a_bytes = a_ch.tobytes()
        ink_arr = bytearray(pw * ph)
        for i in range(pw * ph):
            a = a_bytes[i]
            if a < 14:
                continue
            r = r_bytes[i]
            g = g_bytes[i]
            b = b_bytes[i]
            lum = (77 * r + 150 * g + 29 * b) >> 8
            lum_ink = 255 - lum
            min_rgb = r if (r <= g and r <= b) else (g if g <= b else b)
            col_ink = int((255 - min_rgb) * 0.85)
            raw_ink = lum_ink if lum_ink >= col_ink else col_ink
            if a < 255:
                raw_ink = (raw_ink * a) // 255
            ink_arr[i] = boost_lut[raw_ink]
        ink_mask = Image.frombytes("L", (pw, ph), bytes(ink_arr))

    # Measure existing stroke thickness via 3x3 erosion survival ratio so bold symbols are not over-thickened
    ink_hist = ink_mask.histogram()
    ink_pixels = sum(ink_hist[128:])
    if ink_pixels > 0:
        eroded = ink_mask.filter(ImageFilter.MinFilter(3))
        eroded_pixels = sum(eroded.histogram()[128:])
        survival = eroded_pixels / float(ink_pixels)
    else:
        survival = 1.0

    est_stroke = 25.0 if survival >= 0.92 else (2.0 / max(0.08, 1.0 - survival))

    # Match ARA terminal link visual weight (0.8pt on 24pt pin height = ~3.3%)
    ref_dim = max(h, int(w * 0.5))
    target_frac = 0.032 if mode == "dark_crisp" else 0.044
    desired_px = max(2.2, ref_dim * target_frac)
    extra_px = max(0.0, desired_px - est_stroke)

    if mode == "extra_bold" and est_stroke < 8.5:
        extra_px = max(extra_px, 2.5)
    elif mode == "dark_crisp" and est_stroke < 4.5 and ref_dim >= 90:
        extra_px = max(extra_px, 2.0)

    max_passes = min(8, max(2, int(round(ref_dim / (64.0 if mode == "dark_crisp" else 48.0)))))
    if ref_dim < 90:
        if extra_px >= 0.5:
            ink_mask = ink_mask.resize((pw * 2, ph * 2), Image.Resampling.LANCZOS)
            ink_mask = ink_mask.filter(ImageFilter.MaxFilter(3))
            ink_mask = ink_mask.point(
                lambda v: 0 if v < 26 else (255 if v > 125 else int(255 * ((v - 26) / 99.0) ** 0.6))
            )
    else:
        full_passes = min(max_passes, int(extra_px // 2.0))
        rem = extra_px - full_passes * 2.0
        for _ in range(full_passes):
            ink_mask = ink_mask.filter(ImageFilter.MaxFilter(3))
        if rem >= 0.5 and full_passes < max_passes:
            dilated = ink_mask.filter(ImageFilter.MaxFilter(3))
            blend_alpha = min(1.0, rem / 2.0)
            ink_mask = Image.blend(ink_mask, dilated, blend_alpha)
        ink_mask = ink_mask.point(
            lambda v: 0 if v < 20 else (255 if v > 115 else int(255 * ((v - 20) / 95.0) ** 0.55))
        )

    # Re-trim cleanly to tight bounding box with 2px margin
    final_bbox = ink_mask.getbbox()
    if final_bbox:
        fx0, fy0, fx1, fy1 = final_bbox
        ink_mask = ink_mask.crop((
            max(0, fx0 - 2),
            max(0, fy0 - 2),
            min(ink_mask.width, fx1 + 2),
            min(ink_mask.height, fy1 + 2),
        ))

    black = Image.new("L", ink_mask.size, 0)
    return Image.merge("RGBA", (black, black, black, ink_mask))


@st.cache_resource(show_spinner=False)
def _enhance_permanent_symbols_cached(
    resolved_dirs_tuple: Tuple[str, ...],
    dir_sig: Tuple,
    ink_mode: str,
) -> Dict[str, Image.Image]:
    base = _load_permanent_symbols_cached(resolved_dirs_tuple, dir_sig)
    if ink_mode == "original":
        return base
    return {k: _enhance_symbol_ink(img, mode=ink_mode) for k, img in base.items()}


def prepare_symbols_for_render(
    symbol_library: Dict[str, Image.Image],
    ink_mode: str = "dark_crisp",
) -> Dict[str, Image.Image]:
    """Return ink-enhanced symbol dict (shared server-side cache for permanent symbols + session cache for uploads)."""
    if not symbol_library or ink_mode == "original":
        return symbol_library
    sig = (_symbols_fingerprint(symbol_library), ink_mode)
    cache = st.session_state.setdefault("_enhanced_symbols_cache", {})
    if cache.get("sig") == sig and "data" in cache:
        return cache["data"]

    resolved_dirs = find_permanent_symbols_dirs(SYMBOLS_DIR)
    perm_enhanced: Dict[str, Image.Image] = {}
    perm_raw: Dict[str, Image.Image] = {}
    if resolved_dirs:
        d_sig = tuple((d, _symbols_dir_signature(d)) for d in resolved_dirs)
        perm_raw = _load_permanent_symbols_cached(tuple(resolved_dirs), d_sig)
        perm_enhanced = _enhance_permanent_symbols_cached(tuple(resolved_dirs), d_sig, ink_mode)

    enhanced: Dict[str, Image.Image] = {}
    for k, img in symbol_library.items():
        if k in perm_enhanced and k in perm_raw and perm_raw[k] is img:
            enhanced[k] = perm_enhanced[k]
        else:
            enhanced[k] = _enhance_symbol_ink(img, mode=ink_mode)
    cache["sig"] = sig
    cache["data"] = enhanced
    return enhanced


def get_combined_symbols() -> Dict[str, Image.Image]:
    """Load strictly permanent Symbol_Library/ (or symbols/) files merged with session uploads."""
    combined = dict(load_permanent_symbols())
    combined.update(st.session_state.get("symbols", {}))
    return combined


def get_custom_symbol_keys() -> List[str]:
    """Return keys of user-supplied symbols only (Symbol_Library/ + session uploads + .dxf files)."""
    keys = set(load_permanent_symbols().keys())
    keys |= set(st.session_state.get("symbols", {}).keys())
    keys |= set(load_permanent_dxf_symbols().keys())
    return sorted(k.upper() for k in keys)


# ---------------------------------------------------------------------------
# Built-in MRDL CTR-3 Sample Dataset (Rows A to G — Terminals 1 to 30 only)
# ---------------------------------------------------------------------------
def get_sample_mrdl_data() -> Tuple[Dict[str, str], pd.DataFrame, List[Dict[str, str]]]:
    """Return metadata, terminal DataFrame (pins 1-30), and sample alterations."""
    meta = dict(DEFAULT_META)

    def tlbi_row(row_id: str, tppr_lbl: str, line_hdr: str, asr_lbl: str, cable_line: str, top_sample: str = ""):
        cable = f'1X30C TO TLBI CUP BOARD "{cable_line}"'
        gh = f"BLOCK LINE\n{line_hdr}"
        return [
            (row_id, 1, 2, tppr_lbl, "", top_sample, False, cable, ""),
            (row_id, 3, 4, "B60V", gh, top_sample, True, cable, ""),
            (row_id, 5, 6, "N60V", gh, top_sample, True, cable, ""),
            (row_id, 7, 8, "1R", "", "", False, cable, ""),
            (row_id, 9, 10, "B/N 24V", "", "", False, cable, ""),
            (row_id, 11, 12, asr_lbl, "", "", False, cable, ""),
            (row_id, 13, 14, "BLOCK LOCAL\nB/N 24V", "", "", False, cable, ""),
            (row_id, 15, 16, "BUZZER", "", "", False, cable, ""),
            (row_id, 17, 17, "B24", "", "", False, cable, ""),
            (row_id, 18, 18, "TCFR", "", "", False, cable, ""),
            (row_id, 19, 20, "2R", "", "", False, cable, ""),
            (row_id, 21, 22, "SP", "", "", False, cable, ""),
            (row_id, 23, 24, "2R\nCRS PRO", "", "", False, cable, ""),
            (row_id, 25, 30, "SP", "", "", False, cable, ""),
        ]

    def dlbi_row(row_id: str, cable_target: str):
        cable = f'1X30C TO DLBI "{cable_target}"'
        return [
            (row_id, 1, 2, "B24V", "", "", True, cable, ""),
            (row_id, 3, 4, "N24V", "", "", True, cable, ""),
            (row_id, 5, 6, "B18V", "", "", True, cable, ""),
            (row_id, 7, 8, "N18V", "", "", True, cable, ""),
            (row_id, 9, 10, "B12V", "", "", True, cable, ""),
            (row_id, 11, 12, "N12V", "", "", True, cable, ""),
            (row_id, 13, 14, "B/N 3V", "", "", False, cable, ""),
            (row_id, 15, 16, "TOL\nCONTACT", "", "", False, cable, ""),
            (row_id, 17, 18, "DOOR\nCOIL", "", "", False, cable, ""),
            (row_id, 19, 20, "PR R1", "", "", False, cable, ""),
            (row_id, 21, 30, "SP", "", "", False, cable, ""),
        ]

    records = []
    records.extend(tlbi_row("A", "1\nTPPR", "MRDL-BDPK 3RD LINE", "46\nASR", "MRDL-BDPK 3rd LINE", top_sample="1X12C FROM MDF (TOP)"))
    records.extend(tlbi_row("B", "SP", "MRDL-BDPK 4TH LINE", "ASR", "MRDL-BDPK 4th LINE"))
    records.extend(tlbi_row("C", "6\nTPPR", "MRDL-HND 3RD LINE", "41\nASR", "MRDL-HND 3rd LINE"))
    records.extend(tlbi_row("D", "2\nTPPR", "MRDL-HND 4TH LINE", "45\nASR", "MRDL-HND 4th LINE"))
    records.extend(tlbi_row("E", "5\nTPPR", "MRDL-TSM LINE", "44\nASR", "MRDL-TSM LINE"))
    records.extend(dlbi_row("F", "MRDL-HND"))
    records.extend(dlbi_row("G", "MRDL-BDPK"))

    df = normalize_editor_df(pd.DataFrame(records, columns=TERMINAL_COLUMNS))
    alterations = []
    return meta, df, alterations


# ---------------------------------------------------------------------------
# Excel Template & Edited Workbook Exporter
# ---------------------------------------------------------------------------
def build_excel_workbook_bytes(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_keys: Optional[List[str]] = None,
) -> bytes:
    """Build a styled multi-sheet CTR .xlsx workbook from sheets + alterations."""
    alterations = alterations or []
    clean_symbol_keys = [BUILTIN_PIN_SYMBOL, BUILTIN_SPLIT_LINK_SYMBOL] + sorted({str(k).strip().upper() for k in (symbol_keys or []) if str(k).strip() and str(k).strip().upper() not in BUILTIN_SYMBOLS})

    wb = openpyxl.Workbook()
    # Remove default sheet; we create named tabs for each CTR sheet
    wb.remove(wb.active)

    navy_fill = PatternFill("solid", fgColor="1E3A5F")
    slate_fill = PatternFill("solid", fgColor="334E68")
    meta_key_fill = PatternFill("solid", fgColor="EBF1F5")
    zebra_fill = PatternFill("solid", fgColor="F7FAFC")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    accent_fill = PatternFill("solid", fgColor="FEF3C7")

    thin_side = Side(style="thin", color="CBD5E1")
    med_bottom = Side(style="medium", color="1E3A5F")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=med_bottom)

    white_bold = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    key_font = Font(name="Calibri", size=10, bold=True, color="1E293B")
    val_font = Font(name="Calibri", size=10, color="0F172A")
    title_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")

    # Use direct inline list validation whenever <= 250 chars (spaces are valid in Excel lists
    # and inline lists work reliably across Desktop Excel, Mobile Excel, WPS, LibreOffice & Google Sheets).
    # For very large libraries (> 250 chars), fall back to a hidden SymbolList sheet + Defined Name.
    sym_formula = None
    use_named_range = False
    if clean_symbol_keys:
        joined = ",".join(s.replace('"', "") for s in clean_symbol_keys)
        if len(joined) <= 250 and not any("," in s for s in clean_symbol_keys):
            sym_formula = f'"{joined}"'
        else:
            sym_formula = "=CTR_SYMBOLS"
            use_named_range = True

    used_names = set()
    for s_idx, (meta, raw_df) in enumerate(sheets):
        df = _group_and_sort_df(sanitize_for_render(raw_df))
        raw_tab = f"Sheet_{meta.get('SHEET', f'{s_idx + 1:03d}')}"
        safe_tab = re.sub(r"[\[\]:*?/\\]+", "_", raw_tab)[:28] or f"Sheet_{s_idx + 1:03d}"
        if safe_tab in used_names:
            safe_tab = f"{safe_tab[:24]}_{s_idx + 1}"
        used_names.add(safe_tab)

        ws = wb.create_sheet(safe_tab)
        ws.views.sheetView[0].showGridLines = True

        ws.merge_cells("A1:I1")
        ws["A1"] = "CTR GENERATOR PRO — DRAWING SHEET INPUT (Duplicate this tab for additional A3 sheets)"
        ws["A1"].font = title_font
        ws["A1"].fill = navy_fill
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 24

        pins_int = int(meta.get("PINS_PER_ROW", 36) or 36)
        meta_order = [
            ("HEADING", meta.get("HEADING", ""), "Top-center drawing heading (e.g., CTR-3 CONT....)"),
            ("RAILWAY", meta.get("RAILWAY", "E.Co.R."), "Railway Zone (e.g., E.Co.R.)"),
            ("DIVISION", meta.get("DIVISION", "DIV-KUR"), "Division code (e.g., DIV-KUR)"),
            ("STATION", meta.get("STATION", ""), "Station full name (e.g., MERAMANDALI)"),
            ("LOCATION", meta.get("LOCATION", ""), "Location / Rack ID (e.g., RELAY ROOM CTR-3)"),
            ("TITLE", meta.get("TITLE", ""), "Drawing title (e.g., CABLE LAYOUT & TERMINATION DETAILS)"),
            ("SIP_REF", meta.get("SIP_REF", ""), "SIP & PCSTE reference printed above bottom-right border"),
            ("DRG_NO", meta.get("DRG_NO", ""), "Drawing number (e.g., OD.ECOR.KUR.MRDL.01)"),
            ("DRG_SUB", meta.get("DRG_SUB", "OD"), "Drawing sub-code below Drg No (e.g., OD)"),
            ("SHEET", meta.get("SHEET", ""), "Sheet number (e.g., 005)"),
            ("PREPARED_BY", meta.get("PREPARED_BY", ""), "Prepared by / Agency name"),
            ("DRAWN_BY", meta.get("DRAWN_BY", ""), "Drawn by (leave blank for manual signature)"),
            ("CHECKED_1", meta.get("CHECKED_1", ""), "Checked by - Left designation"),
            ("CHECKED_2", meta.get("CHECKED_2", ""), "Checked by - Right designation"),
            ("APPROVED_BY", meta.get("APPROVED_BY", ""), "Approved by designation"),
            ("PINS_PER_ROW", pins_int, "Max rack width scale (e.g. 36). Only entered terminals are drawn!"),
        ]

        for idx, (k, v, note) in enumerate(meta_order, start=2):
            ws.cell(row=idx, column=1, value=k)
            ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=6)
            ws.cell(row=idx, column=2, value=v)
            ws.merge_cells(start_row=idx, start_column=7, end_row=idx, end_column=9)
            ws.cell(row=idx, column=7, value=note)

            c_k = ws.cell(row=idx, column=1)
            c_k.font = key_font
            c_k.fill = meta_key_fill
            c_k.alignment = Alignment(horizontal="left", vertical="center")
            c_k.border = cell_border

            for col_i in range(2, 7):
                c_v = ws.cell(row=idx, column=col_i)
                c_v.font = val_font
                c_v.fill = white_fill
                c_v.alignment = Alignment(horizontal="left", vertical="center")
                c_v.border = cell_border

            for col_i in range(7, 10):
                c_n = ws.cell(row=idx, column=col_i)
                c_n.font = Font(name="Calibri", size=9, italic=True, color="64748B")
                c_n.fill = zebra_fill
                c_n.alignment = Alignment(horizontal="left", vertical="center")
                c_n.border = cell_border
            ws.row_dimensions[idx].height = 19

        ws.row_dimensions[18].height = 10

        header_row = 19
        ws.row_dimensions[header_row].height = 24
        for col_i, h in enumerate(TERMINAL_COLUMNS, start=1):
            cell = ws.cell(row=header_row, column=col_i, value=h)
            cell.font = white_bold
            cell.fill = slate_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = header_border

        for r_offset, (_, r) in enumerate(df.iterrows()):
            r_idx = header_row + 1 + r_offset
            s_out = int(r["Start"]) if (pd.notna(r["Start"]) and int(r["Start"]) > 0) else None
            e_out = int(r["End"]) if (pd.notna(r["End"]) and int(r["End"]) > 0) else None
            row_vals = [
                r["RowID"],
                s_out,
                e_out,
                r["Function"],
                r["GroupHeader"],
                r["TopCable"],
                "Y" if r["Looped"] else "N",
                r["CableDetail"],
                r["Symbol"],
            ]
            fill = zebra_fill if r_offset % 2 == 1 else white_fill
            for col_i, val in enumerate(row_vals, start=1):
                c = ws.cell(row=r_idx, column=col_i, value=val)
                c.font = key_font if col_i == 1 else val_font
                c.fill = accent_fill if (col_i == 7 and val == "Y") else fill
                c.border = cell_border
                if col_i in (1, 2, 3, 7, 9):
                    c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.row_dimensions[r_idx].height = (
                26 if ("\n" in str(r["Function"]) or "\n" in str(r["GroupHeader"]) or "\n" in str(r["TopCable"])) else 19
            )

        dv_loop = DataValidation(type="list", formula1='"Y,N"', allow_blank=True, showDropDown=False)
        ws.add_data_validation(dv_loop)
        dv_loop.add(f"G{header_row + 1}:G500")

        dv_pin = DataValidation(type="whole", operator="between", formula1="1", formula2="99", allow_blank=True)
        ws.add_data_validation(dv_pin)
        dv_pin.add(f"B{header_row + 1}:C500")

        if sym_formula:
            dv_sym = DataValidation(type="list", formula1=sym_formula, allow_blank=True, showDropDown=False)
            dv_sym.errorStyle = "information"
            ws.add_data_validation(dv_sym)
            dv_sym.add(f"I{header_row + 1}:I500")

        ws.auto_filter.ref = f"A{header_row}:I{max(header_row + 1, header_row + len(df))}"
        ws.freeze_panes = f"A{header_row + 1}"

        for col_i, width in {1: 14, 2: 8, 3: 8, 4: 22, 5: 25, 6: 26, 7: 9, 8: 44, 9: 16}.items():
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_i)].width = width

    # ---------------- TAB: Alterations ----------------
    ws_alt = wb.create_sheet("Alterations")
    ws_alt.merge_cells("A1:D1")
    ws_alt["A1"] = "ALTERATION LOG (Printed inside the left-most ALTERATION column on every A3 sheet)"
    ws_alt["A1"].font = title_font
    ws_alt["A1"].fill = navy_fill
    ws_alt["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_alt.row_dimensions[1].height = 24

    ws_alt.row_dimensions[2].height = 22
    for col_i, h in enumerate(ALT_COLUMNS, start=1):
        c = ws_alt.cell(row=2, column=col_i, value=h)
        c.font = white_bold
        c.fill = slate_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = header_border

    total_alt_rows = max(10, len(alterations) + 4)
    for idx_a in range(total_alt_rows):
        r_idx = 3 + idx_a
        ws_alt.row_dimensions[r_idx].height = 20
        rec = alterations[idx_a] if idx_a < len(alterations) else {}
        for col_i, col_name in enumerate(ALT_COLUMNS, start=1):
            c = ws_alt.cell(row=r_idx, column=col_i, value=rec.get(col_name, ""))
            c.font = val_font
            c.fill = zebra_fill if r_idx % 2 == 0 else white_fill
            c.border = cell_border
            c.alignment = Alignment(
                horizontal="center" if col_i != 3 else "left", vertical="center", wrap_text=True
            )

    for col_i, width in {1: 12, 2: 16, 3: 54, 4: 18}.items():
        ws_alt.column_dimensions[openpyxl.utils.get_column_letter(col_i)].width = width

    # ---------------- TAB: Instructions ----------------
    ws_ins = wb.create_sheet("Instructions")
    ws_ins.merge_cells("A1:B1")
    ws_ins["A1"] = "CTR GENERATOR PRO — EXCEL INPUT, SYMBOL & CAD EXPORT GUIDE"
    ws_ins["A1"].font = title_font
    ws_ins["A1"].fill = navy_fill
    ws_ins["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_ins.row_dimensions[1].height = 24

    guide_rows = [
        ("1. Dynamic Terminals (No Extra Pins)", "Only terminals entered in this sheet are drawn. Please omit unused trailing pins (e.g., 31–36) if you do not want them drawn."),
        ("2. Special Symbols (No Grouping Bracket)", "Please select or enter the symbol name in Column I (Symbol), e.g., CHARGER, CHOKE, FUSE. When a symbol spans 2+ positions (like 27–28), a single clean symbol is drawn across those positions with no top grouping bracket."),
        ("3. Permanent Symbol Library", "Please store reusable PNG/JPG symbols inside the 'Symbol_Library/' folder next to app.py in your GitHub repository."),
        ("4. CAD Export (.DXF & .DWG)", "Please use the top toolbar in CTR Studio to export layered A3 vector CAD drawings (.dxf and binary .dwg)."),
        ("5. Multiple A3 Sheets", "Please duplicate a sheet tab to add more A3 Landscape sheets. Every tab (except 'Alterations' and 'Instructions') becomes one A3 sheet."),
        ("6. Single Terminals", "For a single pin (e.g., Pin 17 = B24), please enter the same number in Start and End (or leave End blank). Its label prints vertically above the pin."),
        ("7. Multi-line Labels", "Please press Alt+Enter inside a cell (or type \\n) to stack text on 2 lines (e.g., '1' over 'TPPR')."),
        ("8. Looped / Shorted Pairs", "Please select 'Y' in Column G (Looped) for shorted power pairs (e.g., B60V, N60V) to draw the horizontal jumper bar."),
        ("9. Blank Row / Terminal Gaps", "Please leave a whole row empty by setting RowID = BLANK_1 with blank Start/End and Function = BLANK. For a pin gap (e.g., 25–26), please set Start=25, End=26, and Function=BLANK."),
    ]
    for idx, (topic, desc) in enumerate(guide_rows, start=2):
        c1 = ws_ins.cell(row=idx, column=1, value=topic)
        c2 = ws_ins.cell(row=idx, column=2, value=desc)
        c1.font = key_font
        c1.fill = meta_key_fill
        c1.border = cell_border
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.font = val_font
        c2.fill = white_fill
        c2.border = cell_border
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_ins.row_dimensions[idx].height = 34

    ws_ins.column_dimensions["A"].width = 32
    ws_ins.column_dimensions["B"].width = 96

    if use_named_range and clean_symbol_keys:
        ws_sym = wb.create_sheet("SymbolList")
        for idx_s, s_val in enumerate(clean_symbol_keys, start=1):
            ws_sym.cell(row=idx_s, column=1, value=s_val)
        ws_sym.sheet_state = "hidden"
        wb.defined_names.add(
            DefinedName("CTR_SYMBOLS", attr_text=f"'SymbolList'!$A$1:$A${len(clean_symbol_keys)}")
        )

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def _create_excel_template_cached(symbol_keys_tuple: Tuple[str, ...]) -> bytes:
    meta, df, alts = get_sample_mrdl_data()
    return build_excel_workbook_bytes([(meta, df)], alterations=alts, symbol_keys=list(symbol_keys_tuple))


def create_excel_template(symbol_keys: Optional[List[str]] = None) -> bytes:
    """Generate the default pre-filled MRDL CTR-3 Excel template (server-cached)."""
    clean_keys = tuple(sorted({str(k).strip().upper() for k in (symbol_keys or []) if str(k).strip()}))
    return _create_excel_template_cached(clean_keys)


# ---------------------------------------------------------------------------
# Input Parsers (Excel .xlsx & Legacy Text .txt)
# ---------------------------------------------------------------------------
def parse_ctr_excel(
    file_obj, filename: str = "Workbook.xlsx"
) -> Tuple[List[Tuple[Dict[str, str], pd.DataFrame]], List[Dict[str, str]]]:
    """Parse worksheets in an Excel workbook into (sheets, alterations)."""
    xls = pd.ExcelFile(file_obj, engine="openpyxl")
    sheets_out: List[Tuple[Dict[str, str], pd.DataFrame]] = []
    alterations_out: List[Dict[str, str]] = []

    col_aliases = {
        "rowid": "RowID",
        "row": "RowID",
        "start": "Start",
        "startterm": "Start",
        "end": "End",
        "endterm": "End",
        "function": "Function",
        "circuit": "Function",
        "circuitfunction": "Function",
        "groupheader": "GroupHeader",
        "superheader": "GroupHeader",
        "group": "GroupHeader",
        "topcable": "TopCable",
        "cableabove": "TopCable",
        "abovecable": "TopCable",
        "uppercable": "TopCable",
        "looped": "Looped",
        "loop": "Looped",
        "link": "Looped",
        "cabledetail": "CableDetail",
        "cable": "CableDetail",
        "symbol": "Symbol",
        "specialsymbol": "Symbol",
        "symbolname": "Symbol",
    }

    sheet_counter = 0
    for sheet_name in xls.sheet_names:
        norm_tab = sheet_name.strip().upper()
        if norm_tab in IGNORED_EXCEL_SHEETS:
            continue

        raw_df = pd.read_excel(xls, sheet_name=sheet_name, header=None, dtype=object)

        if norm_tab in {"ALTERATION", "ALTERATIONS"}:
            alt_hdr_idx = None
            alt_map = {}
            for idx, row in raw_df.iterrows():
                vals = [re.sub(r"[^a-z0-9]", "", str(v).lower()) if pd.notna(v) else "" for v in row]
                if "altno" in vals or "particulars" in vals:
                    alt_hdr_idx = idx
                    for ci, v in enumerate(vals):
                        if v in {"altno", "alt", "no"}:
                            alt_map["AltNo"] = ci
                        elif v == "date":
                            alt_map["Date"] = ci
                        elif "particular" in v or "desc" in v:
                            alt_map["Particulars"] = ci
                        elif "sign" in v:
                            alt_map["Sign"] = ci
                    break
            if alt_hdr_idx is not None:
                for idx in range(alt_hdr_idx + 1, len(raw_df)):
                    row = raw_df.iloc[idx]
                    if row.isna().all():
                        continue

                    def a_cell(k: str) -> str:
                        ci = alt_map.get(k)
                        if ci is None or ci >= len(row) or pd.isna(row.iloc[ci]):
                            return ""
                        return str(row.iloc[ci]).strip()

                    rec = {k: a_cell(k) for k in ALT_COLUMNS}
                    if any(rec.values()):
                        alterations_out.append(rec)
            continue

        sheet_counter += 1
        metadata = dict(DEFAULT_META)
        metadata["SHEET"] = f"{sheet_counter:03d}"
        metadata["FILENAME"] = f"{filename} [{sheet_name}]"

        header_row_idx = None
        col_map = {}

        for idx, row in raw_df.iterrows():
            first_cell = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ""
            norm_first = re.sub(r"[^a-z0-9]", "", first_cell.lower())

            if norm_first in {"rowid", "row"}:
                header_row_idx = idx
                for col_i, val in enumerate(row):
                    norm_col = re.sub(r"[^a-z0-9]", "", str(val).lower()) if pd.notna(val) else ""
                    if norm_col in col_aliases:
                        col_map[col_aliases[norm_col]] = col_i
                break

            meta_key = first_cell.rstrip(":").upper().replace(" ", "_")
            if meta_key in META_KEYS:
                val = str(row.iloc[1]).strip() if len(row) > 1 and pd.notna(row.iloc[1]) else ""
                if meta_key == "SIP":
                    metadata["SIP_REF"] = val
                elif meta_key == "PINS_PER_ROW":
                    num = pd.to_numeric(val, errors="coerce")
                    metadata["PINS_PER_ROW"] = str(int(num)) if pd.notna(num) else "36"
                else:
                    metadata[meta_key] = val

        rows = []
        if header_row_idx is not None:
            last_row_id = ""
            used_blank_rids: List[str] = []
            for idx in range(header_row_idx + 1, len(raw_df)):
                row = raw_df.iloc[idx]
                if row.isna().all():
                    continue

                def get_cell(field: str) -> str:
                    c_idx = col_map.get(field)
                    if c_idx is None or c_idx >= len(row) or pd.isna(row.iloc[c_idx]):
                        return ""
                    return str(row.iloc[c_idx]).strip().replace("\\n", "\n")

                raw_rid = get_cell("RowID")
                func_clean = get_cell("Function")
                group_hdr = get_cell("GroupHeader")
                top_cable = get_cell("TopCable")
                looped_flag = get_cell("Looped").upper() in {"Y", "YES", "TRUE", "1"}
                cable_raw = get_cell("CableDetail")
                symbol_clean = get_cell("Symbol").upper()
                start_val = pd.to_numeric(get_cell("Start"), errors="coerce")
                end_val = pd.to_numeric(get_cell("End"), errors="coerce")

                if pd.isna(start_val):
                    is_blank_row = (
                        _is_blank_row_id(raw_rid)
                        or func_clean.strip().upper() in BLANK_KEYWORDS
                        or symbol_clean in BLANK_KEYWORDS
                    )
                    if not is_blank_row:
                        continue
                    if not raw_rid or (_is_blank_row_id(raw_rid) and raw_rid.upper() in {u.upper() for u in used_blank_rids}):
                        row_id = _next_blank_row_id(used_blank_rids)
                    else:
                        row_id = raw_rid
                    if _is_blank_row_id(row_id):
                        used_blank_rids.append(row_id)
                    rows.append(
                        {
                            "RowID": row_id,
                            "Start": pd.NA,
                            "End": pd.NA,
                            "Function": "BLANK",
                            "GroupHeader": "",
                            "TopCable": "",
                            "Looped": False,
                            "CableDetail": "",
                            "Symbol": "",
                        }
                    )
                    continue

                row_id = raw_rid or last_row_id
                if raw_rid and not _is_blank_row_id(raw_rid):
                    last_row_id = raw_rid
                elif not last_row_id and not _is_blank_row_id(row_id):
                    last_row_id = row_id

                start_term = int(start_val)
                end_term = int(end_val) if pd.notna(end_val) else start_term

                if cable_raw.upper() in SPECIAL_KEYWORDS:
                    if not func_clean:
                        func_clean = cable_raw.upper()
                    cable_clean = ""
                else:
                    cable_clean = cable_raw

                rows.append(
                    {
                        "RowID": row_id,
                        "Start": start_term,
                        "End": end_term,
                        "Function": func_clean,
                        "GroupHeader": group_hdr,
                        "TopCable": top_cable,
                        "Looped": looped_flag,
                        "CableDetail": cable_clean,
                        "Symbol": symbol_clean,
                    }
                )

        df = normalize_editor_df(pd.DataFrame(rows, columns=TERMINAL_COLUMNS))
        sheets_out.append((metadata, df))

    return sheets_out, alterations_out


def parse_ctr_text(content: str, filename: str = "Sheet.txt") -> Tuple[Dict[str, str], pd.DataFrame]:
    """Legacy parser for plain-text (.txt) CTR input files."""
    metadata = dict(DEFAULT_META)
    metadata["FILENAME"] = filename
    rows = []

    for raw_line in content.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue

        header_match = re.match(r"^([A-Z0-9_ ]+)\s*:\s*(.*)$", line, re.IGNORECASE)
        if header_match:
            key = header_match.group(1).strip().upper().replace(" ", "_")
            if key in META_KEYS:
                val = header_match.group(2).strip()
                if key == "SIP":
                    metadata["SIP_REF"] = val
                else:
                    metadata[key] = val
                continue

        parts = [p.strip() for p in line.split(",")]
        if len(parts) < 2:
            continue

        row_id = parts[0]
        func_raw = parts[1]
        cable_raw = parts[2] if len(parts) >= 3 else ""
        symbol_raw = parts[3].upper() if len(parts) >= 4 else ""

        start_term, end_term = 0, 0
        range_match = re.search(r"\[\s*(\d+)\s*(?:to|-)\s*(\d+)\s*\]", func_raw, re.IGNORECASE)
        single_match = re.search(r"\[\s*(\d+)\s*\]", func_raw)

        if range_match:
            start_term = int(range_match.group(1))
            end_term = int(range_match.group(2))
            func_clean = re.sub(r"\[\s*\d+\s*(?:to|-)\s*\d+\s*\]", "", func_raw, flags=re.IGNORECASE).strip()
        elif single_match:
            start_term = int(single_match.group(1))
            end_term = start_term
            func_clean = re.sub(r"\[\s*\d+\s*\]", "", func_raw).strip()
        else:
            func_clean = func_raw

        if cable_raw.upper() in SPECIAL_KEYWORDS:
            if not func_clean:
                func_clean = cable_raw.upper()
            cable_clean = ""
        else:
            cable_clean = cable_raw

        if start_term == 0 and (_is_blank_row_id(row_id) or func_clean.strip().upper() in BLANK_KEYWORDS):
            rows.append(
                {
                    "RowID": row_id if row_id else "BLANK",
                    "Start": pd.NA,
                    "End": pd.NA,
                    "Function": "BLANK",
                    "GroupHeader": "",
                    "Looped": False,
                    "CableDetail": "",
                    "Symbol": "",
                }
            )
            continue

        rows.append(
            {
                "RowID": row_id,
                "Start": start_term,
                "End": end_term,
                "Function": func_clean.replace("\\n", "\n"),
                "GroupHeader": "",
                "TopCable": "",
                "Looped": False,
                "CableDetail": cable_clean,
                "Symbol": symbol_raw,
            }
        )

    df = normalize_editor_df(pd.DataFrame(rows, columns=TERMINAL_COLUMNS))
    return metadata, df


def parse_uploaded_batch(
    uploaded_files,
) -> Tuple[List[Tuple[Dict[str, str], pd.DataFrame]], List[Dict[str, str]]]:
    """Parse a list of Streamlit UploadedFile objects without mutating their stream offsets."""
    parsed_sheets: List[Tuple[Dict[str, str], pd.DataFrame]] = []
    parsed_alts: List[Dict[str, str]] = []

    for uf in uploaded_files:
        raw_bytes = uf.getvalue()
        fname = uf.name.lower()
        if fname.endswith(".xlsx"):
            s_list, a_list = parse_ctr_excel(io.BytesIO(raw_bytes), filename=uf.name)
            parsed_sheets.extend(s_list)
            parsed_alts.extend(a_list)
        elif fname.endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                for name in sorted(zf.namelist()):
                    if name.lower().endswith(".txt") and not name.startswith("__MACOSX"):
                        text = zf.read(name).decode("utf-8", errors="replace")
                        parsed_sheets.append(parse_ctr_text(text, filename=os.path.basename(name)))
        else:
            text = raw_bytes.decode("utf-8", errors="replace")
            parsed_sheets.append(parse_ctr_text(text, filename=uf.name))

    return parsed_sheets, parsed_alts


def compute_upload_signature(uploaded_files) -> Tuple[Tuple[str, int, str], ...]:
    """Compute a stable content fingerprint for uploaded files so edits are never overwritten on rerun."""
    sig = []
    for uf in uploaded_files:
        data = uf.getvalue()
        sig.append((uf.name, len(data), hashlib.md5(data).hexdigest()))
    return tuple(sig)


# ---------------------------------------------------------------------------
# Sequence & Symbol Validator (Per RowID)
# ---------------------------------------------------------------------------
def validate_sequence(
    df: pd.DataFrame,
    pins_per_row: int = 36,
    symbol_library: Optional[Dict[str, Image.Image]] = None,
    extra_symbol_keys: Optional[List[str]] = None,
) -> List[str]:
    """Validate terminal ranges per RowID and flag missing symbols referenced in Excel."""
    clean_df = sanitize_for_render(df)
    warnings = []
    if clean_df.empty:
        return ["No valid terminal rows found (check RowID and Start terminal numbers)."]

    avail_syms = {k.upper() for k in (symbol_library or {}).keys()}
    if extra_symbol_keys:
        avail_syms |= {str(k).strip().upper() for k in extra_symbol_keys if str(k).strip()}

    for row_id, grp in clean_df.groupby("RowID", sort=False):
        valid_ranges = []
        for idx, row in grp.iterrows():
            s = int(row["Start"])
            e = int(row["End"])
            func_lbl = str(row.get("Function", "")).replace("\n", " ").strip() or f"Entry {idx + 1}"
            sym_name = str(row.get("Symbol", "")).strip().upper()
            is_blank = _is_blank_entry(row_id, s, e, func_lbl, sym_name)

            # Whole-row blank placeholder (Start=0, End=0): intentional vertical blank space
            if is_blank and s <= 0:
                continue

            if sym_name and sym_name not in BLANK_KEYWORDS and sym_name not in BUILTIN_SYMBOLS:
                stem = os.path.splitext(sym_name)[0]
                slash_norm = re.sub(r"\s+", " ", stem.replace("/", "-")).strip()
                if sym_name not in avail_syms and stem not in avail_syms and slash_norm not in avail_syms:
                    warnings.append(
                        f"Row {row_id} [{s}–{e}]: Symbol '{sym_name}' not found in 'Symbol_Library/' folder or Symbol Repository tab."
                    )

            if s <= 0 or e <= 0:
                warnings.append(f"Row {row_id} ({func_lbl}): Missing or invalid terminal number (Start={s}, End={e}).")
                continue
            if e < s:
                warnings.append(f"Row {row_id} ({func_lbl}): End terminal ({e}) is less than Start terminal ({s}).")
                continue
            if e > pins_per_row:
                warnings.append(f"Row {row_id} ({func_lbl}): Terminal {e} exceeds PINS_PER_ROW ({pins_per_row}).")
                continue
            valid_ranges.append((s, e, func_lbl))

        valid_ranges.sort(key=lambda x: x[0])
        for i in range(1, len(valid_ranges)):
            prev_s, prev_e, prev_f = valid_ranges[i - 1]
            curr_s, curr_e, curr_f = valid_ranges[i]
            if curr_s <= prev_e:
                warnings.append(
                    f"Row {row_id}: Overlap between [{prev_s}–{prev_e}] ({prev_f}) and [{curr_s}–{curr_e}] ({curr_f})."
                )
            elif curr_s > prev_e + 1:
                m_s, m_e = prev_e + 1, curr_s - 1
                if m_s == m_e:
                    warnings.append(
                        f"Row {row_id}: Sequence gap — terminal {m_s} omitted between ({prev_f}) and ({curr_f})."
                    )
                else:
                    warnings.append(
                        f"Row {row_id}: Sequence gap — terminals {m_s}–{m_e} omitted between ({prev_f}) and ({curr_f})."
                    )

    return warnings


# ---------------------------------------------------------------------------
# Symbol Resolution Helpers (Shared by PDF & CAD Engines)
# ---------------------------------------------------------------------------
def resolve_symbol_key(
    symbol_col_val: str,
    func_text: str,
    available_keys: List[str],
    auto_match_keys: Optional[List[str]] = None,
) -> Optional[str]:
    """Return matched symbol key from explicit Excel Symbol column or whole-word Function keyword.

    - Explicit values in the Symbol column match any key in `available_keys`.
    - Implicit matching inside Function scans `auto_match_keys` using whole-word boundaries
      and >= 3 characters so short filenames (e.g., 'R.png') never alter existing labels.
    """
    if not available_keys:
        return None
    upper_map = {k.upper(): k for k in available_keys}

    sym_key = str(symbol_col_val or "").strip().upper()
    if sym_key in BUILTIN_SYMBOLS:
        return None
    if sym_key:
        if sym_key in upper_map:
            return upper_map[sym_key]
        stem = os.path.splitext(sym_key)[0]
        if stem in upper_map:
            return upper_map[stem]
        slash_norm = re.sub(r"\s+", " ", stem.replace("/", "-")).strip()
        if slash_norm in upper_map:
            return upper_map[slash_norm]

    scan_pool = available_keys if auto_match_keys is None else auto_match_keys
    if not scan_pool:
        return None
    scan_map = {k.upper(): upper_map[k.upper()] for k in scan_pool if k.upper() in upper_map}

    upper_func = str(func_text or "").upper()
    if upper_func and scan_map:
        for up_k, orig_k in sorted(scan_map.items(), key=lambda kv: len(kv[0]), reverse=True):
            if len(up_k) < 3:
                continue
            if re.search(rf"(?<![A-Z0-9]){re.escape(up_k)}(?![A-Z0-9])", upper_func):
                return orig_k
    return None


def resolve_symbol(
    symbol_col_val: str,
    func_text: str,
    symbol_library: Dict[str, Image.Image],
    auto_match_keys: Optional[List[str]] = None,
) -> Tuple[Optional[str], Optional[Image.Image]]:
    """Return (matched_key, PIL Image) if matched, else (None, None)."""
    matched_key = resolve_symbol_key(
        symbol_col_val,
        func_text,
        list(symbol_library.keys()),
        auto_match_keys=auto_match_keys,
    )
    if matched_key is not None:
        return matched_key, symbol_library[matched_key]
    return None, None



# ---------------------------------------------------------------------------
# Split-Cable Cross-Row Continuity Detection & Vector Star Rendering
# ---------------------------------------------------------------------------
CABLE_CONTINUITY_MODES = [
    "star_ref",   # Vector ★ / ★★ on bracket end + (CONT. IN ROW B) / (CONT. FROM ROW A)
    "star_only",  # Vector ★ / ★★ on bracket end + compact ★ tag only
    "off",        # Disabled
]


def _parse_cable_continuity_key(raw_text: str) -> Tuple[str, str]:
    """Return (clean_display_text, continuity_match_key) for a cable label.

    - Supports explicit continuity tags like `[*]`, `[**]`, `[★1]`, `[CONT:1]`.
    - Also strips trailing `(CONT.)`, `(CONT)`, `CONT...` when matching so identical cables
      split across two or more rows link automatically even with `(CONT.)` written on Row B.
    """
    txt = str(raw_text or "").strip()
    if not txt:
        return "", ""
    m_tag = re.search(r"\s*\[(\*{1,4}|★\d*|CONT[:\- ]?[A-Z0-9]+)\]\s*$", txt, re.IGNORECASE)
    if m_tag:
        tag_key = "TAG::" + re.sub(r"\s+", "", m_tag.group(1).upper())
        disp = txt[: m_tag.start()].strip()
        return disp or txt, tag_key

    norm = re.sub(r"\s+", " ", txt.replace("\n", " ").strip().upper())
    norm = re.sub(r"\s*[\(\[]?\s*CONT(?:\.|D\.?|INUED)?\.{0,3}\s*[\)\]]?\s*$", "", norm).strip()
    if len(norm) < 2:
        return txt, ""
    return txt, "CABLE::" + norm


def _compute_sheet_cable_continuity(
    row_groups: List[Tuple[str, pd.DataFrame]],
    continuity_mode: str = "star_ref",
) -> Dict[Tuple[int, str, int, int], Dict]:
    """Detect cables distributed across 2+ rows on the same sheet and assign matched star markers."""
    if str(continuity_mode or "star_ref").lower() == "off":
        return {}

    result: Dict[Tuple[int, str, int, int], Dict] = {}
    for field in ("CableDetail", "TopCable"):
        buckets: Dict[str, List[Tuple[int, str, int, int, str]]] = {}
        key_order: List[str] = []
        for r_idx, (rid, gdf) in enumerate(row_groups):
            rid_str = str(rid or "").strip()
            if _is_blank_row_id(rid_str) and (gdf["Start"] <= 0).all():
                continue
            spans = compute_contiguous_spans(gdf.sort_values("Start"), field)
            for raw_txt, s_p, e_p in spans:
                clean_disp, ckey = _parse_cable_continuity_key(raw_txt)
                if not ckey:
                    continue
                if ckey not in buckets:
                    buckets[ckey] = []
                    key_order.append(ckey)
                buckets[ckey].append((r_idx, rid_str, int(s_p), int(e_p), clean_disp))

        star_idx = 0
        for ckey in key_order:
            occ = buckets[ckey]
            distinct_rows = {item[0] for item in occ}
            if len(distinct_rows) < 2 and not ckey.startswith("TAG::"):
                continue
            if len(occ) < 2:
                continue
            star_idx += 1
            star_ascii = ("*" * star_idx) if star_idx <= 3 else f"*{star_idx}"
            for k, (r_idx, rid_str, s_p, e_p, clean_disp) in enumerate(occ):
                has_prev = k > 0
                has_next = k < (len(occ) - 1)
                prev_row = occ[k - 1][1] if has_prev else ""
                next_row = occ[k + 1][1] if has_next else ""
                result[(r_idx, field, s_p, e_p)] = {
                    "clean_text": clean_disp,
                    "star_count": star_idx,
                    "star_ascii": star_ascii,
                    "has_prev": has_prev,
                    "prev_row": prev_row,
                    "has_next": has_next,
                    "next_row": next_row,
                    "mode": str(continuity_mode or "star_ref").lower(),
                }
    return result


def _wrap_cable_text_pt(text: str, max_width_pt: float, font_size: float = 7.0) -> List[str]:
    """Word-wrap a single cable label line so every line fits within max_width_pt."""
    clean = str(text or "").strip()
    if not clean:
        return []
    limit = max(32.0, float(max_width_pt))
    if _measure_pdf_text_width_pt(clean, font_size) <= limit:
        return [clean]

    words = clean.split()
    lines: List[str] = []
    cur = ""
    for w in words:
        cand = f"{cur} {w}".strip() if cur else w
        if _measure_pdf_text_width_pt(cand, font_size) <= limit:
            cur = cand
        else:
            if cur:
                lines.append(cur)
                cur = ""
            # If a single word itself exceeds limit, split cleanly at punctuation or width boundary
            if _measure_pdf_text_width_pt(w, font_size) <= limit:
                cur = w
            else:
                chunk = ""
                for ch in w:
                    if chunk and _measure_pdf_text_width_pt(chunk + ch, font_size) > limit:
                        lines.append(chunk)
                        chunk = ch
                    else:
                        chunk += ch
                cur = chunk
    if cur:
        lines.append(cur)
    return lines or [clean]


def _layout_cable_label_lines(
    base_lines: List[str],
    cont_info: Optional[Dict],
    x1: float,
    x2: float,
    left_bound: float,
    right_bound: float,
    font_size: float = 7.0,
) -> Tuple[List[str], float]:
    """Wrap cable text cleanly inside available horizontal space and clamp center X inside borders.

    For split/continued cables on narrow pin spans (where full cable name won't fit in <=2 lines),
    automatically switches to concise wrapped continuation text (e.g. `[*] CONT.` / `FROM ROW A`).
    Returns `(wrapped_lines, clamped_center_x)`.
    """
    x_mid = (x1 + x2) / 2.0
    bracket_w = max(12.0, x2 - x1)
    avail_total = max(36.0, right_bound - left_bound)
    # Keep text close to its own bracket width (allowing small breathing room when space exists)
    max_w = min(avail_total, max(bracket_w + 8.0, min(68.0, avail_total)))

    if cont_info:
        clean_disp = str(cont_info.get("clean_text", "")).strip()
        src_lines = [ln.strip() for ln in clean_disp.split("\n") if ln.strip()] or list(base_lines)
        star_s = cont_info.get("star_ascii", "*")
        mode = cont_info.get("mode", "star_ref")
        has_prev = bool(cont_info.get("has_prev"))
        has_next = bool(cont_info.get("has_next"))
        prev_r = str(cont_info.get("prev_row", "")).strip()
        next_r = str(cont_info.get("next_row", "")).strip()

        if mode == "star_only":
            short_txt = f"[{star_s}]"
            full_txt = " ".join(src_lines)
            if has_prev and has_next:
                full_cand = f"[{star_s}] {full_txt} [{star_s}]"
            elif has_next:
                full_cand = f"{full_txt} [{star_s}]"
            else:
                full_cand = f"[{star_s}] {full_txt}"
        else:
            if has_prev and has_next:
                short_txt = f"[{star_s}] FROM ROW {prev_r} / TO ROW {next_r}"
                full_cand = f"{' '.join(src_lines)} [{star_s} FROM ROW {prev_r} / CONT. ROW {next_r}]"
            elif has_next:
                short_txt = f"[{star_s}] CONT. IN ROW {next_r}"
                full_cand = f"{' '.join(src_lines)} [{star_s} CONT. IN ROW {next_r}]"
            else:
                short_txt = f"[{star_s}] CONT. FROM ROW {prev_r}"
                full_cand = f"{' '.join(src_lines)} [{star_s} CONT. FROM ROW {prev_r}]"

        full_wrapped = _wrap_cable_text_pt(full_cand, max_w, font_size=font_size)
        # If full text fits cleanly in <=2 lines inside the span, print full wrapped label;
        # otherwise (narrow continuation span) print concise symbol + "CONT. FROM ROW X" wrapped!
        if len(full_wrapped) <= 2:
            wrapped = full_wrapped
        else:
            wrapped = _wrap_cable_text_pt(short_txt, max_w, font_size=font_size)
    else:
        wrapped = []
        for ln in base_lines:
            wrapped.extend(_wrap_cable_text_pt(ln, max_w, font_size=font_size))
        if not wrapped:
            wrapped = list(base_lines)

    actual_w = max((_measure_pdf_text_width_pt(ln, font_size) for ln in wrapped), default=0.0)
    half_w = actual_w / 2.0
    text_x = x_mid
    if text_x - half_w < left_bound:
        text_x = left_bound + half_w
    if text_x + half_w > right_bound:
        text_x = right_bound - half_w
    if right_bound - left_bound < actual_w:
        text_x = (left_bound + right_bound) / 2.0
    return wrapped, text_x


def _star_polygon_points(cx: float, cy: float, r_outer: float = 3.1, r_inner: float = 1.35) -> List[Tuple[float, float]]:
    """Return 10 vertices of a crisp 5-point star centered at (cx, cy)."""
    pts = []
    for i in range(10):
        ang = math.radians(90.0 + i * 36.0)
        rad = r_outer if (i % 2 == 0) else r_inner
        pts.append((cx + rad * math.cos(ang), cy + rad * math.sin(ang)))
    return pts


def _draw_cable_continuity_marker_pdf(
    c: canvas.Canvas,
    x_edge: float,
    y_line: float,
    side: str,
    star_count: int,
):
    """Draw a dashed continuation stub + crisp filled 5-point vector star(s) at a split-cable bracket end."""
    direction = 1.0 if side == "right" else -1.0
    c.saveState()
    c.setStrokeColor(colors.black)
    c.setFillColor(colors.black)
    c.setLineWidth(0.75)
    c.setDash([2.0, 1.5])
    stub_len = 5.5
    c.line(x_edge, y_line, x_edge + direction * stub_len, y_line)
    c.setDash([])

    stars_to_draw = min(3, max(1, int(star_count)))
    r_out = 2.9 if stars_to_draw == 1 else (2.4 if stars_to_draw == 2 else 2.1)
    r_in = r_out * 0.44
    step = r_out * 2.05
    start_cx = x_edge + direction * (stub_len + r_out + 1.2)
    for idx_s in range(stars_to_draw):
        scx = start_cx + direction * (idx_s * step)
        pts = _star_polygon_points(scx, y_line, r_outer=r_out, r_inner=r_in)
        p = c.beginPath()
        p.moveTo(pts[0][0], pts[0][1])
        for px, py in pts[1:]:
            p.lineTo(px, py)
        p.close()
        c.drawPath(p, stroke=0, fill=1)
    if star_count > 3:
        lbl_x = start_cx + direction * (r_out + 4.5)
        c.setFont("Helvetica-Bold", 5.5)
        c.drawCentredString(lbl_x, y_line - 1.8, str(star_count))
    c.restoreState()


def _draw_cable_continuity_marker_dxf(
    msp,
    x_edge_pt: float,
    y_line_pt: float,
    side: str,
    star_count: int,
    x_off_mm: float = 0.0,
):
    """Draw continuation stub + vector 5-point star polyline(s) in DXF/DWG on BRACKETS layer."""
    direction = 1.0 if side == "right" else -1.0
    stub_len = 5.5
    _dxf_line(msp, x_edge_pt, y_line_pt, x_edge_pt + direction * 2.2, y_line_pt, "BRACKETS", x_off_mm)
    _dxf_line(msp, x_edge_pt + direction * 3.4, y_line_pt, x_edge_pt + direction * stub_len, y_line_pt, "BRACKETS", x_off_mm)

    stars_to_draw = min(3, max(1, int(star_count)))
    r_out = 2.9 if stars_to_draw == 1 else (2.4 if stars_to_draw == 2 else 2.1)
    r_in = r_out * 0.44
    step = r_out * 2.05
    start_cx = x_edge_pt + direction * (stub_len + r_out + 1.2)
    for idx_s in range(stars_to_draw):
        scx = start_cx + direction * (idx_s * step)
        pts_pt = _star_polygon_points(scx, y_line_pt, r_outer=r_out, r_inner=r_in)
        pts_mm = [(x_off_mm + px * PT_TO_MM, py * PT_TO_MM) for px, py in pts_pt]
        msp.add_lwpolyline(
            pts_mm,
            close=True,
            dxfattribs={"layer": "BRACKETS", "color": CAD_MONOCHROME_ACI},
        )
    if star_count > 3:
        _dxf_add_text(
            msp, str(star_count), start_cx + direction * (r_out + 4.5), y_line_pt,
            5.2, "TEXT_CABLE", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
        )


def compute_contiguous_spans(sorted_df: pd.DataFrame, field: str) -> List[Tuple[str, int, int]]:
    """Merge contiguous rows in a RowID that share the exact same non-empty string field."""
    spans: List[Tuple[str, int, int]] = []
    cur_val, span_s, span_e = "", None, None
    for _, r in sorted_df.iterrows():
        s = int(r["Start"])
        e = int(r["End"])
        if s <= 0 or e < s:
            continue
        val = str(r.get(field, "")).strip()
        if val and val == cur_val:
            span_e = e
        else:
            if cur_val and span_s is not None and span_e is not None:
                spans.append((cur_val, span_s, span_e))
            cur_val = val
            span_s, span_e = (s, e) if val else (None, None)
    if cur_val and span_s is not None and span_e is not None:
        spans.append((cur_val, span_s, span_e))
    return spans



# ---------------------------------------------------------------------------
# Central Version Control, GitHub Registry & Site Verification Engine
# ---------------------------------------------------------------------------
LOCAL_REGISTRY_DIR = os.path.join(BASE_DIR, "registry")
REGISTRY_INDEX_REL = "registry/drawings_registry.json"
DEFAULT_LOCAL_SSE_PIN = "1111"
DEFAULT_LOCAL_ASTE_PIN = "2222"
DEFAULT_LOCAL_PUBLISHER_PIN = "1234"
SIGNATURE_MODE_OPTIONS = [
    "DSC Digital Signature (USB Token)",
    "Signed Hard Copy (Scan & Upload to Drive)",
]


def _get_app_secret(key: str, default: str = "") -> str:
    """Safely read a secret from st.secrets or environment variables without raising if secrets.toml is absent."""
    try:
        secrets_obj = getattr(st, "secrets", None)
        if secrets_obj is not None and key in secrets_obj:
            val = secrets_obj[key]
            if val is not None and str(val).strip():
                return str(val).strip()
    except Exception:
        pass
    env_val = os.environ.get(key, "")
    if env_val and str(env_val).strip():
        return str(env_val).strip()
    return default


def _vc_github_config() -> Tuple[str, str, str, str]:
    """Return (github_token, github_repo, github_branch, app_public_url)."""
    token = _get_app_secret("GITHUB_TOKEN", "")
    repo = _get_app_secret("GITHUB_REPO", "").strip("/")
    branch = _get_app_secret("GITHUB_BRANCH", "main") or "main"
    public_url = _get_app_secret("APP_PUBLIC_URL", "").rstrip("/")
    return token, repo, branch, public_url


def _vc_is_github_configured() -> bool:
    token, repo, _, _ = _vc_github_config()
    return bool(token and repo and "/" in repo)



# ---------------------------------------------------------------------------
# Google Sheets + Apps Script Backend (Zero OAuth / Zero GitHub Token Setup)
# ---------------------------------------------------------------------------
def _gas_config() -> Tuple[str, str, str]:
    """Return (web_app_url, shared_secret, root_folder_name)."""
    url = _get_app_secret("APPS_SCRIPT_URL", "").strip()
    secret = _get_app_secret("APPS_SCRIPT_SECRET", "").strip()
    root_name = _get_app_secret("GDRIVE_ROOT_FOLDER_NAME", "CTR_Studio_Archive") or "CTR_Studio_Archive"
    return url, secret, root_name


def _gas_is_configured() -> bool:
    url, secret, _ = _gas_config()
    return bool(url and secret and url.lower().startswith("http"))


@st.cache_resource(show_spinner=False)
def _get_http_session():
    """Shared HTTP Keep-Alive session pool (eliminates repeated TLS handshakes to Google Apps Script)."""
    if not HAS_REQUESTS:
        return None
    sess = _requests.Session()
    sess.headers.update({
        "Content-Type": "application/json; charset=UTF-8",
        "Accept": "application/json",
        "User-Agent": "CTR-Studio-AppsScript/1.0",
    })
    return sess


def _gas_post_raw(
    url: str,
    secret: str,
    root_name: str,
    action: str,
    payload: Optional[Dict] = None,
    timeout: int = 45,
    http_sess=None,
) -> Tuple[Optional[Dict], str]:
    body_dict = dict(payload or {})
    body_dict["action"] = action
    body_dict["secret"] = secret
    body_dict.setdefault("root_folder_name", root_name)
    data_bytes = json.dumps(body_dict, ensure_ascii=False).encode("utf-8")

    if http_sess is False:
        sess = None
    elif http_sess is not None:
        sess = http_sess
    else:
        try:
            sess = _get_http_session()
        except Exception:
            sess = None
    if sess is not None:
        try:
            resp = sess.post(url, data=data_bytes, timeout=timeout, allow_redirects=True)
            if resp.status_code >= 400:
                return None, f"Apps Script HTTP {resp.status_code}: {resp.text[:220]}"
            raw_txt = (resp.text or "").strip()
        except Exception as exc:
            return None, f"Apps Script connection error: {exc}"
    else:
        req = urllib.request.Request(url, data=data_bytes, method="POST")
        req.add_header("Content-Type", "application/json; charset=UTF-8")
        req.add_header("Accept", "application/json")
        req.add_header("User-Agent", "CTR-Studio-AppsScript/1.0")
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw_txt = resp.read().decode("utf-8", errors="replace").strip()
        except urllib.error.HTTPError as e:
            err_txt = ""
            try:
                err_txt = e.read().decode("utf-8", errors="replace")
            except Exception:
                pass
            return None, f"Apps Script HTTP {e.code}: {err_txt[:220]}"
        except Exception as exc:
            return None, f"Apps Script connection error: {exc}"

    if not raw_txt:
        return None, "Apps Script returned an empty response."
    if raw_txt.startswith("<"):
        return None, (
            "Apps Script returned an HTML page instead of JSON. "
            "Verify the URL ends with `/exec` and deployment access is set to **Execute as: Me** and **Who has access: Anyone**."
        )
    try:
        parsed = json.loads(raw_txt)
    except Exception as exc:
        return None, f"Apps Script returned invalid JSON: {exc}"
    if not isinstance(parsed, dict):
        return None, "Apps Script returned non-object JSON."
    if not parsed.get("ok"):
        return None, str(parsed.get("error") or "Apps Script reported an error.")
    return parsed, ""


def _gas_post(action: str, payload: Optional[Dict] = None, timeout: int = 45) -> Tuple[Optional[Dict], str]:
    """Send an authenticated JSON POST to the Google Apps Script Web App (/exec) with HTTP Keep-Alive."""
    url, secret, root_name = _gas_config()
    if not (url and secret):
        return None, "APPS_SCRIPT_URL / APPS_SCRIPT_SECRET are not configured."
    return _gas_post_raw(url, secret, root_name, action, payload=payload, timeout=timeout)


@st.cache_data(ttl=45, show_spinner=False)
def _gas_cached_get_registry(url: str, root_name: str, stn_slug: str, full: bool) -> Tuple[Optional[Dict], str]:
    """Short-TTL shared cache for read-only get_registry calls (busted immediately on Refresh or any write)."""
    _, secret, _ = _gas_config()
    req_payload: Dict = {"full": True} if full else ({"station": stn_slug} if stn_slug else {})
    res, err = _gas_post_raw(url, secret, root_name, "get_registry", req_payload, timeout=35 if full else 25)
    return res, err


def _gas_test_connection() -> Tuple[bool, str, Dict]:
    res, err = _gas_post("ping", timeout=25)
    if not res:
        return False, err, {}
    who = f" as `{res.get('email')}`" if res.get("email") else ""
    st.session_state["_gas_last_meta"] = {
        "sheet_name": res.get("sheet_name", ""),
        "sheet_url": res.get("sheet_url", ""),
        "root_folder_name": res.get("root_folder_name", ""),
        "root_folder_url": res.get("root_folder_url", ""),
        "users_directory_url": res.get("users_directory_url", ""),
    }
    if isinstance(res.get("users_directory"), list):
        st.session_state["_vc_users_directory"] = list(res["users_directory"])
    return (
        True,
        f"Connected to Google Sheets & 5 TB Drive{who}. Sheet `{res.get('sheet_name', '')}` and folder `{res.get('root_folder_name', '')}` are ready.",
        res,
    )


def _gas_upload_binary(
    filename: str,
    raw_bytes: bytes,
    mime_type: str,
    folder_parts: List[str],
    replace_existing: bool = True,
    trash_file_ids: Optional[List[str]] = None,
    trash_filenames: Optional[List[str]] = None,
) -> Tuple[Optional[Dict], str]:
    clean_trash_ids = [str(x).strip() for x in (trash_file_ids or []) if str(x or "").strip()]
    clean_trash_names = [str(x).strip() for x in (trash_filenames or []) if str(x or "").strip()]
    res, err = _gas_post(
        "upload_file",
        {
            "filename": filename,
            "mime_type": mime_type,
            "folder_parts": folder_parts,
            "replace_existing": bool(replace_existing),
            "trash_file_ids": clean_trash_ids,
            "trash_filenames": clean_trash_names,
            "content_b64": base64.b64encode(raw_bytes).decode("ascii"),
        },
        timeout=60,
    )
    if not res or not res.get("id"):
        return None, err or "Apps Script file upload failed."
    return {
        "id": str(res["id"]),
        "name": str(res.get("name", filename)),
        "webViewLink": str(res.get("webViewLink", f"https://drive.google.com/file/d/{res['id']}/view")),
        "trashed_count": int(res.get("trashed_count", 0) or 0),
    }, ""


def _gas_download_file(drive_file_id: str) -> Tuple[Optional[bytes], str]:
    fid = str(drive_file_id or "").strip()
    if not fid:
        return None, "Empty Google Drive file ID."
    res, err = _gas_post("download_file", {"file_id": fid}, timeout=45)
    if not res or not res.get("content_b64"):
        return None, err or "Apps Script download returned empty content."
    try:
        return base64.b64decode(res["content_b64"]), ""
    except Exception as exc:
        return None, f"Failed to decode downloaded file: {exc}"


# ---------------------------------------------------------------------------
# Personal 5 TB Google Drive Connector (OAuth 2.0 Refresh Token, drive.file)
# ---------------------------------------------------------------------------
GDRIVE_TOKEN_URL = "https://oauth2.googleapis.com/token"
GDRIVE_FILES_URL = "https://www.googleapis.com/drive/v3/files"
GDRIVE_UPLOAD_URL = "https://www.googleapis.com/upload/drive/v3/files"
GDRIVE_ABOUT_URL = "https://www.googleapis.com/drive/v3/about"


def _gdrive_config() -> Tuple[str, str, str, str]:
    """Return (client_id, client_secret, refresh_token, root_folder_name)."""
    cid = _get_app_secret("GDRIVE_CLIENT_ID", "")
    csec = _get_app_secret("GDRIVE_CLIENT_SECRET", "")
    rtok = _get_app_secret("GDRIVE_REFRESH_TOKEN", "")
    root_name = _get_app_secret("GDRIVE_ROOT_FOLDER_NAME", "CTR_Studio_Archive") or "CTR_Studio_Archive"
    return cid, csec, rtok, root_name


def _gdrive_is_configured() -> bool:
    cid, csec, rtok, _ = _gdrive_config()
    return bool(cid and csec and rtok)


def _gdrive_get_access_token(force_refresh: bool = False) -> Tuple[Optional[str], str]:
    """Exchange stored OAuth2 refresh token for a short-lived Google Drive access token."""
    cid, csec, rtok, _ = _gdrive_config()
    if not (cid and csec and rtok):
        return None, "Google Drive OAuth secrets are not configured."

    now_ts = time.time()
    cached = st.session_state.get("_gdrive_token_cache")
    if (
        not force_refresh
        and isinstance(cached, dict)
        and cached.get("rtok_fp") == hashlib.md5(rtok.encode("utf-8")).hexdigest()
        and cached.get("access_token")
        and float(cached.get("expires_at", 0)) > now_ts + 90.0
    ):
        return str(cached["access_token"]), ""

    form_data = urllib.parse.urlencode({
        "client_id": cid,
        "client_secret": csec,
        "refresh_token": rtok,
        "grant_type": "refresh_token",
    }).encode("utf-8")
    req = urllib.request.Request(GDRIVE_TOKEN_URL, data=form_data, method="POST")
    req.add_header("Content-Type", "application/x-www-form-urlencoded")
    req.add_header("User-Agent", "CTR-Studio-HybridDrive/1.0")
    try:
        with urllib.request.urlopen(req, timeout=18) as resp:
            payload = json.loads(resp.read().decode("utf-8", errors="replace"))
        tok = str(payload.get("access_token", "")).strip()
        exp_in = int(payload.get("expires_in", 3600) or 3600)
        if not tok:
            return None, "Google OAuth response did not include an access_token."
        st.session_state["_gdrive_token_cache"] = {
            "rtok_fp": hashlib.md5(rtok.encode("utf-8")).hexdigest(),
            "access_token": tok,
            "expires_at": now_ts + max(300, exp_in),
        }
        return tok, ""
    except urllib.error.HTTPError as e:
        body = ""
        try:
            body = e.read().decode("utf-8", errors="replace")
        except Exception:
            pass
        if "invalid_grant" in body.lower():
            return None, (
                "Google Drive refresh token expired or was revoked (`invalid_grant`). "
                "Ensure your Google Cloud OAuth Consent Screen is set to **In Production**, "
                "then re-run `get_gdrive_token.py` and update `GDRIVE_REFRESH_TOKEN`."
            )
        return None, f"Google OAuth HTTP {e.code}: {body[:220]}"
    except Exception as exc:
        return None, f"Google OAuth connection error: {exc}"


def _gdrive_escape_q(val: str) -> str:
    return str(val or "").replace("\\", "\\\\").replace("'", "\\'")


def _gdrive_json_request(
    method: str,
    url: str,
    access_token: str,
    body_obj: Optional[Dict] = None,
    timeout: int = 20,
) -> Tuple[int, Optional[Dict], str]:
    data_bytes = json.dumps(body_obj).encode("utf-8") if body_obj is not None else None
    req = urllib.request.Request(url, data=data_bytes, method=method.upper())
    req.add_header("Authorization", f"Bearer {access_token}")
    req.add_header("Accept", "application/json")
    req.add_header("User-Agent", "CTR-Studio-HybridDrive/1.0")
    if data_bytes is not None:
        req.add_header("Content-Type", "application/json; charset=UTF-8")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            txt = resp.read().decode("utf-8", errors="replace")
            return resp.status, (json.loads(txt) if txt.strip() else {}), ""
    except urllib.error.HTTPError as e:
        err_txt = ""
        try:
            err_txt = e.read().decode("utf-8", errors="replace")
        except Exception:
            pass
        return e.code, None, f"Google Drive HTTP {e.code}: {err_txt[:240]}"
    except Exception as exc:
        return 0, None, f"Google Drive request error: {exc}"


def _gdrive_find_or_create_folder(
    folder_name: str,
    parent_id: Optional[str],
    access_token: str,
) -> Tuple[Optional[str], str]:
    clean_name = str(folder_name or "").strip() or "CTR_Studio_Archive"
    cache_key = (parent_id or "root", clean_name)
    fcache = st.session_state.setdefault("_gdrive_folder_cache", {})
    if cache_key in fcache:
        return fcache[cache_key], ""

    parent_clause = f"'{_gdrive_escape_q(parent_id)}' in parents" if parent_id else "'root' in parents"
    q_str = (
        f"mimeType='application/vnd.google-apps.folder' "
        f"and name='{_gdrive_escape_q(clean_name)}' "
        f"and {parent_clause} and trashed=false"
    )
    list_url = f"{GDRIVE_FILES_URL}?q={urllib.parse.quote(q_str)}&fields=files(id,name)&pageSize=5"
    status, data, err = _gdrive_json_request("GET", list_url, access_token)
    if status == 200 and isinstance(data, dict) and data.get("files"):
        fid = str(data["files"][0]["id"])
        fcache[cache_key] = fid
        return fid, ""
    if status != 200 and err:
        return None, err

    create_body: Dict = {
        "name": clean_name,
        "mimeType": "application/vnd.google-apps.folder",
    }
    if parent_id:
        create_body["parents"] = [parent_id]
    c_status, c_data, c_err = _gdrive_json_request(
        "POST",
        f"{GDRIVE_FILES_URL}?fields=id,name,webViewLink",
        access_token,
        body_obj=create_body,
    )
    if c_status in (200, 201) and isinstance(c_data, dict) and c_data.get("id"):
        fid = str(c_data["id"])
        fcache[cache_key] = fid
        return fid, ""
    return None, c_err or f"Could not create Google Drive folder '{clean_name}'."


def _gdrive_ensure_folder_path(parts: List[str], access_token: str) -> Tuple[Optional[str], str]:
    parent_id: Optional[str] = None
    for part in parts:
        clean_p = str(part or "").strip()
        if not clean_p:
            continue
        parent_id, err = _gdrive_find_or_create_folder(clean_p, parent_id, access_token)
        if not parent_id:
            return None, err
    return parent_id, ""


def _gdrive_upload_binary(
    filename: str,
    raw_bytes: bytes,
    mime_type: str,
    folder_parts: List[str],
    replace_existing: bool = True,
) -> Tuple[Optional[Dict], str]:
    """Upload binary file (PDF / Excel) into nested Google Drive folders using multipart/related."""
    tok, tok_err = _gdrive_get_access_token()
    if not tok:
        return None, tok_err

    folder_id, f_err = _gdrive_ensure_folder_path(folder_parts, tok)
    if not folder_id:
        return None, f_err

    existing_id = None
    if replace_existing:
        q_str = (
            f"name='{_gdrive_escape_q(filename)}' "
            f"and '{_gdrive_escape_q(folder_id)}' in parents and trashed=false"
        )
        list_url = f"{GDRIVE_FILES_URL}?q={urllib.parse.quote(q_str)}&fields=files(id,name)&pageSize=5"
        st_l, d_l, _ = _gdrive_json_request("GET", list_url, tok)
        if st_l == 200 and isinstance(d_l, dict) and d_l.get("files"):
            existing_id = str(d_l["files"][0]["id"])

    boundary = f"CTRStudioBoundary{uuid.uuid4().hex}"
    meta_dict: Dict = {"name": filename}
    if not existing_id:
        meta_dict["parents"] = [folder_id]

    meta_json = json.dumps(meta_dict, ensure_ascii=False).encode("utf-8")
    body = (
        f"--{boundary}\r\n"
        f"Content-Type: application/json; charset=UTF-8\r\n\r\n"
    ).encode("utf-8") + meta_json + (
        f"\r\n--{boundary}\r\n"
        f"Content-Type: {mime_type}\r\n\r\n"
    ).encode("utf-8") + raw_bytes + f"\r\n--{boundary}--\r\n".encode("utf-8")

    if existing_id:
        up_url = f"{GDRIVE_UPLOAD_URL}/{urllib.parse.quote(existing_id)}?uploadType=multipart&fields=id,name,webViewLink"
        method = "PATCH"
    else:
        up_url = f"{GDRIVE_UPLOAD_URL}?uploadType=multipart&fields=id,name,webViewLink"
        method = "POST"

    req = urllib.request.Request(up_url, data=body, method=method)
    req.add_header("Authorization", f"Bearer {tok}")
    req.add_header("Content-Type", f"multipart/related; boundary={boundary}")
    req.add_header("Content-Length", str(len(body)))
    req.add_header("User-Agent", "CTR-Studio-HybridDrive/1.0")
    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            res = json.loads(resp.read().decode("utf-8", errors="replace"))
        if res.get("id"):
            if not res.get("webViewLink"):
                res["webViewLink"] = f"https://drive.google.com/file/d/{res['id']}/view"
            return res, ""
        return None, "Google Drive upload returned no file ID."
    except urllib.error.HTTPError as e:
        err_txt = ""
        try:
            err_txt = e.read().decode("utf-8", errors="replace")
        except Exception:
            pass
        return None, f"Google Drive upload HTTP {e.code}: {err_txt[:240]}"
    except Exception as exc:
        return None, f"Google Drive upload error: {exc}"


def _gdrive_download_file(drive_file_id: str) -> Tuple[Optional[bytes], str]:
    """Stream binary bytes from personal Google Drive using stored OAuth2 refresh token."""
    fid = str(drive_file_id or "").strip()
    if not fid:
        return None, "Empty Google Drive file reference."
    tok, tok_err = _gdrive_get_access_token()
    if not tok:
        return None, tok_err
    dl_url = f"{GDRIVE_FILES_URL}/{urllib.parse.quote(fid)}?alt=media"
    req = urllib.request.Request(dl_url, method="GET")
    req.add_header("Authorization", f"Bearer {tok}")
    req.add_header("User-Agent", "CTR-Studio-HybridDrive/1.0")
    try:
        with urllib.request.urlopen(req, timeout=35) as resp:
            return resp.read(), ""
    except urllib.error.HTTPError as e:
        err_txt = ""
        try:
            err_txt = e.read().decode("utf-8", errors="replace")
        except Exception:
            pass
        return None, f"Google Drive download HTTP {e.code}: {err_txt[:220]}"
    except Exception as exc:
        return None, f"Google Drive download error: {exc}"


def _gdrive_trash_file(drive_file_id: str) -> Tuple[bool, str]:
    """Move a Google Drive file to Trash via OAuth2 Drive API v3 (Option 2 cleanup)."""
    fid = str(drive_file_id or "").strip()
    if not fid:
        return False, ""
    tok, tok_err = _gdrive_get_access_token()
    if not tok:
        return False, tok_err
    url = f"{GDRIVE_FILES_URL}/{urllib.parse.quote(fid)}"
    status, _, err = _gdrive_json_request("PATCH", url, tok, body_obj={"trashed": True})
    if status in (200, 204):
        return True, ""
    return False, err or f"Unable to trash Drive file {fid}."


def _gdrive_test_connection() -> Tuple[bool, str]:
    """Verify personal Google Drive OAuth2 credentials and ensure root archive folder exists."""
    tok, err = _gdrive_get_access_token(force_refresh=True)
    if not tok:
        return False, err
    _, _, _, root_name = _gdrive_config()
    fid, f_err = _gdrive_find_or_create_folder(root_name, None, tok)
    if not fid:
        return False, f_err

    # Read account email & quota if permitted
    about_url = f"{GDRIVE_ABOUT_URL}?fields=user(emailAddress),storageQuota(limit,usage)"
    st_a, d_a, _ = _gdrive_json_request("GET", about_url, tok)
    if st_a == 200 and isinstance(d_a, dict):
        email = (d_a.get("user") or {}).get("emailAddress", "")
        quota = d_a.get("storageQuota") or {}
        try:
            lim_gb = int(quota.get("limit", 0)) / (1024 ** 3)
            use_gb = int(quota.get("usage", 0)) / (1024 ** 3)
            quota_txt = f" ({use_gb:.1f} GB / {lim_gb:.0f} GB used)" if lim_gb > 0 else ""
        except Exception:
            quota_txt = ""
        who = f" as `{email}`" if email else ""
        return True, f"Connected to Google Drive{who}{quota_txt}. Archive folder `{root_name}` is ready."
    return True, f"Connected to Google Drive. Archive folder `{root_name}` is ready."


def _gdrive_drawing_folder_parts(meta: Dict[str, str]) -> List[str]:
    _, _, _, root_name = _gdrive_config()
    rly = _vc_safe_slug(meta.get("RAILWAY", "RLY"))
    div = _vc_safe_slug(meta.get("DIVISION", "DIV"))
    stn = _vc_safe_slug(meta.get("STATION", "GENERAL")).upper()
    loc = _vc_safe_slug(meta.get("LOCATION", "GENERAL")).upper()
    return [root_name, f"{rly}_{div}", stn, loc]


def _vc_fetch_revision_pdf_direct(
    rev_rec: Optional[Dict],
    prefer: str = "signed",
    gas_cfg: Tuple[str, str, str] = ("", "", ""),
    http_sess=False,
) -> bytes:
    """Thread-safe PDF fetcher for deferred st.download_button callables (zero st.session_state / st.secrets calls)."""
    if not rev_rec:
        return b""
    gas_url, gas_secret, gas_root = gas_cfg
    gas_ok = bool(gas_url and gas_secret and gas_url.lower().startswith("http"))
    order = (
        ["signed", "approved"] if prefer == "signed"
        else (["approved"] if prefer == "approved" else ["signed"])
    )
    for kind in order:
        gid = str(rev_rec.get("drive_signed_file_id" if kind == "signed" else "drive_approved_file_id", "")).strip()
        if gid and gas_ok:
            res, _ = _gas_post_raw(
                gas_url, gas_secret, gas_root, "download_file", {"file_id": gid}, timeout=45, http_sess=http_sess
            )
            if res and res.get("content_b64"):
                try:
                    return base64.b64decode(res["content_b64"])
                except Exception:
                    pass
        rel = str(rev_rec.get("signed_pdf_path" if kind == "signed" else "approved_pdf_path", "")).strip().replace("\\", "/").lstrip("/")
        if rel:
            if gas_ok:
                res, _ = _gas_post_raw(
                    gas_url, gas_secret, gas_root, "read_registry_file", {"rel_path": rel}, timeout=35, http_sess=http_sess
                )
                if res and res.get("found") and res.get("content_b64"):
                    try:
                        return base64.b64decode(res["content_b64"])
                    except Exception:
                        pass
            else:
                local_full = os.path.join(BASE_DIR, rel)
                if os.path.isfile(local_full):
                    try:
                        with open(local_full, "rb") as f:
                            return f.read()
                    except Exception:
                        pass
    return b""


def _vc_fetch_revision_pdf(rev_rec: Optional[Dict], prefer: str = "signed") -> Tuple[Optional[bytes], str, str]:
    """Fetch archived PDF bytes from Google Drive (Hybrid) or GitHub/local fallback.

    prefer='signed' tries signed copy first, then approved copy.
    prefer='approved' fetches the generated approved copy only.
    prefer='signed_only' fetches the signed copy only.
    Returns (bytes_or_none, filename, error_msg).
    """
    if not rev_rec:
        return None, "", "No revision record provided."

    order = (
        ["signed", "approved"] if prefer == "signed"
        else (["approved"] if prefer == "approved" else ["signed"])
    )
    last_err = ""
    for kind in order:
        if kind == "signed":
            gid = str(rev_rec.get("drive_signed_file_id", "")).strip()
            gname = str(rev_rec.get("signed_pdf_name", "")).strip() or f"CTR_{rev_rec.get('rev', 'REV')}_SIGNED.pdf"
            if gid:
                if _gas_is_configured():
                    data, err = _gas_download_file(gid)
                else:
                    data, err = _gdrive_download_file(gid)
                if data:
                    return data, gname, ""
                last_err = err
            rel = str(rev_rec.get("signed_pdf_path", "")).strip()
            if rel:
                data, _, err = _vc_read_file_bytes(rel)
                if data:
                    return data, os.path.basename(rel), ""
                last_err = err
        else:
            gid = str(rev_rec.get("drive_approved_file_id", "")).strip()
            gname = str(rev_rec.get("approved_pdf_name", "")).strip() or f"CTR_{rev_rec.get('rev', 'REV')}_APPROVED.pdf"
            if gid:
                if _gas_is_configured():
                    data, err = _gas_download_file(gid)
                else:
                    data, err = _gdrive_download_file(gid)
                if data:
                    return data, gname, ""
                last_err = err
            rel = str(rev_rec.get("approved_pdf_path", "")).strip()
            if rel:
                data, _, err = _vc_read_file_bytes(rel)
                if data:
                    return data, os.path.basename(rel), ""
                last_err = err

    return None, "", last_err or "No archived PDF available for this revision."




# ---------------------------------------------------------------------------
# In-App e-Signature Engine (Private Vault + Ink Cleanup + Typed/Draw Support)
# ---------------------------------------------------------------------------
def _vc_sig_key(role: str, designation: str) -> str:
    r_u = vc_normalize_role(role) or _vc_safe_slug(role or "USER").upper()
    d_s = _vc_safe_slug(designation or "DEFAULT").upper()
    return f"{r_u}_{d_s}"


def _clean_signature_image_bytes(raw_bytes: bytes, ink_rgb: Tuple[int, int, int] = (15, 36, 84)) -> bytes:
    """Clean any uploaded/drawn signature photo into a compact, crisp transparent PNG (max 320x100 px)."""
    with Image.open(io.BytesIO(raw_bytes)) as src_im:
        rgba = src_im.convert("RGBA")
        # Normalize dark-mode screenshots if needed
        if _is_dark_background(rgba):
            r_c, g_c, b_c, a_c = rgba.split()
            inv_lut = [255 if v <= 55 else int(round((255 - v) * 255.0 / 200.0)) for v in range(256)]
            rgba = Image.merge("RGBA", (r_c.point(inv_lut), g_c.point(inv_lut), b_c.point(inv_lut), a_c))

        w, h = rgba.size
        # Downscale huge mobile camera photos before thresholding so cleanup is instant
        if max(w, h) > 1200:
            scale = 1200.0 / float(max(w, h))
            rgba = rgba.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)
            w, h = rgba.size

        if HAS_NUMPY:
            arr = np.asarray(rgba, dtype=np.int32)
            r_a, g_a, b_a, a_a = arr[:, :, 0], arr[:, :, 1], arr[:, :, 2], arr[:, :, 3]
            lum = (77 * r_a + 150 * g_a + 29 * b_a) >> 8
            # Adaptive paper background threshold (85th percentile of opaque pixels)
            opaque_lum = lum[a_a >= 120]
            bg_lum = int(np.percentile(opaque_lum, 85)) if opaque_lum.size > 20 else 255
            bg_lum = max(170, min(255, bg_lum))
            # Ink strength relative to paper background
            ink = np.clip(((bg_lum - lum) * 255) // max(35, bg_lum - 75), 0, 255)
            # Also capture blue/colored pen ink cleanly even if lightness is moderate
            max_rgb = np.maximum(np.maximum(r_a, g_a), b_a)
            min_rgb = np.minimum(np.minimum(r_a, g_a), b_a)
            chroma_ink = np.clip((max_rgb - min_rgb - 18) * 3, 0, 255)
            raw_alpha = np.maximum(ink, chroma_ink)
            raw_alpha = np.where(a_a < 255, (raw_alpha * a_a) // 255, raw_alpha)
            raw_alpha = np.where(raw_alpha < 38, 0, np.clip((raw_alpha - 32) * 255 // 140, 0, 255))
            alpha_img = Image.fromarray(raw_alpha.astype(np.uint8), mode="L")
        else:
            r_ch, g_ch, b_ch, a_ch = rgba.split()
            rb, gb, bb, ab = r_ch.tobytes(), g_ch.tobytes(), b_ch.tobytes(), a_ch.tobytes()
            out_a = bytearray(w * h)
            for i in range(w * h):
                a = ab[i]
                if a < 18:
                    continue
                lum = (77 * rb[i] + 150 * gb[i] + 29 * bb[i]) >> 8
                ink = max(0, min(255, ((235 - lum) * 255) // 135))
                if a < 255:
                    ink = (ink * a) // 255
                out_a[i] = 0 if ink < 38 else min(255, ((ink - 32) * 255) // 140)
            alpha_img = Image.frombytes("L", (w, h), bytes(out_a))

        bbox = alpha_img.getbbox()
        if bbox is None:
            raise ValueError("No visible signature strokes were detected in the image.")
        x0, y0, x1, y1 = bbox
        pad = 6
        alpha_img = alpha_img.crop((max(0, x0 - pad), max(0, y0 - pad), min(w, x1 + pad), min(h, y1 + pad)))

        # Resize neatly to max 320x100 px so every saved PNG stays tiny (~3-8 KB) and sharp on A3
        aw, ah = alpha_img.size
        ratio = min(320.0 / max(1, aw), 100.0 / max(1, ah), 1.0)
        if ratio < 1.0:
            alpha_img = alpha_img.resize((max(1, int(round(aw * ratio))), max(1, int(round(ah * ratio)))), Image.Resampling.LANCZOS)

        # Mild stroke boost if strokes are very thin
        hist = alpha_img.histogram()
        if sum(hist[128:]) < (alpha_img.width * alpha_img.height * 0.04):
            alpha_img = alpha_img.filter(ImageFilter.MaxFilter(3))

        r_out = Image.new("L", alpha_img.size, int(ink_rgb[0]))
        g_out = Image.new("L", alpha_img.size, int(ink_rgb[1]))
        b_out = Image.new("L", alpha_img.size, int(ink_rgb[2]))
        final_im = Image.merge("RGBA", (r_out, g_out, b_out, alpha_img))
        buf = io.BytesIO()
        final_im.save(buf, format="PNG", optimize=True)
        return buf.getvalue()


def _generate_typed_signature_png(name_text: str, ink_rgb: Tuple[int, int, int] = (15, 36, 84)) -> bytes:
    """Generate a crisp italic calligraphic-style ink signature PNG from an officer's name/initials."""
    clean = str(name_text or "").strip()[:32] or "Signed"
    # Preferred path: ReportLab Standard Times-BoldItalic + calligraphic flourish rendered via pypdfium2
    if HAS_PYPDFIUM2:
        try:
            pdf_buf = io.BytesIO()
            pw, ph = 240.0, 72.0
            cv = canvas.Canvas(pdf_buf, pagesize=(pw, ph))
            cv.setFillColorRGB(ink_rgb[0] / 255.0, ink_rgb[1] / 255.0, ink_rgb[2] / 255.0)
            cv.setStrokeColorRGB(ink_rgb[0] / 255.0, ink_rgb[1] / 255.0, ink_rgb[2] / 255.0)
            fsize = 28.0
            while fsize > 14.0 and _measure_pdf_text_width_pt(clean, fsize, "Times-BoldItalic") > (pw - 24.0):
                fsize -= 1.5
            tw = _measure_pdf_text_width_pt(clean, fsize, "Times-BoldItalic")
            cv.setFont("Times-BoldItalic", fsize)
            cv.drawCentredString(pw / 2.0, 26.0, clean)
            # Subtle sweeping calligraphic underline
            x_l = max(12.0, (pw - tw) / 2.0 - 6.0)
            x_r = min(pw - 12.0, (pw + tw) / 2.0 + 10.0)
            cv.setLineWidth(1.5)
            p_obj = cv.beginPath()
            p_obj.moveTo(x_l, 17.0)
            p_obj.curveTo(x_l + (x_r - x_l) * 0.35, 22.5, x_l + (x_r - x_l) * 0.72, 13.0, x_r, 18.5)
            cv.drawPath(p_obj, stroke=1, fill=0)
            cv.save()
            imgs = render_pdf_preview_images(pdf_buf.getvalue(), scale=2.0)
            if imgs:
                raw_buf = io.BytesIO()
                imgs[0].save(raw_buf, format="PNG")
                return _clean_signature_image_bytes(raw_buf.getvalue(), ink_rgb=ink_rgb)
        except Exception:
            pass

    # Fallback: Pillow drawing with system italic font
    from PIL import ImageDraw, ImageFont
    im = Image.new("RGBA", (360, 110), (255, 255, 255, 0))
    dr = ImageDraw.Draw(im)
    font_obj = None
    for fp in (
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-BoldItalic.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf",
        "/usr/share/fonts/truetype/freefont/FreeSerifBoldItalic.ttf",
        "C:/Windows/Fonts/georgiai.ttf",
        "C:/Windows/Fonts/timesbi.ttf",
    ):
        if os.path.isfile(fp):
            try:
                font_obj = ImageFont.truetype(fp, 38)
                break
            except Exception:
                pass
    if font_obj is None:
        font_obj = ImageFont.load_default()
    dr.text((18, 22), clean, fill=(ink_rgb[0], ink_rgb[1], ink_rgb[2], 255), font=font_obj)
    dr.line([(16, 76), (320, 72)], fill=(ink_rgb[0], ink_rgb[1], ink_rgb[2], 255), width=3)
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return _clean_signature_image_bytes(buf.getvalue(), ink_rgb=ink_rgb)


def vc_save_user_signature(role: str, designation: str, png_bytes: bytes) -> Tuple[bool, str]:
    """Save officer's cleaned transparent e-Signature PNG privately to Google Drive / registry."""
    if not png_bytes:
        return False, "Signature image is empty."
    skey = _vc_sig_key(role, designation)
    b64_str = base64.b64encode(png_bytes).decode("ascii")
    rel_path = f"registry/signatures/{skey}.png"

    if _gas_is_configured():
        res, err = _gas_post(
            "save_user_signature",
            {"role": vc_normalize_role(role), "designation": designation, "sig_key": skey, "content_b64": b64_str},
            timeout=30,
        )
        if res and res.get("ok"):
            st.session_state.setdefault("_vc_user_sig_cache", {})[skey] = b64_str
            return True, "Saved your private e-Signature securely to Google Drive."
        if err and "Unknown action" not in err:
            return False, f"Could not save signature to Drive: {err}"
        # Seamless fallback for older Apps Script deployment
        ok_w, msg_w = _vc_write_file_bytes(rel_path, png_bytes, f"Save signature {skey}")
        if ok_w:
            st.session_state.setdefault("_vc_user_sig_cache", {})[skey] = b64_str
            return True, "Saved your e-Signature to Drive registry."
        return False, msg_w

    ok_w, msg_w = _vc_write_file_bytes(rel_path, png_bytes, f"Save signature {skey}")
    if ok_w:
        st.session_state.setdefault("_vc_user_sig_cache", {})[skey] = b64_str
        return True, "Saved your e-Signature."
    return False, msg_w


def vc_load_user_signature(role: str, designation: str, force_refresh: bool = False) -> Tuple[Optional[str], str]:
    """Load officer's saved e-Signature base64 PNG (session-cached; returns (b64_or_none, err))."""
    skey = _vc_sig_key(role, designation)
    scache = st.session_state.setdefault("_vc_user_sig_cache", {})
    if not force_refresh and skey in scache:
        return (scache[skey] or None), ""

    rel_path = f"registry/signatures/{skey}.png"
    if _gas_is_configured():
        res, err = _gas_post(
            "get_user_signature",
            {"role": vc_normalize_role(role), "designation": designation, "sig_key": skey},
            timeout=25,
        )
        if res and res.get("ok"):
            b64 = str(res.get("content_b64", "") or "").strip() if res.get("found") else ""
            scache[skey] = b64
            return (b64 or None), ""
        if err and "Unknown action" not in err:
            return None, err

    raw, _, r_err = _vc_read_file_bytes(rel_path)
    if raw:
        b64 = base64.b64encode(raw).decode("ascii")
        scache[skey] = b64
        return b64, ""
    if not r_err:
        scache[skey] = ""
    return None, r_err


def vc_delete_user_signature(role: str, designation: str) -> Tuple[bool, str]:
    """Remove officer's saved e-Signature from private vault."""
    skey = _vc_sig_key(role, designation)
    rel_path = f"registry/signatures/{skey}.png"
    scache = st.session_state.setdefault("_vc_user_sig_cache", {})
    if _gas_is_configured():
        res, err = _gas_post(
            "delete_user_signature",
            {"role": vc_normalize_role(role), "designation": designation, "sig_key": skey},
            timeout=25,
        )
        if res and res.get("ok"):
            scache[skey] = ""
            return True, "Removed saved e-Signature."
        if err and "Unknown action" not in err:
            return False, err
    ok_d, msg_d = _vc_delete_file_bytes(rel_path, f"Delete signature {skey}")
    scache[skey] = ""
    return ok_d, ("Removed saved e-Signature." if ok_d else msg_d)


def _vc_strip_sig_images(sigs: Optional[Dict]) -> Dict:
    """Return lightweight metadata-only copy of signatures dict (keeps station registry JSON compact)."""
    out = {}
    for k, v in (sigs or {}).items():
        if isinstance(v, dict):
            out[k] = {
                "by": str(v.get("by", "")).strip(),
                "at": str(v.get("at", "")).strip(),
                "date": str(v.get("date", "")).strip(),
                "mode": str(v.get("mode", "")).strip(),
                "has_img": bool(v.get("sig_b64") or v.get("has_img")),
            }
    return out


def _vc_get_verified_pdf_bytes(
    entry: Optional[Dict],
    rev_rec: Optional[Dict] = None,
    pending_wf: Optional[Dict] = None,
    symbol_library: Optional[Dict[str, Image.Image]] = None,
    auto_match_keys: Optional[List[str]] = None,
) -> Tuple[Optional[bytes], str, str]:
    """Fetch archived PDF for a verified revision, or reconstruct exact A3 PDF from its immutable snapshot."""
    if rev_rec:
        data, fname, err = _vc_fetch_revision_pdf_cached(rev_rec, prefer="signed")
        if data:
            has_sig = bool(rev_rec.get("drive_signed_file_id") or rev_rec.get("signed_pdf_path"))
            return data, fname, ("Archived Signed A3 PDF" if has_sig else "Archived Approved A3 PDF")

    # Fallback: reconstruct exact A3 PDF from immutable snapshot (works for PENDING_WORKFLOW & snapshot-only revs)
    snap_path = ""
    snap_fid = ""
    if rev_rec:
        snap_path = str(rev_rec.get("snapshot_path", "") or "").strip()
        snap_fid = str(rev_rec.get("snapshot_file_id", "") or "").strip()
    elif pending_wf:
        snap_path = str(pending_wf.get("snapshot_path", "") or "").strip()
        snap_fid = str(pending_wf.get("snapshot_file_id", "") or "").strip()

    if not (snap_path or snap_fid):
        return None, "", "No archived PDF or snapshot available for this revision."

    snap_data, snap_err = vc_load_snapshot(snap_path, snap_fid)
    if not snap_data:
        return None, "", snap_err or "Could not load drawing snapshot."

    s_meta = dict(DEFAULT_META)
    s_meta.update(snap_data.get("meta") or {})
    s_df = normalize_editor_df(pd.DataFrame(snap_data.get("rows", []), columns=TERMINAL_COLUMNS))
    s_alts = list(snap_data.get("alterations") or [])
    rs = snap_data.get("render_settings") or {}
    s_place = str(rs.get("symbol_placement", "replace"))
    s_grp = str(rs.get("group_style", "detached_bracket"))
    s_scale = float(rs.get("symbol_scale", 1.35))
    s_pins = bool(rs.get("show_symbol_pin_nums", False))
    s_adjs = {}
    for sk, sv in (rs.get("symbol_adjustments") or {}).items():
        pts = str(sk).split("|")
        if len(pts) == 3:
            try:
                s_adjs[(0, pts[0], int(pts[1]), int(pts[2]))] = dict(sv)
            except Exception:
                pass

    stn_name = str(s_meta.get("STATION", "") or (entry or {}).get("station", "GENERAL")).strip()
    loc_name = str(s_meta.get("LOCATION", "") or (entry or {}).get("location", "GENERAL")).strip()
    sh_no = str(s_meta.get("SHEET", "") or (entry or {}).get("sheet", "001")).strip()
    drg_no = str(s_meta.get("DRG_NO", "") or (entry or {}).get("drg_no", "")).strip()
    dkey = _vc_drawing_key(stn_name, loc_name, sh_no)

    if rev_rec:
        st_u = str(rev_rec.get("status", "APPROVED")).upper()
        rev_lbl = str(rev_rec.get("rev", "R00"))
        sh_hash = str(rev_rec.get("short_hash", "") or snap_data.get("short_hash", "")).upper()
        fl_hash = str(rev_rec.get("full_hash", "") or snap_data.get("full_hash", "")).upper()
        app_at = str(rev_rec.get("approved_at", "") or snap_data.get("approved_at", ""))
        app_by = str(rev_rec.get("approved_by", "") or snap_data.get("approved_by", ""))
        sigs_use = dict(snap_data.get("signatures") or rev_rec.get("signatures") or {})
        show_wm = False
    else:
        pw = pending_wf or {}
        st_u = str(pw.get("stage", "PENDING_ASTE")).upper()
        rev_lbl = str(pw.get("target_rev", "") or snap_data.get("target_rev", "R00"))
        sh_hash = str(pw.get("draft_short_hash", "") or snap_data.get("draft_short_hash", "")).upper()
        fl_hash = str(pw.get("draft_full_hash", "") or snap_data.get("draft_full_hash", "")).upper()
        app_at = ""
        app_by = ""
        sigs_use = dict(pw.get("signatures") or snap_data.get("signatures") or {})
        show_wm = False

    _, _, _, public_url = _vc_github_config()
    if public_url:
        q_qr = urllib.parse.urlencode({
            "verify": dkey, "stn": stn_name, "loc": loc_name,
            "sh": sh_no, "drg": drg_no, "rev": rev_lbl, "hash": sh_hash,
        })
        qr_payload = f"{public_url}/?{q_qr}"
    else:
        qr_payload = f"CTR_VERIFY|ID={dkey}|STN={stn_name}|LOC={loc_name}|SH={sh_no}|DRG={drg_no}|REV={rev_lbl}|HASH={sh_hash}"

    stamp_rec = {
        "drg_key": dkey, "station": stn_name, "location": loc_name, "drg_no": drg_no, "sheet": sh_no,
        "status": st_u, "rev": rev_lbl, "full_hash": fl_hash, "short_hash": sh_hash,
        "approved_at": app_at, "approved_by": app_by,
        "qr_payload": qr_payload, "verify_tag": f"CTR_VERIFY|ID={dkey}|STN={stn_name}|LOC={loc_name}|SH={sh_no}|DRG={drg_no}|REV={rev_lbl}|HASH={sh_hash}",
        "signatures": sigs_use, "show_stamp": True, "show_draft_watermark": show_wm,
    }
    sym_lib = symbol_library if symbol_library is not None else prepare_symbols_for_render(get_combined_symbols(), "dark_crisp")
    am_keys = auto_match_keys if auto_match_keys is not None else get_custom_symbol_keys()
    pdf_b = generate_ctr_pdf(
        [(s_meta, s_df)], sym_lib, alterations=s_alts,
        symbol_placement=s_place, group_style=s_grp, auto_match_keys=am_keys,
        symbol_scale=s_scale, show_symbol_pin_nums=s_pins, symbol_adjustments=s_adjs,
        sheet_ids=[0], vc_stamps=[stamp_rec],
    )
    fname = f"{_vc_safe_slug(stn_name).upper()}_{_vc_safe_slug(loc_name).upper()}_SH{_vc_safe_slug(sh_no)}_{rev_lbl}_VERIFIED.pdf"
    return pdf_b, fname, "Generated from Verified Snapshot"


def _render_signature_draw_pad_html(default_filename: str = "my_signature.png") -> None:
    """Lightweight HTML5 mouse/touch signature pad (zero extra pip packages)."""
    safe_fn = re.sub(r"[^A-Za-z0-9._-]+", "_", default_filename) or "my_signature.png"
    components.html(
        f"""
        <div style="font-family:IBM Plex Sans,system-ui,sans-serif;border:1px solid #CBD5E1;border-radius:6px;background:#FFFFFF;padding:10px;">
          <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;gap:8px;flex-wrap:wrap;">
            <span style="font-size:12px;font-weight:600;color:#0F3D4C;">Draw Your Signature Below (Mouse / Touch / Stylus)</span>
            <div style="display:flex;gap:6px;align-items:center;">
              <label style="font-size:11px;color:#475569;">Ink:
                <select id="sigInk" style="font-size:11px;padding:2px 4px;border:1px solid #CBD5E1;border-radius:4px;">
                  <option value="#0F2454" selected>Blue-Black Ink</option>
                  <option value="#111827">Pure Black</option>
                </select>
              </label>
              <button id="sigClear" type="button" style="font-size:11px;padding:4px 10px;border:1px solid #CBD5E1;border-radius:4px;background:#F8FAFC;cursor:pointer;">Clear</button>
              <button id="sigSave" type="button" style="font-size:11px;padding:4px 10px;border:none;border-radius:4px;background:#0F3D4C;color:#FFFFFF;font-weight:600;cursor:pointer;">Download Drawn PNG</button>
            </div>
          </div>
          <canvas id="sigPad" width="560" height="150" style="width:100%;height:140px;border:1px dashed #94A3B8;border-radius:4px;background:#FCFDFE;touch-action:none;cursor:crosshair;display:block;"></canvas>
          <div id="sigNote" style="font-size:11px;color:#64748B;margin-top:5px;">Draw cleanly, click <b>Download Drawn PNG</b>, and drop that file into the upload box below to save it permanently.</div>
        </div>
        <script>
        (function(){{
          const cv = document.getElementById('sigPad');
          const ctx = cv.getContext('2d');
          const inkSel = document.getElementById('sigInk');
          const note = document.getElementById('sigNote');
          let drawing = false, hasInk = false, lastX = 0, lastY = 0;

          function pt(e) {{
            const r = cv.getBoundingClientRect();
            const src = e.touches ? e.touches[0] : e;
            return [
              (src.clientX - r.left) * (cv.width / r.width),
              (src.clientY - r.top) * (cv.height / r.height)
            ];
          }}
          function start(e) {{
            e.preventDefault();
            drawing = true;
            const [x, y] = pt(e);
            lastX = x; lastY = y;
            ctx.beginPath();
            ctx.arc(x, y, 1.3, 0, Math.PI * 2);
            ctx.fillStyle = inkSel.value;
            ctx.fill();
            hasInk = true;
          }}
          function move(e) {{
            if (!drawing) return;
            e.preventDefault();
            const [x, y] = pt(e);
            ctx.strokeStyle = inkSel.value;
            ctx.lineWidth = 2.8;
            ctx.lineCap = 'round';
            ctx.lineJoin = 'round';
            ctx.beginPath();
            ctx.moveTo(lastX, lastY);
            ctx.lineTo(x, y);
            ctx.stroke();
            lastX = x; lastY = y;
            hasInk = true;
          }}
          function end() {{ drawing = false; }}

          cv.addEventListener('mousedown', start);
          cv.addEventListener('mousemove', move);
          window.addEventListener('mouseup', end);
          cv.addEventListener('touchstart', start, {{passive:false}});
          cv.addEventListener('touchmove', move, {{passive:false}});
          window.addEventListener('touchend', end);

          document.getElementById('sigClear').onclick = function() {{
            ctx.clearRect(0, 0, cv.width, cv.height);
            hasInk = false;
            note.innerHTML = 'Cleared. Draw your signature again.';
          }};
          document.getElementById('sigSave').onclick = function() {{
            if (!hasInk) {{
              note.innerHTML = '<span style="color:#B91C1C;">Please draw your signature first.</span>';
              return;
            }}
            const a = document.createElement('a');
            a.href = cv.toDataURL('image/png');
            a.download = '{safe_fn}';
            a.click();
            note.innerHTML = '<span style="color:#15803D;">Downloaded <b>{safe_fn}</b> — now upload it in the box right below to save to your profile.</span>';
          }};
        }})();
        </script>
        """,
        height=225,
    )




def vc_save_workflow_pdf(
    meta: Dict[str, str],
    dkey: str,
    target_rev: str,
    stage_tag: str,
    pdf_bytes: bytes,
    orig_filename: str = "",
) -> Tuple[str, str, str, str]:
    """Save an intermediate DSC/manually-signed PDF carried forward from SSE or ASTE/DSTE.
    Returns (rel_path, drive_file_id, clean_filename, error_msg)."""
    if not pdf_bytes:
        return "", "", "", "Empty PDF file."
    stn_slug = _vc_safe_slug(meta.get("STATION", "GENERAL")).upper()
    loc_slug = _vc_safe_slug(meta.get("LOCATION", "GENERAL")).upper()
    sh_slug = _vc_safe_slug(meta.get("SHEET", "001"))
    rev_clean = _vc_safe_slug(target_rev or "R00").upper()
    st_clean = _vc_safe_slug(stage_tag or "STAGE").upper()
    fname = f"{stn_slug}_{loc_slug}_SH{sh_slug}_{rev_clean}_{st_clean}_SIGNED.pdf"
    rel_path = f"registry/pending_pdfs/{stn_slug}/{fname}"
    ok_w, msg_w = _vc_write_file_bytes(rel_path, pdf_bytes, f"CTR Workflow PDF {dkey} {rev_clean} ({st_clean})")
    if not ok_w:
        return "", "", "", msg_w
    fid = ""
    if _gas_is_configured():
        last_w = st.session_state.get("_gas_last_written_file") or {}
        if last_w.get("rel_path", "").endswith(fname):
            fid = str(last_w.get("id", "")).strip()
    return rel_path, fid, (orig_filename.strip() or fname), ""


def vc_fetch_workflow_pdf(pw_rec: Optional[Dict]) -> Tuple[Optional[bytes], str, str]:
    """Fetch the carried DSC/manually-signed PDF attached to a pending_workflow record."""
    if not isinstance(pw_rec, dict):
        return None, "", "No pending workflow record."
    fid = str(pw_rec.get("workflow_pdf_file_id", "") or "").strip()
    rel = str(pw_rec.get("workflow_pdf_path", "") or "").strip()
    fname = str(pw_rec.get("workflow_pdf_name", "") or "").strip() or (os.path.basename(rel) if rel else "CTR_WORKFLOW_SIGNED.pdf")
    if not (fid or rel):
        return None, "", ""
    ck = f"wfpdf|{fid}|{rel}|{pw_rec.get('workflow_pdf_at', '')}"
    pcache = st.session_state.setdefault("_vc_rev_pdf_cache", {})
    if ck in pcache:
        return pcache[ck][0], pcache[ck][1], ""
    raw = None
    err = ""
    if fid and _gas_is_configured():
        raw, err = _gas_download_file(fid)
    if not raw and rel:
        raw, _, err = _vc_read_file_bytes(rel)
    if raw:
        if len(pcache) >= 6:
            pcache.pop(next(iter(pcache)))
        pcache[ck] = (raw, fname)
        return raw, fname, ""
    return None, "", err or "Unable to fetch carried workflow PDF."


def vc_attach_workflow_pdf(
    role: str,
    entered_pin: str,
    station: str,
    location: str,
    sheet_no: str,
    signer_name: str,
    pdf_bytes: bytes,
    orig_filename: str = "",
    manual_confirm_hash: str = "",
) -> Tuple[bool, str, Optional[Dict]]:
    """Attach a USB-DSC or manually signed PDF to an active pending workflow (e.g., SSE right after downloading)."""
    role_u = vc_normalize_role(role)
    if role_u not in ("SSE", "ASTE"):
        return False, "Only SSE or ASTE/DSTE can attach an intermediate signed workflow PDF.", None
    ok_pin, msg_pin, canon = vc_verify_role_or_personal_pin(role_u, signer_name, entered_pin)
    if not ok_pin:
        return False, msg_pin, None
    if not pdf_bytes:
        return False, "Please select a signed PDF file to attach.", None

    stn_clean = str(station or "").strip()
    loc_clean = str(location or "").strip()
    sh_clean = str(sheet_no or "").strip() or "001"
    dkey = _vc_drawing_key(stn_clean, loc_clean, sh_clean)
    reg, err = vc_load_registry(force_refresh=False, station=stn_clean)
    d_entry = (reg.get("drawings") or {}).get(dkey)
    if not d_entry:
        reg, err = vc_load_registry(force_refresh=True, station=stn_clean)
        if err and (_gas_is_configured() or _vc_is_github_configured()):
            return False, f"Could not reach central registry: {err}", None
        d_entry = (reg.get("drawings") or {}).get(dkey)
    pw = (d_entry or {}).get("pending_workflow") if isinstance((d_entry or {}).get("pending_workflow"), dict) else None
    if not d_entry or not pw:
        return False, f"No active pending submission found for `{dkey}`.", None

    ok_pdf_chk, msg_pdf_chk, pdf_chk_info = vc_validate_uploaded_pdf(
        pdf_bytes=pdf_bytes,
        expected_dkey=dkey,
        expected_hashes=[pw.get("draft_short_hash", "")],
        expected_rev=str(pw.get("target_rev", "")),
        expected_station=d_entry.get("station", stn_clean),
        expected_location=d_entry.get("location", loc_clean),
        expected_sheet=d_entry.get("sheet", sh_clean),
        manual_confirm_hash=manual_confirm_hash,
        filename=orig_filename,
    )
    if not ok_pdf_chk:
        return False, msg_pdf_chk, None

    meta_stub = {"STATION": stn_clean, "LOCATION": loc_clean, "SHEET": sh_clean}
    w_rel, w_fid, w_fname, w_err = vc_save_workflow_pdf(
        meta_stub, dkey, str(pw.get("target_rev", "R00")), role_u, pdf_bytes, orig_filename=orig_filename
    )
    if w_err:
        return False, f"Could not save signed PDF: {w_err}", None

    ts_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    by_clean = canon or signer_name
    pw["workflow_pdf_path"] = w_rel
    pw["workflow_pdf_file_id"] = w_fid
    pw["workflow_pdf_name"] = w_fname
    pw["workflow_pdf_by"] = by_clean
    pw["workflow_pdf_at"] = ts_str
    pw["workflow_pdf_stage"] = role_u
    pw["workflow_pdf_file_sha8"] = pdf_chk_info.get("file_sha8", "")
    pw.setdefault("audit_trail", []).append({
        "stage": f"{role_u}_PDF_UPLOADED",
        "role": role_u,
        "by": by_clean,
        "to": str(pw.get("pending_with_user", "")),
        "at": ts_str,
        "remarks": f"Attached signed PDF ({w_fname}) for next authority",
        "hash": pw.get("draft_short_hash", ""),
    })
    ok_reg, msg_reg = vc_save_registry(
        reg,
        f"CTR {role_u} Attached Signed PDF {dkey} {pw.get('target_rev', '')}",
        changed_dkey=dkey,
        changed_entry=d_entry,
    )
    if not ok_reg:
        return False, f"Failed to update registry: {msg_reg}", None
    st.session_state.pop("_vc_rev_pdf_cache", None)
    return True, f"Attached signed PDF **`{w_fname}`** — next authority will download this exact file directly. {msg_reg}", pw


def _embed_dsc_signature_fields(
    pdf_bytes: bytes,
    page_signed_slots: Optional[List[set]] = None,
) -> bytes:
    """Add standards-compliant clickable AcroForm /FT /Sig digital signature fields inside
    CHECKED (Left -> Sig_SSE), CHECKED (Right -> Sig_ASTE), and APPROVED (Sig_APPROVER)
    on every A3 page, skipping any box already stamped with an in-app e-Signature."""
    if not HAS_PYPDF or not pdf_bytes:
        return pdf_bytes
    try:
        from pypdf.generic import (
            ArrayObject, DictionaryObject, FloatObject, NameObject, NumberObject, TextStringObject
        )
        reader = _pypdf.PdfReader(io.BytesIO(pdf_bytes))
        if not reader.pages:
            return pdf_bytes
        writer = _pypdf.PdfWriter()
        writer.append(reader)
        if reader.metadata:
            clean_md = {str(k): str(v) for k, v in reader.metadata.items() if v is not None}
            if clean_md:
                writer.add_metadata(clean_md)

        inner_x = MARGIN
        inner_y = MARGIN
        inner_w = PAGE_WIDTH - 2 * MARGIN
        footer_top = inner_y + FOOTER_H
        hdr_y = footer_top - 16.0
        desig_y = inner_y + 15.0
        ratios = [0.165, 0.105, 0.050, 0.185, 0.150, 0.125, 0.140, 0.080]
        xs = [inner_x]
        for r in ratios:
            xs.append(xs[-1] + inner_w * r)
        xs[-1] = PAGE_WIDTH - MARGIN
        mid_chk = xs[3] + (xs[4] - xs[3]) * 0.44

        slot_specs = [
            ("sse", "Sig_SSE", (xs[3] + 2.0, desig_y + 1.5, mid_chk - 2.0, hdr_y - 1.5), "Level 1 — SSE Digital Signature (CHECKED Left)"),
            ("aste", "Sig_ASTE", (mid_chk + 2.0, desig_y + 1.5, xs[4] - 2.0, hdr_y - 1.5), "Level 2 — ASTE/DSTE Digital Signature (CHECKED Right)"),
            ("approver", "Sig_APPROVER", (xs[4] + 2.0, desig_y + 1.5, xs[5] - 2.0, hdr_y - 1.5), "Level 3 — Dy.CSTE/Sr.DSTE Digital Signature (APPROVED)"),
        ]

        all_fields = ArrayObject()
        total_pages = len(writer.pages)
        for p_idx, page in enumerate(writer.pages):
            skip_set = (
                page_signed_slots[p_idx]
                if (page_signed_slots and p_idx < len(page_signed_slots))
                else set()
            )
            annots = page.get("/Annots")
            if annots is None:
                annots = ArrayObject()
                page[NameObject("/Annots")] = annots
            else:
                annots = annots.get_object()
            for slot_key, base_name, rect, tooltip in slot_specs:
                if slot_key in skip_set:
                    continue
                fname = base_name if total_pages == 1 else f"{base_name}_P{p_idx + 1}"
                widget = DictionaryObject({
                    NameObject("/Type"): NameObject("/Annot"),
                    NameObject("/Subtype"): NameObject("/Widget"),
                    NameObject("/FT"): NameObject("/Sig"),
                    NameObject("/T"): TextStringObject(fname),
                    NameObject("/TU"): TextStringObject(tooltip),
                    NameObject("/Rect"): ArrayObject([FloatObject(v) for v in rect]),
                    NameObject("/F"): NumberObject(4),
                    NameObject("/P"): page.indirect_reference,
                    NameObject("/BS"): DictionaryObject({
                        NameObject("/W"): NumberObject(0),
                        NameObject("/S"): NameObject("/S"),
                    }),
                })
                w_ref = writer._add_object(widget)
                annots.append(w_ref)
                all_fields.append(w_ref)

        if len(all_fields) > 0:
            acro = DictionaryObject({
                NameObject("/Fields"): all_fields,
                NameObject("/SigFlags"): NumberObject(0),
            })
            writer._root_object[NameObject("/AcroForm")] = writer._add_object(acro)

        out_buf = io.BytesIO()
        writer.write(out_buf)
        return out_buf.getvalue()
    except Exception:
        return pdf_bytes


def _vc_publisher_pin() -> Tuple[str, bool]:
    """Return Dy.CSTE/Sr.DSTE PIN (APPROVER_PIN, falling back to legacy PUBLISHER_PIN)."""
    pin = _get_app_secret("APPROVER_PIN", "") or _get_app_secret("PUBLISHER_PIN", "")
    if pin:
        return pin, False
    return DEFAULT_LOCAL_PUBLISHER_PIN, True


def _vc_role_pin(role: str) -> Tuple[str, bool]:
    """Return (expected_pin, is_using_default_pin) for role in {'SSE', 'ASTE', 'APPROVER'}."""
    r = str(role or "").strip().upper()
    if r == "SSE":
        pin = _get_app_secret("SSE_PIN", "")
        return (pin, False) if pin else (DEFAULT_LOCAL_SSE_PIN, True)
    if r == "ASTE":
        pin = _get_app_secret("ASTE_PIN", "")
        return (pin, False) if pin else (DEFAULT_LOCAL_ASTE_PIN, True)
    return _vc_publisher_pin()


def _vc_any_default_role_pins() -> List[str]:
    """Return list of roles still using demo default PINs."""
    demos = []
    for role_code, lbl in (
        ("SSE", "SSE_PIN=1111 (SSE)"),
        ("ASTE", "ASTE_PIN=2222 (ASTE/DSTE)"),
        ("APPROVER", "APPROVER_PIN=1234 (Dy.CSTE/Sr.DSTE)"),
    ):
        _, is_def = _vc_role_pin(role_code)
        if is_def:
            demos.append(lbl)
    return demos


def _vc_norm_desig(val: str) -> str:
    s = re.sub(r"\s*/\s*", "/", str(val or "").strip().upper())
    return re.sub(r"\s+", " ", s)


def vc_normalize_role(raw_role: str) -> str:
    r = re.sub(r"\s+", " ", re.sub(r"\s*/\s*", "/", str(raw_role or "").strip().upper().replace(".", "")))
    if r == "SSE" or r.startswith("SSE"):
        return "SSE"
    if (
        r in ("APPROVER", "PUBLISHER", "OFFICER", "APPROVING OFFICER")
        or "DY CSTE" in r
        or "DYCSTE" in r
        or "SR DSTE" in r
        or "SRDSTE" in r
    ):
        return "APPROVER"
    if r in ("ASTE", "DSTE", "ASTE/DSTE") or r.startswith("ASTE") or r.startswith("DSTE"):
        return "ASTE"
    return ""


def vc_format_role_label(role_code: str) -> str:
    ru = vc_normalize_role(role_code)
    if ru == "SSE":
        return "SSE"
    if ru == "ASTE":
        return "ASTE/DSTE"
    if ru == "APPROVER":
        return "Dy.CSTE/Sr.DSTE"
    return str(role_code or "").strip()


def vc_format_stage_label(stage: str) -> str:
    su = str(stage or "").strip().upper()
    if su == "PENDING_ASTE":
        return "Pending ASTE/DSTE Check & Sign"
    if su == "PENDING_APPROVAL":
        return "Pending Dy.CSTE/Sr.DSTE Approval"
    if su == "RETURNED":
        return "Returned to SSE"
    if su == "APPROVED":
        return "Approved"
    if su == "SUPERSEDED":
        return "Superseded"
    if su == "DRAFT":
        return "Draft"
    return su or "Draft"


def vc_get_users_directory() -> List[Dict]:
    """Return active users from CTR_Users_Directory (never contains plaintext PINs)."""
    raw = st.session_state.get("_vc_users_directory")
    if isinstance(raw, list) and raw:
        return [dict(u) for u in raw if isinstance(u, dict) and u.get("active", True)]
    return []


def vc_get_role_designations(
    role: str,
    extra_candidates: Optional[List[str]] = None,
    pending_wf: Optional[List[Dict]] = None,
    pending_sigs: Optional[List[Dict]] = None,
) -> List[str]:
    """Build a deduplicated ordered list of designations for a role (Users_Directory + pending items + defaults)."""
    role_u = vc_normalize_role(role)
    ordered: List[str] = []
    seen_u = set()

    def _add(val: str):
        clean = str(val or "").strip()
        if not clean:
            return
        u = clean.upper()
        if u not in seen_u:
            seen_u.add(u)
            ordered.append(clean)

    for u_rec in vc_get_users_directory():
        if vc_normalize_role(u_rec.get("role", "")) == role_u:
            _add(u_rec.get("designation", ""))

    for cand in (extra_candidates or []):
        _add(cand)

    for it in (pending_wf or []):
        if role_u == "SSE":
            _add(it.get("sse_checked_by", ""))
            if str(it.get("pending_with_role", "")).upper() == "SSE":
                _add(it.get("pending_with_user", ""))
        elif role_u == "ASTE":
            _add(it.get("forwarded_to_aste", ""))
            _add(it.get("aste_verified_by", ""))
            if str(it.get("pending_with_role", "")).upper() == "ASTE":
                _add(it.get("pending_with_user", ""))
        elif role_u == "APPROVER":
            _add(it.get("forwarded_to_officer", ""))
            if str(it.get("pending_with_role", "")).upper() == "APPROVER":
                _add(it.get("pending_with_user", ""))

    if role_u == "APPROVER":
        for sig in (pending_sigs or []):
            _add(sig.get("approved_by", ""))

    if not ordered:
        fallback_map = {
            "SSE": DEFAULT_META.get("CHECKED_1", "SSE/S/C/HND"),
            "ASTE": DEFAULT_META.get("CHECKED_2", "ASTE/C/BBS"),
            "APPROVER": DEFAULT_META.get("APPROVED_BY", "DY.CSTE/C/BBS"),
        }
        _add(fallback_map.get(role_u, ""))
    return ordered


def vc_user_has_personal_pin(role: str, designation: str) -> bool:
    role_u = vc_normalize_role(role)
    d_key = _vc_norm_desig(designation)
    if not role_u or not d_key:
        return False
    for u_rec in vc_get_users_directory():
        if vc_normalize_role(u_rec.get("role", "")) == role_u and _vc_norm_desig(u_rec.get("designation", "")) == d_key:
            return bool(u_rec.get("has_personal_pin"))
    return False


def vc_verify_role_or_personal_pin(
    role: str,
    designation: str,
    entered_pin: str,
) -> Tuple[bool, str, str]:
    """Verify individual Personal_PIN (server-side in private CTR_Users_Directory) or fallback to shared role PIN.

    Returns (ok, message, canonical_designation).
    """
    role_u = vc_normalize_role(role)
    desig_clean = str(designation or "").strip()
    pin_clean = str(entered_pin or "").strip()
    role_lbl = "SSE" if role_u == "SSE" else ("ASTE/DSTE" if role_u == "ASTE" else "Dy.CSTE/Sr.DSTE")
    if not pin_clean:
        return False, f"Please enter your {role_lbl} PIN.", desig_clean

    # Fast path: reuse already-verified session credentials from Sign-In (saves 1 full Apps Script round-trip!)
    cur_auth = st.session_state.get("_vc_auth")
    if (
        isinstance(cur_auth, dict)
        and cur_auth.get("authenticated")
        and cur_auth.get("role") == role_u
        and _vc_norm_desig(cur_auth.get("designation", "")) == _vc_norm_desig(desig_clean)
        and hmac.compare_digest(pin_clean, str(cur_auth.get("pin", "")))
    ):
        return True, "Session PIN verified.", str(cur_auth.get("designation", desig_clean)).strip()

    if _gas_is_configured() and desig_clean:
        v_res, v_err = _gas_post(
            "verify_user_pin",
            {"role": role_u, "designation": desig_clean, "entered_pin": pin_clean},
            timeout=20,
        )
        if v_res and v_res.get("ok"):
            if isinstance(v_res.get("users_directory"), list):
                st.session_state["_vc_users_directory"] = list(v_res["users_directory"])
            mode = str(v_res.get("mode", "")).lower()
            canon = str(v_res.get("canonical_designation", "") or desig_clean).strip()
            if mode == "inactive":
                return False, str(v_res.get("error") or f"Designation `{canon}` is inactive in CTR_Users_Directory."), canon
            if mode == "directory_error":
                return False, str(v_res.get("error") or "Error reading CTR_Users_Directory."), canon
            if mode == "personal_pin":
                if v_res.get("verified"):
                    return True, "Personal PIN verified.", canon
                return False, str(v_res.get("error") or f"Invalid Personal PIN for `{canon}`."), canon
            # mode == "role_fallback" -> continue to role PIN check below
            desig_clean = canon
        elif v_err:
            if "Unknown action" in v_err:
                expected_pin, _ = _vc_role_pin(role_u)
                if hmac.compare_digest(pin_clean, str(expected_pin)):
                    return True, "Role PIN verified.", desig_clean
                return (
                    False,
                    f"Invalid {role_lbl} PIN. Your Apps Script deployment is missing `verify_user_pin` — "
                    "redeploy `CTR_Studio_AppsScript.js` as a **New version** to enable Personal PINs.",
                    desig_clean,
                )
            # If user is known to have a personal PIN, do not silently fall back on network error
            if vc_user_has_personal_pin(role_u, desig_clean):
                return False, f"Could not verify Personal PIN with Apps Script: {v_err}", desig_clean

    expected_pin, _ = _vc_role_pin(role_u)
    if not hmac.compare_digest(pin_clean, str(expected_pin)):
        return False, f"Invalid {role_lbl} PIN.", desig_clean
    return True, "Role PIN verified.", desig_clean


def vc_get_user_record(role: str, designation: str) -> Optional[Dict]:
    """Return matching user directory record (without plaintext PIN) if present."""
    role_u = vc_normalize_role(role)
    d_key = _vc_norm_desig(designation)
    if not role_u or not d_key:
        return None
    for u_rec in vc_get_users_directory():
        if vc_normalize_role(u_rec.get("role", "")) == role_u and _vc_norm_desig(u_rec.get("designation", "")) == d_key:
            return dict(u_rec)
    return None


def vc_parse_user_stations(raw_stations) -> List[str]:
    """Normalize allotted stations list (list of strings or comma-separated string) into uppercase tokens."""
    if not raw_stations:
        return []
    tokens = []
    if isinstance(raw_stations, str):
        parts = re.split(r"[,;]+", raw_stations)
    elif isinstance(raw_stations, (list, tuple, set)):
        parts = list(raw_stations)
    else:
        return []
    for p in parts:
        c = str(p or "").strip().upper()
        if c and c not in ("ALL", "*") and c not in tokens:
            tokens.append(c)
    return tokens


def vc_user_station_matches(allowed_stations: Optional[List[str]], item: Dict) -> bool:
    """Return True if allowed_stations is empty (all stations) or item's station matches any allotted station."""
    clean_allowed = vc_parse_user_stations(allowed_stations)
    if not clean_allowed:
        return True
    st_raw = str(item.get("station", "") or "").strip().upper()
    st_slug = str(item.get("station_slug", "") or _vc_safe_slug(st_raw)).strip().upper()
    allowed_slugs = {_vc_safe_slug(a).upper() for a in clean_allowed}
    return (st_raw in clean_allowed) or (st_slug in clean_allowed) or (st_slug in allowed_slugs)


def vc_get_current_user() -> Optional[Dict]:
    """Return active signed-in session user dict or None if browsing in Guest / Drafter mode."""
    auth = st.session_state.get("_vc_auth")
    if isinstance(auth, dict) and auth.get("authenticated") and auth.get("role") and auth.get("designation"):
        return auth
    return None


def vc_sign_in_user(role: str, designation: str, entered_pin: str) -> Tuple[bool, str]:
    """Verify user credentials once per browser session and initialize their personal desk."""
    role_u = vc_normalize_role(role)
    desig_clean = str(designation or "").strip()
    if not role_u:
        return False, "Please select a valid role."
    if not desig_clean:
        return False, "Please select or enter your designation."
    ok_pin, msg_pin, canon_desig = vc_verify_role_or_personal_pin(role_u, desig_clean, entered_pin)
    if not ok_pin:
        return False, msg_pin
    final_desig = canon_desig or desig_clean
    rec = vc_get_user_record(role_u, final_desig) or {}
    stns = vc_parse_user_stations(rec.get("stations"))
    st.session_state["_vc_auth"] = {
        "authenticated": True,
        "role": role_u,
        "role_label": vc_format_role_label(role_u),
        "designation": final_desig,
        "name": str(rec.get("name", "") or "").strip(),
        "stations": stns,
        "pin": str(entered_pin or "").strip(),
    }
    st.session_state["_vc_inbox_expanded"] = (role_u != "SSE")
    st.session_state["_vc_show_action_workspace"] = (role_u == "SSE")
    st.session_state["_vc_active_tool_drawer"] = ""
    st.session_state["_vc_section_jump"] = "2 · Approve & Sign Desk"
    return True, f"Signed in as **{final_desig}** ({vc_format_role_label(role_u)})."


def vc_sign_out_user() -> None:
    """Clear current session sign-in and return to Guest / Drafter mode."""
    st.session_state["_vc_auth"] = None
    st.session_state["_vc_show_action_workspace"] = False
    st.session_state["_vc_active_tool_drawer"] = ""
    st.session_state["_vc_inbox_expanded"] = True
    st.session_state["_vc_workflow_context_active"] = False


def vc_get_personal_pending_items(
    user: Optional[Dict],
    pending_wf: List[Dict],
    pending_sigs: List[Dict],
    tray_mode: str = "Pending With Me",
    station_filter: str = "All Stations",
) -> Tuple[List[Dict], List[Dict]]:
    """Filter pending items strictly for the signed-in user (respecting role, designation & allotted stations)."""
    if not user:
        return [], []
    role_lbl = user.get("role_label") or vc_format_role_label(user.get("role", ""))
    return vc_filter_person_inbox(
        pending_wf=pending_wf,
        pending_sigs=pending_sigs,
        role_view=role_lbl,
        selected_person=user.get("designation", ""),
        tray_mode=tray_mode,
        station_filter=station_filter,
        allowed_stations=user.get("stations"),
    )


def _vc_safe_slug(val: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(val or "").strip()).strip("_")
    return cleaned or "UNTITLED"


def _vc_drawing_key(station: str, location: str, sheet_no: str) -> str:
    st = _vc_safe_slug(station or "GENERAL").upper()
    lc = _vc_safe_slug(location or "GENERAL").upper()
    sh = str(sheet_no or "").strip().upper() or "001"
    return f"{st}::{lc}::SH{sh}"


def _vc_legacy_drawing_key(drg_no: str, sheet_no: str) -> str:
    d = str(drg_no or "").strip().upper() or "NO_DRG"
    s = str(sheet_no or "").strip().upper() or "001"
    return f"{d}::SH{s}"


def _vc_drawing_key_from_meta(meta: Dict[str, str]) -> str:
    return _vc_drawing_key(
        meta.get("STATION", ""),
        meta.get("LOCATION", ""),
        meta.get("SHEET", ""),
    )


def _vc_display_sheet_id(station: str, location: str, sheet_no: str, drg_no: str = "") -> str:
    st = str(station or "").strip() or "GENERAL"
    lc = str(location or "").strip() or "GENERAL"
    sh = str(sheet_no or "").strip() or "001"
    base = f"{st} / {lc} / SH-{sh}"
    d_clean = str(drg_no or "").strip()
    if d_clean and d_clean.upper() != "NO_DRG":
        return f"{base} ({d_clean})"
    return base


def compute_sheet_content_hash(
    meta: Dict[str, str],
    df: pd.DataFrame,
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    group_style: str = "detached_bracket",
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_id: int = 0,
) -> Tuple[str, str]:
    """Compute a deterministic tamper-evident (full_sha256, short_8char_hash) for one CTR sheet."""
    clean_meta = {
        str(k): str(v).strip()
        for k, v in sorted((meta or {}).items())
        if str(k).upper() != "FILENAME"
    }
    clean_alts = [
        {col: str(a.get(col, "")).strip() for col in ALT_COLUMNS}
        for a in (alterations or [])
        if any(str(a.get(col, "")).strip() for col in ALT_COLUMNS)
    ]
    sheet_adjs = []
    for k, v in sorted((symbol_adjustments or {}).items()):
        if len(k) == 4 and int(k[0]) == int(sheet_id):
            sheet_adjs.append((
                str(k[1]).strip(),
                int(k[2]),
                int(k[3]),
                round(float(v.get("scale", symbol_scale)), 3),
                round(float(v.get("dx", 0.0)), 2),
                round(float(v.get("dy", 0.0)), 2),
                round(float(v.get("func_dy", 0.0)), 2),
            ))
    df_csv_sig = df.to_csv(index=False) if (df is not None and not df.empty) else ""
    memo_key = (
        tuple(clean_meta.items()),
        hashlib.md5(df_csv_sig.encode("utf-8")).hexdigest(),
        tuple(tuple(a.items()) for a in clean_alts),
        str(symbol_placement),
        str(group_style),
        round(float(symbol_scale), 3),
        bool(show_symbol_pin_nums),
        tuple(sheet_adjs),
    )
    hcache = st.session_state.setdefault("_vc_hash_memo", {})
    if memo_key in hcache:
        return hcache[memo_key]
    clean_df = sanitize_for_render(df)
    rows_payload = []
    if not clean_df.empty:
        for _, r in clean_df.iterrows():
            rows_payload.append({
                "RowID": str(r.get("RowID", "")),
                "Start": int(r["Start"]) if pd.notna(r["Start"]) else 0,
                "End": int(r["End"]) if pd.notna(r["End"]) else 0,
                "Function": str(r.get("Function", "")),
                "GroupHeader": str(r.get("GroupHeader", "")),
                "TopCable": str(r.get("TopCable", "")),
                "Looped": bool(r.get("Looped", False)),
                "CableDetail": str(r.get("CableDetail", "")),
                "Symbol": str(r.get("Symbol", "")).upper(),
            })

    canonical = {
        "schema": "CTR_VC_V1",
        "meta": clean_meta,
        "rows": rows_payload,
        "alterations": clean_alts,
        "render": {
            "symbol_placement": str(symbol_placement),
            "group_style": str(group_style),
            "symbol_scale": round(float(symbol_scale), 3),
            "show_symbol_pin_nums": bool(show_symbol_pin_nums),
            "symbol_adjustments": [list(x) for x in sheet_adjs],
        },
    }
    raw = json.dumps(canonical, sort_keys=True, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    full_hex = hashlib.sha256(raw).hexdigest().upper()
    res_pair = (full_hex, full_hex[:8])
    if len(hcache) >= 32:
        hcache.pop(next(iter(hcache)))
    hcache[memo_key] = res_pair
    return res_pair


def _gh_api_request(
    method: str,
    api_path: str,
    payload: Optional[Dict] = None,
    timeout: int = 18,
) -> Tuple[int, Optional[Dict], str]:
    """Perform an authenticated GitHub REST API v3 request using Python stdlib."""
    token, repo, _, _ = _vc_github_config()
    if not token or not repo:
        return 0, None, "GitHub secrets not configured."
    url = f"https://api.github.com/repos/{repo}/{api_path.lstrip('/')}"
    data_bytes = json.dumps(payload).encode("utf-8") if payload is not None else None
    req = urllib.request.Request(url, data=data_bytes, method=method.upper())
    req.add_header("Authorization", f"Bearer {token}")
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("X-GitHub-Api-Version", "2022-11-28")
    req.add_header("User-Agent", "CTR-Studio-VersionControl/1.0")
    if data_bytes is not None:
        req.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            body = resp.read().decode("utf-8", errors="replace")
            return resp.status, (json.loads(body) if body.strip() else {}), ""
    except urllib.error.HTTPError as e:
        err_body = ""
        try:
            err_body = e.read().decode("utf-8", errors="replace")
        except Exception:
            pass
        return e.code, None, f"GitHub HTTP {e.code}: {err_body[:240]}"
    except Exception as exc:
        return 0, None, f"GitHub connection error: {exc}"


def _vc_read_file_bytes(rel_path: str) -> Tuple[Optional[bytes], Optional[str], str]:
    """Read bytes from Google Apps Script (if configured), GitHub repository, or local registry/ folder.
    Returns (bytes_or_none, remote_id_or_sha, error_msg)."""
    rel_clean = rel_path.replace("\\", "/").lstrip("/")
    if _gas_is_configured():
        res, err = _gas_post("read_registry_file", {"rel_path": rel_clean}, timeout=30)
        if err:
            return None, None, err
        if not res or not res.get("found"):
            return None, None, ""
        try:
            return base64.b64decode(res.get("content_b64", "")), str(res.get("id", "")), ""
        except Exception as exc:
            return None, None, f"Apps Script file decode error: {exc}"

    if _vc_is_github_configured():
        _, _, branch, _ = _vc_github_config()
        q_branch = urllib.parse.quote(branch, safe="")
        q_path = urllib.parse.quote(rel_clean, safe="/")
        status, data, err = _gh_api_request("GET", f"contents/{q_path}?ref={q_branch}")
        if status == 404:
            return None, None, ""
        if status != 200 or not isinstance(data, dict):
            return None, None, err or f"Unable to read {rel_clean} from GitHub."
        sha = data.get("sha")
        content_b64 = data.get("content", "")
        if content_b64:
            try:
                return base64.b64decode(content_b64), sha, ""
            except Exception as exc:
                return None, sha, f"Base64 decode failed: {exc}"
        dl_url = data.get("download_url")
        if dl_url:
            try:
                token, _, _, _ = _vc_github_config()
                req = urllib.request.Request(dl_url)
                req.add_header("Authorization", f"Bearer {token}")
                req.add_header("User-Agent", "CTR-Studio-VersionControl/1.0")
                with urllib.request.urlopen(req, timeout=20) as r:
                    return r.read(), sha, ""
            except Exception as exc:
                return None, sha, f"Download fallback failed: {exc}"
        return None, sha, "Empty GitHub file payload."

    local_full = os.path.join(BASE_DIR, rel_clean)
    if not os.path.isfile(local_full):
        return None, None, ""
    try:
        with open(local_full, "rb") as f:
            return f.read(), None, ""
    except Exception as exc:
        return None, None, f"Local read error: {exc}"


def _vc_write_file_bytes(rel_path: str, raw_bytes: bytes, commit_message: str) -> Tuple[bool, str]:
    """Write bytes to Google Apps Script (if configured), GitHub repository, or local registry/ folder."""
    rel_clean = rel_path.replace("\\", "/").lstrip("/")
    if _gas_is_configured():
        mime = "application/json" if rel_clean.lower().endswith(".json") else (
            "application/pdf" if rel_clean.lower().endswith(".pdf") else "application/octet-stream"
        )
        res, err = _gas_post(
            "write_registry_file",
            {
                "rel_path": rel_clean,
                "mime_type": mime,
                "content_b64": base64.b64encode(raw_bytes).decode("ascii"),
            },
            timeout=45,
        )
        if not res:
            return False, err or f"Apps Script failed to save {rel_clean}."
        st.session_state["_gas_last_written_file"] = {
            "rel_path": rel_clean,
            "id": str(res.get("id", "")),
            "url": str(res.get("webViewLink", "")),
        }
        return True, f"Saved `{rel_clean}` to Google Drive via Apps Script."

    if _vc_is_github_configured():
        _, _, branch, _ = _vc_github_config()
        _, existing_sha, read_err = _vc_read_file_bytes(rel_clean)
        if read_err and "404" not in read_err:
            return False, read_err
        q_path = urllib.parse.quote(rel_clean, safe="/")
        payload = {
            "message": commit_message,
            "content": base64.b64encode(raw_bytes).decode("ascii"),
            "branch": branch,
        }
        if existing_sha:
            payload["sha"] = existing_sha
        status, _, err = _gh_api_request("PUT", f"contents/{q_path}", payload=payload)
        if status in (200, 201):
            return True, f"Committed `{rel_clean}` to GitHub ({branch})."
        return False, err or f"GitHub write failed (HTTP {status})."

    local_full = os.path.join(BASE_DIR, rel_clean)
    try:
        os.makedirs(os.path.dirname(local_full), exist_ok=True)
        with open(local_full, "wb") as f:
            f.write(raw_bytes)
        return True, f"Saved `{rel_clean}` to local registry."
    except Exception as exc:
        return False, f"Local write error: {exc}"


def _vc_delete_file_bytes(rel_path: str, commit_message: str) -> Tuple[bool, str]:
    """Delete a replaced unsigned PDF from GitHub or local registry/ folder (Option 2 cleanup)."""
    rel_clean = str(rel_path or "").replace("\\", "/").lstrip("/")
    if not rel_clean:
        return False, ""
    if _vc_is_github_configured():
        _, _, branch, _ = _vc_github_config()
        _, existing_sha, _ = _vc_read_file_bytes(rel_clean)
        if not existing_sha:
            return True, ""
        q_path = urllib.parse.quote(rel_clean, safe="/")
        status, _, err = _gh_api_request(
            "DELETE",
            f"contents/{q_path}",
            payload={"message": commit_message, "sha": existing_sha, "branch": branch},
        )
        return (status in (200, 204)), err
    local_full = os.path.join(BASE_DIR, rel_clean)
    try:
        if os.path.isfile(local_full):
            os.remove(local_full)
        return True, ""
    except Exception as exc:
        return False, str(exc)


def _empty_registry() -> Dict:
    return {"schema": "CTR_REGISTRY_V1", "updated_at": "", "drawings": {}}


def vc_load_registry(force_refresh: bool = False, station: str = "", full: bool = False) -> Tuple[Dict, str]:
    """Load central drawings registry (station-sharded O(1) when Apps Script V2 is active)."""
    cache = st.session_state.get("_vc_registry_cache")
    loaded_stns = st.session_state.setdefault("_vc_loaded_stations", set())
    stn_clean = str(station or "").strip()
    stn_slug = _vc_safe_slug(stn_clean).upper() if stn_clean else ""

    if _gas_is_configured():
        if not force_refresh and cache is not None:
            if full and "__FULL__" in loaded_stns:
                return cache, st.session_state.get("_vc_registry_err", "")
            if not full and stn_slug and (stn_slug in loaded_stns or "__FULL__" in loaded_stns):
                return cache, st.session_state.get("_vc_registry_err", "")
            if not full and not stn_slug and loaded_stns:
                return cache, st.session_state.get("_vc_registry_err", "")

        gas_url, _, gas_root = _gas_config()
        if force_refresh:
            try:
                _gas_cached_get_registry.clear()
            except Exception:
                pass
            req_payload: Dict = {"full": True} if full else ({"station": stn_slug} if stn_slug else {})
            req_payload["refresh_users"] = True
            res, err = _gas_post("get_registry", req_payload, timeout=35 if full else 25)
        else:
            res, err = _gas_cached_get_registry(gas_url, gas_root, stn_slug, bool(full))
            if err:
                try:
                    _gas_cached_get_registry.clear()
                except Exception:
                    pass
        if isinstance(res, dict) and res.get("supports_bundled_save"):
            st.session_state["_gas_supports_bundled_save"] = True
        if err or not res:
            reg = cache if cache is not None else _empty_registry()
            st.session_state["_vc_registry_err"] = err or "Unable to fetch registry from Apps Script."
            return reg, st.session_state["_vc_registry_err"]

        fetched = res.get("registry")
        if not isinstance(fetched, dict) or "drawings" not in fetched:
            fetched = _empty_registry()

        if full or res.get("scope") == "full" or not stn_slug:
            reg = fetched
            loaded_stns.clear()
            loaded_stns.add("__FULL__")
        else:
            reg = dict(cache) if isinstance(cache, dict) and "drawings" in cache else _empty_registry()
            reg["drawings"] = dict(reg.get("drawings") or {})
            # Replace cached entries for this station with fresh shard entries
            for old_k, old_v in list(reg["drawings"].items()):
                if _vc_safe_slug((old_v or {}).get("station", "")).upper() == stn_slug:
                    reg["drawings"].pop(old_k, None)
            reg["drawings"].update(fetched.get("drawings") or {})
            if fetched.get("updated_at"):
                reg["updated_at"] = fetched["updated_at"]
            loaded_stns.add(stn_slug)

        # Remember Master Dashboard & per-station Google Sheet links
        meta_g = dict(st.session_state.get("_gas_last_meta") or {})
        if res.get("sheet_url"):
            meta_g["sheet_url"] = res["sheet_url"]
        st.session_state["_gas_last_meta"] = meta_g
        stn_links = st.session_state.setdefault("_vc_station_sheet_links", {})
        if stn_slug and res.get("station_sheet_url"):
            stn_links[stn_slug] = {
                "station": stn_clean or stn_slug,
                "sheet_url": res.get("station_sheet_url", ""),
                "folder_url": res.get("station_folder_url", ""),
            }
        elif isinstance(res.get("station_sheets"), dict):
            for sl, info in res["station_sheets"].items():
                if info.get("station_sheet_url"):
                    stn_links[sl] = {
                        "station": info.get("station", sl),
                        "sheet_url": info.get("station_sheet_url", ""),
                        "folder_url": info.get("station_folder_url", ""),
                    }

        if isinstance(res.get("pending_queue"), list):
            st.session_state["_vc_pending_queue"] = list(res["pending_queue"])
        if isinstance(res.get("pending_signatures"), list):
            st.session_state["_vc_pending_signatures"] = list(res["pending_signatures"])
        if isinstance(res.get("users_directory"), list):
            st.session_state["_vc_users_directory"] = list(res["users_directory"])
        if res.get("users_directory_url"):
            meta_g = dict(st.session_state.get("_gas_last_meta") or {})
            meta_g["users_directory_url"] = res["users_directory_url"]
            st.session_state["_gas_last_meta"] = meta_g

        st.session_state["_vc_registry_cache"] = reg
        st.session_state["_vc_registry_err"] = ""
        return reg, ""

    if cache is not None and not force_refresh:
        return cache, st.session_state.get("_vc_registry_err", "")

    raw, _, err = _vc_read_file_bytes(REGISTRY_INDEX_REL)
    if err:
        reg = cache if cache is not None else _empty_registry()
        st.session_state["_vc_registry_err"] = err
        return reg, err
    if not raw:
        reg = _empty_registry()
    else:
        try:
            reg = json.loads(raw.decode("utf-8"))
            if not isinstance(reg, dict) or "drawings" not in reg:
                reg = _empty_registry()
        except Exception as exc:
            reg = _empty_registry()
            err = f"Registry JSON parse warning: {exc}"

    st.session_state["_vc_registry_cache"] = reg
    st.session_state["_vc_registry_err"] = err
    return reg, err


def _gas_can_bundle_save() -> bool:
    return bool(_gas_is_configured() and st.session_state.get("_gas_supports_bundled_save", False))


def vc_save_registry(
    registry: Dict,
    commit_message: str,
    changed_dkey: str = "",
    changed_entry: Optional[Dict] = None,
    snapshot_file: Optional[Dict] = None,
    upload_pdf: Optional[Dict] = None,
) -> Tuple[bool, str]:
    registry["updated_at"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if _gas_is_configured():
        try:
            _gas_cached_get_registry.clear()
        except Exception:
            pass
        if changed_dkey and isinstance(changed_entry, dict):
            save_payload: Dict = {
                "dkey": changed_dkey,
                "entry": changed_entry,
                "updated_at": registry["updated_at"],
            }
            if snapshot_file:
                save_payload["snapshot_file"] = snapshot_file
            if upload_pdf:
                save_payload["upload_pdf"] = upload_pdf
            res, err = _gas_post(
                "save_station_drawing",
                save_payload,
                timeout=60 if upload_pdf else 40,
            )
            if not res:
                return False, err or "Apps Script failed to save station drawing."
            if res.get("supports_bundled_save"):
                st.session_state["_gas_supports_bundled_save"] = True
            st.session_state["_gas_last_save_meta"] = {
                "bundled_saved": bool(res.get("bundled_saved")),
                "snapshot_info": res.get("snapshot_info"),
                "pdf_info": res.get("pdf_info"),
            }
            if isinstance(res.get("entry"), dict):
                changed_entry.clear()
                changed_entry.update(res["entry"])
                registry.setdefault("drawings", {})[changed_dkey] = changed_entry
            st.session_state["_vc_registry_cache"] = registry
            st.session_state["_vc_registry_err"] = ""
            stn_slug = str(res.get("station_slug") or _vc_safe_slug(changed_entry.get("station", "GENERAL"))).upper()
            st.session_state.setdefault("_vc_loaded_stations", set()).add(stn_slug)
            meta_g = dict(st.session_state.get("_gas_last_meta") or {})
            if res.get("sheet_url"):
                meta_g["sheet_url"] = res["sheet_url"]
            st.session_state["_gas_last_meta"] = meta_g
            if res.get("station_sheet_url"):
                st.session_state.setdefault("_vc_station_sheet_links", {})[stn_slug] = {
                    "station": str(changed_entry.get("station", stn_slug)).strip() or stn_slug,
                    "sheet_url": res.get("station_sheet_url", ""),
                    "folder_url": res.get("station_folder_url", ""),
                }
            if isinstance(res.get("pending_queue"), list):
                st.session_state["_vc_pending_queue"] = list(res["pending_queue"])
            if isinstance(res.get("pending_signatures"), list):
                st.session_state["_vc_pending_signatures"] = list(res["pending_signatures"])
            if isinstance(res.get("users_directory"), list):
                st.session_state["_vc_users_directory"] = list(res["users_directory"])
            return True, f"Synced `{stn_slug}_CTR_Register` & `Division_Dashboard` in Google Sheets."

        res, err = _gas_post("save_registry", {"registry": registry}, timeout=45)
        if not res:
            return False, err or "Apps Script failed to save registry."
        st.session_state["_vc_registry_cache"] = registry
        st.session_state["_vc_registry_err"] = ""
        if res.get("sheet_url"):
            meta_g = dict(st.session_state.get("_gas_last_meta") or {})
            meta_g["sheet_url"] = res["sheet_url"]
            st.session_state["_gas_last_meta"] = meta_g
        if isinstance(res.get("pending_queue"), list):
            st.session_state["_vc_pending_queue"] = list(res["pending_queue"])
        if isinstance(res.get("pending_signatures"), list):
            st.session_state["_vc_pending_signatures"] = list(res["pending_signatures"])
        if isinstance(res.get("users_directory"), list):
            st.session_state["_vc_users_directory"] = list(res["users_directory"])
        return True, "Synced Station Register & Division Dashboard in Google Sheets."

    raw = json.dumps(registry, indent=2, ensure_ascii=False).encode("utf-8")
    ok, msg = _vc_write_file_bytes(REGISTRY_INDEX_REL, raw, commit_message)
    if ok:
        st.session_state["_vc_registry_cache"] = registry
        st.session_state["_vc_registry_err"] = ""
    return ok, msg


def _next_revision_code(
    revisions: List[Dict],
    alterations: Optional[List[Dict[str, str]]] = None,
) -> str:
    """Compute next Rxx code synced with both central registry history and existing ALTERATION entries."""
    nums = []
    for r in revisions or []:
        m = re.search(r"(\d+)", str(r.get("rev", "")))
        if m:
            nums.append(int(m.group(1)))
    for a in alterations or []:
        alt_no = str((a or {}).get("AltNo", "")).strip().upper()
        if not alt_no or alt_no == "DRAFT":
            continue
        m_a = re.fullmatch(r"(?:R|REV|ALT)?[\s\-._#]*0*(\d{1,3})", alt_no)
        if m_a:
            nums.append(int(m_a.group(1)))
    nxt = (max(nums) + 1) if nums else 0
    return f"R{nxt:02d}"


def _upsert_alteration_entry(
    alterations: Optional[List[Dict[str, str]]],
    rev_code: str,
    date_str: str,
    particulars: str,
) -> List[Dict[str, str]]:
    """Insert or update the upper ALTERATION column entry (Rev # + Date + Particulars, no redundant Sign)."""
    out = [dict(a) for a in (alterations or [])]
    rev_u = str(rev_code or "").strip().upper()
    entry = {
        "AltNo": rev_u,
        "Date": str(date_str or "").strip(),
        "Particulars": str(particulars or "").strip(),
        "Sign": "",
    }
    for idx in range(len(out) - 1, -1, -1):
        if str(out[idx].get("AltNo", "")).strip().upper() == rev_u:
            out[idx] = entry
            return out
    out.append(entry)
    return out


def _prepare_alteration_blocks(
    alterations: Optional[List[Dict[str, str]]],
    start_y: float,
    floor_y: float,
    max_chars: int = 18,
) -> Tuple[int, List[Dict]]:
    """Wrap alteration rows and select all entries that fit, keeping newest revisions visible if overflowing."""
    blocks: List[Dict] = []
    for alt in alterations or []:
        alt_no = str((alt or {}).get("AltNo", "")).strip()
        alt_dt = str((alt or {}).get("Date", "")).strip()
        alt_part = str((alt or {}).get("Particulars", "")).strip()
        alt_sign = str((alt or {}).get("Sign", "")).strip()
        if not (alt_no or alt_dt or alt_part or alt_sign):
            continue
        header_line = f"{alt_no}  {alt_dt}".strip() if (alt_no and alt_dt) else (alt_no or alt_dt)
        wrapped_lines: List[str] = []
        cur_ln = ""
        for w in alt_part.split():
            if len(cur_ln) + len(w) + (1 if cur_ln else 0) <= max_chars:
                cur_ln = f"{cur_ln} {w}".strip()
            else:
                if cur_ln:
                    wrapped_lines.append(cur_ln)
                cur_ln = w
        if cur_ln:
            wrapped_lines.append(cur_ln)

        h = 0.0
        if header_line:
            h += 9.0
        h += 8.5 * len(wrapped_lines)
        if alt_sign:
            h += 9.0
        h += 7.0
        blocks.append({
            "header": header_line[:20],
            "lines": wrapped_lines,
            "sign": alt_sign[:12],
            "height": h,
        })

    avail_h = max(0.0, start_y - floor_y)
    total_h = sum(b["height"] for b in blocks)
    if total_h <= avail_h or not blocks:
        return 0, blocks

    # Reserve 12pt at top for compact "... N earlier rev(s)" notice and keep latest revisions
    usable_h = max(0.0, avail_h - 12.0)
    kept_rev: List[Dict] = []
    used_h = 0.0
    for b in reversed(blocks):
        if kept_rev and (used_h + b["height"] > usable_h):
            break
        kept_rev.append(b)
        used_h += b["height"]
    kept = list(reversed(kept_rev))
    skipped = len(blocks) - len(kept)
    return skipped, kept


def vc_get_sheet_stamp(
    meta: Dict[str, str],
    df: pd.DataFrame,
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    group_style: str = "detached_bracket",
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_id: int = 0,
    registry: Optional[Dict] = None,
    show_stamp: bool = True,
    show_draft_watermark: bool = False,
    include_pending: bool = True,
) -> Dict:
    """Resolve current live sheet's approval status, QR payload, and short hash against the registry."""
    if registry is None:
        registry, _ = vc_load_registry(force_refresh=False)

    full_hash, short_hash = compute_sheet_content_hash(
        meta=meta,
        df=df,
        alterations=alterations,
        symbol_placement=symbol_placement,
        group_style=group_style,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_id=sheet_id,
    )
    stn_name = str(meta.get("STATION", "")).strip() or "GENERAL"
    loc_name = str(meta.get("LOCATION", "")).strip() or "GENERAL"
    drg_no = str(meta.get("DRG_NO", "")).strip()
    sh_no = str(meta.get("SHEET", "")).strip() or "001"
    dkey = _vc_drawing_key(stn_name, loc_name, sh_no)

    drawings_map = registry.get("drawings") or {}
    entry = drawings_map.get(dkey)
    if entry is None and drg_no:
        leg_k = _vc_legacy_drawing_key(drg_no, sh_no)
        cand = drawings_map.get(leg_k)
        if cand and _vc_safe_slug(cand.get("station", "")).upper() == _vc_safe_slug(stn_name).upper():
            entry = cand
    revs = (entry or {}).get("revisions", [])
    pending_wf = (entry or {}).get("pending_workflow") if isinstance((entry or {}).get("pending_workflow"), dict) else None
    latest_approved = None
    for r in reversed(revs):
        if str(r.get("status", "")).upper() == "APPROVED":
            latest_approved = r
            break

    matched_rev = None
    for r in reversed(revs):
        r_fh = str(r.get("full_hash", "")).upper()
        r_sh = str(r.get("short_hash", "")).upper()
        r_sfh = str(r.get("signing_full_hash", "")).upper()
        r_ssh = str(r.get("signing_short_hash", "")).upper()
        if (
            r_fh == full_hash
            or r_sh == short_hash
            or (r_sfh and r_sfh == full_hash)
            or (r_ssh and r_ssh == short_hash)
        ):
            matched_rev = r
            break

    matched_pending = False
    if pending_wf and pending_wf.get("stage"):
        pw_full = str(pending_wf.get("draft_full_hash", "")).upper()
        pw_short = str(pending_wf.get("draft_short_hash", "")).upper()
        if (pw_full and pw_full == full_hash) or (pw_short and pw_short == short_hash):
            matched_pending = True

    if latest_approved and matched_rev and matched_rev.get("rev") == latest_approved.get("rev"):
        status = "APPROVED"
        rev_label = str(latest_approved.get("rev", "R00"))
        approved_at = str(latest_approved.get("approved_at", ""))
        approved_by = str(latest_approved.get("approved_by", ""))
        sig_mode = str(latest_approved.get("signature_mode", ""))
    elif include_pending and matched_pending and pending_wf is not None:
        status = str(pending_wf.get("stage", "PENDING_ASTE")).upper()
        rev_label = str(pending_wf.get("target_rev", _next_revision_code(revs)))
        approved_at = ""
        approved_by = ""
        sig_mode = str(pending_wf.get("signature_mode", ""))
    elif matched_rev is not None:
        status = "SUPERSEDED"
        rev_label = str(matched_rev.get("rev", "R00"))
        approved_at = str(matched_rev.get("approved_at", ""))
        approved_by = str(matched_rev.get("approved_by", ""))
        sig_mode = str(matched_rev.get("signature_mode", ""))
    else:
        status = "DRAFT"
        rev_label = "DRAFT"
        approved_at = ""
        approved_by = ""
        sig_mode = ""

    _, _, _, public_url = _vc_github_config()
    if public_url:
        q = urllib.parse.urlencode({
            "verify": dkey,
            "stn": stn_name,
            "loc": loc_name,
            "sh": sh_no,
            "drg": drg_no,
            "rev": rev_label,
            "hash": short_hash,
        })
        qr_payload = f"{public_url}/?{q}"
    else:
        if status in ("PENDING_ASTE", "PENDING_APPROVAL", "APPROVED"):
            qr_payload = f"CTR_VERIFY|ID={dkey}|STN={stn_name}|LOC={loc_name}|SH={sh_no}|DRG={drg_no}|REV={rev_label}|HASH={short_hash}"
        else:
            qr_payload = f"CTR_VERIFY|ID={dkey}|STN={stn_name}|LOC={loc_name}|SH={sh_no}|DRG={drg_no}|REV={rev_label}|HASH={short_hash}|STATUS={status}"

    verify_tag = f"CTR_VERIFY|ID={dkey}|STN={stn_name}|LOC={loc_name}|SH={sh_no}|DRG={drg_no}|REV={rev_label}|HASH={short_hash}"

    # Resolve stamped e-Signatures for live PDF rendering (active pending workflow OR matched approved revision)
    resolved_sigs: Dict = {}
    if status in ("PENDING_ASTE", "PENDING_APPROVAL") and isinstance(pending_wf, dict):
        resolved_sigs = dict(pending_wf.get("signatures") or {})
    elif matched_rev is not None:
        rev_sigs_meta = matched_rev.get("signatures") if isinstance(matched_rev.get("signatures"), dict) else {}
        rev_sig_ck = f"{dkey}::{matched_rev.get('rev', '')}"
        cached_rev_sigs = (st.session_state.get("_vc_rev_sigs_cache") or {}).get(rev_sig_ck)
        if isinstance(cached_rev_sigs, dict) and cached_rev_sigs:
            resolved_sigs = dict(cached_rev_sigs)
        elif rev_sigs_meta:
            resolved_sigs = dict(rev_sigs_meta)

    return {
        "drg_key": dkey,
        "station": stn_name,
        "location": loc_name,
        "drg_no": drg_no,
        "sheet": sh_no,
        "display_id": _vc_display_sheet_id(stn_name, loc_name, sh_no, drg_no),
        "status": status,
        "rev": rev_label,
        "latest_rev": str(latest_approved.get("rev", "")) if latest_approved else "",
        "latest_hash": str(latest_approved.get("short_hash", "")) if latest_approved else "",
        "full_hash": full_hash,
        "short_hash": short_hash,
        "approved_at": approved_at,
        "approved_by": approved_by,
        "signature_mode": sig_mode,
        "signatures": resolved_sigs,
        "qr_payload": qr_payload,
        "verify_tag": verify_tag,
        "pending_workflow": pending_wf,
        "matched_pending": matched_pending,
        "show_stamp": bool(show_stamp),
        "show_draft_watermark": bool(show_draft_watermark),
    }


def vc_publish_revision(
    entered_pin: str,
    meta: Dict[str, str],
    df: pd.DataFrame,
    alterations: List[Dict[str, str]],
    publisher_name: str,
    particulars: str,
    signature_mode: str,
    auto_append_alt: bool,
    symbol_placement: str,
    group_style: str,
    symbol_scale: float,
    show_symbol_pin_nums: bool,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]],
    sheet_id: int = 0,
    signed_pdf_bytes: Optional[bytes] = None,
    symbol_library: Optional[Dict[str, Image.Image]] = None,
    auto_match_keys: Optional[List[str]] = None,
    archive_approved_pdf: bool = True,
    workflow_meta: Optional[Dict] = None,
    skip_pin_check: bool = False,
    preloaded_registry: Optional[Dict] = None,
    forced_rev: str = "",
) -> Tuple[bool, str, Optional[Dict], List[Dict[str, str]]]:
    """Officer PIN gated approval & hybrid publication (Google Sheets/Drive or GitHub registry)."""
    if not skip_pin_check:
        pub_target = str(publisher_name or "").strip() or str(meta.get("APPROVED_BY", "")).strip()
        ok_pin, msg_pin, _ = vc_verify_role_or_personal_pin("APPROVER", pub_target, entered_pin)
        if not ok_pin:
            return False, msg_pin, None, alterations

    stn_name = str(meta.get("STATION", "")).strip()
    loc_name = str(meta.get("LOCATION", "")).strip()
    sh_no = str(meta.get("SHEET", "")).strip() or "001"
    drg_no = str(meta.get("DRG_NO", "")).strip()
    if not stn_name or not loc_name:
        return False, "Please fill both **Station Name** and **Rack / Location ID** in Tab 02 before publishing.", None, alterations

    if preloaded_registry is not None:
        reg, err = preloaded_registry, ""
    else:
        reg, err = vc_load_registry(force_refresh=False, station=stn_name)
        if err and (_gas_is_configured() or _vc_is_github_configured()):
            return False, f"Could not reach central registry before publishing: {err}", None, alterations

    stn_slug = _vc_safe_slug(stn_name).upper()
    loc_slug = _vc_safe_slug(loc_name).upper()
    dkey = _vc_drawing_key(stn_name, loc_name, sh_no)
    drawings = reg.setdefault("drawings", {})
    d_entry = drawings.setdefault(
        dkey,
        {
            "drg_no": drg_no,
            "sheet": sh_no,
            "railway": str(meta.get("RAILWAY", "E.Co.R.")).strip(),
            "division": str(meta.get("DIVISION", "DIV-KUR")).strip(),
            "station": stn_name,
            "location": loc_name,
            "heading": str(meta.get("HEADING", "")).strip(),
            "latest_rev": "",
            "revisions": [],
        },
    )

    revs = d_entry.setdefault("revisions", [])
    existing_rev_codes = {str(r.get("rev", "")).strip().upper() for r in revs}
    forced_u = str(forced_rev or "").strip().upper()
    if forced_u and forced_u not in existing_rev_codes:
        next_rev = forced_u
    else:
        next_rev = _next_revision_code(revs, alterations=(alterations if auto_append_alt else None))
    now_dt = datetime.datetime.now()
    date_str = now_dt.strftime("%d-%m-%Y")
    ts_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    pub_clean = str(publisher_name or "").strip() or str(meta.get("APPROVED_BY", "")).strip() or "CENTRAL PUBLISHER"
    part_clean = str(particulars or "").strip() or ("Initial Issue" if next_rev == "R00" else f"Revision {next_rev}")

    final_alts = [dict(a) for a in (alterations or [])]
    if auto_append_alt:
        final_alts = _upsert_alteration_entry(final_alts, next_rev, date_str, part_clean)

    full_hash, short_hash = compute_sheet_content_hash(
        meta=meta,
        df=df,
        alterations=final_alts,
        symbol_placement=symbol_placement,
        group_style=group_style,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_id=sheet_id,
    )

    for r in reversed(revs):
        if str(r.get("status", "")).upper() == "APPROVED" and str(r.get("full_hash", "")).upper() == full_hash:
            return False, f"This exact drawing content is already published as latest approved revision {r.get('rev')} ({short_hash}).", None, alterations

    slug = f"{stn_slug}_{loc_slug}_SH{_vc_safe_slug(sh_no)}_{next_rev}"
    snap_rel = f"registry/snapshots/{stn_slug}/{slug}.json"
    approved_pdf_name = f"{slug}_APPROVED.pdf"
    signed_pdf_name = f"{slug}_SIGNED.pdf"
    approved_rel = ""
    signed_rel = ""
    drive_approved_id = ""
    drive_approved_url = ""
    drive_signed_id = ""
    drive_signed_url = ""
    use_gas = _gas_is_configured()
    bundle_gas = _gas_can_bundle_save()
    use_gdrive = use_gas or _gdrive_is_configured()
    drive_folders = _gdrive_drawing_folder_parts(meta)
    bundled_pdf_payload = None

    wf_m_pre = dict(workflow_meta or {})
    full_sigs_map = dict(wf_m_pre.get("signatures") or {})
    is_in_app_esign = bool(
        not signed_pdf_bytes
        and (
            "in-app e-signature" in str(signature_mode or "").lower()
            or bool(full_sigs_map.get("approver"))
        )
    )

    # 1. Build clean watermark-free A3 PDF (with stamped 3-level e-Signatures when paperless mode is active!)
    if archive_approved_pdf and not signed_pdf_bytes:
        _, _, _, public_url = _vc_github_config()
        if public_url:
            q_qr = urllib.parse.urlencode({
                "verify": dkey,
                "stn": stn_name,
                "loc": loc_name,
                "sh": sh_no,
                "drg": drg_no,
                "rev": next_rev,
                "hash": short_hash,
            })
            qr_payload = f"{public_url}/?{q_qr}"
        else:
            qr_payload = f"CTR_VERIFY|ID={dkey}|STN={stn_name}|LOC={loc_name}|SH={sh_no}|DRG={drg_no}|REV={next_rev}|HASH={short_hash}|STATUS=APPROVED"
        approved_stamp = {
            "drg_key": dkey,
            "station": stn_name,
            "location": loc_name,
            "drg_no": drg_no,
            "sheet": sh_no,
            "status": "APPROVED",
            "rev": next_rev,
            "full_hash": full_hash,
            "short_hash": short_hash,
            "approved_at": ts_str,
            "approved_by": pub_clean,
            "signature_mode": signature_mode,
            "signatures": full_sigs_map,
            "qr_payload": qr_payload,
            "verify_tag": f"CTR_VERIFY|ID={dkey}|STN={stn_name}|LOC={loc_name}|SH={sh_no}|DRG={drg_no}|REV={next_rev}|HASH={short_hash}|STATUS=APPROVED",
            "show_stamp": True,
            "show_draft_watermark": False,
        }
        approved_pdf_bytes = generate_ctr_pdf(
            [(meta, df)],
            symbol_library or {},
            alterations=final_alts,
            symbol_placement=symbol_placement,
            group_style=group_style,
            auto_match_keys=auto_match_keys,
            symbol_scale=symbol_scale,
            show_symbol_pin_nums=show_symbol_pin_nums,
            symbol_adjustments=symbol_adjustments,
            sheet_ids=[sheet_id],
            vc_stamps=[approved_stamp],
        )
        if is_in_app_esign:
            # Paperless In-App e-Signature: archive directly as the official _SIGNED.pdf (0 pending uploads!)
            signed_pdf_bytes = approved_pdf_bytes
        elif bundle_gas:
            bundled_pdf_payload = {
                "kind": "approved",
                "rev_code": next_rev,
                "filename": approved_pdf_name,
                "mime_type": "application/pdf",
                "folder_parts": drive_folders,
                "replace_existing": True,
                "content_b64": base64.b64encode(approved_pdf_bytes).decode("ascii"),
            }
        elif use_gdrive:
            if use_gas:
                g_res, g_err = _gas_upload_binary(
                    approved_pdf_name, approved_pdf_bytes, "application/pdf", drive_folders, replace_existing=True
                )
            else:
                g_res, g_err = _gdrive_upload_binary(
                    approved_pdf_name, approved_pdf_bytes, "application/pdf", drive_folders, replace_existing=True
                )
            if not g_res:
                return False, f"Google Drive upload failed for Approved PDF: {g_err}", None, alterations
            drive_approved_id = str(g_res["id"])
            drive_approved_url = str(g_res.get("webViewLink", ""))
        else:
            approved_rel = f"registry/approved_pdfs/{stn_slug}/{approved_pdf_name}"
            ok_apdf, msg_apdf = _vc_write_file_bytes(
                approved_rel,
                approved_pdf_bytes,
                f"CTR Archive Approved PDF {drg_no} SH-{sh_no} {next_rev}",
            )
            if not ok_apdf:
                return False, f"Failed to archive Approved PDF: {msg_apdf}", None, alterations

    # 2. Optionally upload DSC-signed or wet-signed scanned PDF (bundled into save_station_drawing when supported!)
    if signed_pdf_bytes:
        if bundle_gas:
            bundled_pdf_payload = {
                "kind": "signed",
                "rev_code": next_rev,
                "filename": signed_pdf_name,
                "mime_type": "application/pdf",
                "folder_parts": drive_folders,
                "replace_existing": True,
                "content_b64": base64.b64encode(signed_pdf_bytes).decode("ascii"),
            }
        elif use_gdrive:
            if use_gas:
                gs_res, gs_err = _gas_upload_binary(
                    signed_pdf_name, signed_pdf_bytes, "application/pdf", drive_folders, replace_existing=True
                )
            else:
                gs_res, gs_err = _gdrive_upload_binary(
                    signed_pdf_name, signed_pdf_bytes, "application/pdf", drive_folders, replace_existing=True
                )
            if not gs_res:
                return False, f"Google Drive upload failed for Signed PDF: {gs_err}", None, alterations
            drive_signed_id = str(gs_res["id"])
            drive_signed_url = str(gs_res.get("webViewLink", ""))
        else:
            signed_rel = f"registry/signed_pdfs/{stn_slug}/{signed_pdf_name}"
            ok_pdf, msg_pdf = _vc_write_file_bytes(
                signed_rel,
                signed_pdf_bytes,
                f"CTR Archive Signed PDF {drg_no} SH-{sh_no} {next_rev}",
            )
            if not ok_pdf:
                return False, f"Failed to archive Signed PDF: {msg_pdf}", None, alterations

    # 3. Write lightweight immutable JSON snapshot to GitHub / local registry
    clean_df = sanitize_for_render(df)
    rows_out = []
    if not clean_df.empty:
        for _, r in clean_df.iterrows():
            rows_out.append({
                "RowID": str(r["RowID"]),
                "Start": int(r["Start"]) if pd.notna(r["Start"]) else None,
                "End": int(r["End"]) if pd.notna(r["End"]) else None,
                "Function": str(r["Function"]),
                "GroupHeader": str(r["GroupHeader"]),
                "TopCable": str(r["TopCable"]),
                "Looped": bool(r["Looped"]),
                "CableDetail": str(r["CableDetail"]),
                "Symbol": str(r["Symbol"]),
            })

    sheet_adjs_out = {}
    for k, v in (symbol_adjustments or {}).items():
        if len(k) == 4 and int(k[0]) == int(sheet_id):
            sheet_adjs_out[f"{k[1]}|{k[2]}|{k[3]}"] = dict(v)

    wf_m = dict(workflow_meta or {})
    snapshot_obj = {
        "schema": "CTR_SNAPSHOT_V2",
        "drg_key": dkey,
        "rev": next_rev,
        "full_hash": full_hash,
        "short_hash": short_hash,
        "checked_by": str(wf_m.get("checked_by", "")).strip(),
        "checked_at": str(wf_m.get("checked_at", "")).strip(),
        "sse_remarks": str(wf_m.get("sse_remarks", "")).strip(),
        "verified_by": str(wf_m.get("verified_by", "")).strip(),
        "verified_at": str(wf_m.get("verified_at", "")).strip(),
        "aste_remarks": str(wf_m.get("aste_remarks", "")).strip(),
        "approved_at": ts_str,
        "approved_date": date_str,
        "approved_by": pub_clean,
        "approved_remarks": str(wf_m.get("approved_remarks", "")).strip(),
        "workflow_audit": list(wf_m.get("audit_trail") or []),
        "particulars": part_clean,
        "signature_mode": signature_mode,
        "signatures": full_sigs_map,
        "meta": dict(meta),
        "rows": rows_out,
        "alterations": final_alts,
        "render_settings": {
            "symbol_placement": symbol_placement,
            "group_style": group_style,
            "symbol_scale": round(float(symbol_scale), 3),
            "show_symbol_pin_nums": bool(show_symbol_pin_nums),
            "symbol_adjustments": sheet_adjs_out,
        },
    }
    snap_bytes = json.dumps(snapshot_obj, ensure_ascii=False).encode("utf-8")
    bundled_snap_payload = None
    if bundle_gas:
        bundled_snap_payload = {
            "rel_path": snap_rel,
            "target": "revision",
            "content_b64": base64.b64encode(snap_bytes).decode("ascii"),
        }
    else:
        ok_snap, msg_snap = _vc_write_file_bytes(
            snap_rel,
            snap_bytes,
            f"CTR Publish {drg_no} SH-{sh_no} {next_rev} ({short_hash}) snapshot",
        )
        if not ok_snap:
            return False, f"Failed to write snapshot: {msg_snap}", None, alterations

    # 4. Mark prior active revisions as SUPERSEDED and commit updated central registry (1 bundled call on Apps Script!)
    for r in revs:
        if str(r.get("status", "")).upper() == "APPROVED":
            r["status"] = "SUPERSEDED"
            r["superseded_by"] = next_rev
            r["superseded_at"] = ts_str

    will_have_approved = bool(approved_rel or drive_approved_id or (bundled_pdf_payload and bundled_pdf_payload["kind"] == "approved"))
    will_have_signed = bool(signed_rel or drive_signed_id or (bundled_pdf_payload and bundled_pdf_payload["kind"] == "signed"))
    new_rec = {
        "rev": next_rev,
        "status": "APPROVED",
        "full_hash": full_hash,
        "short_hash": short_hash,
        "signing_full_hash": str(wf_m.get("signing_full_hash", "")).strip().upper(),
        "signing_short_hash": str(wf_m.get("signing_short_hash", "")).strip().upper(),
        "checked_by": str(wf_m.get("checked_by", "")).strip(),
        "checked_at": str(wf_m.get("checked_at", "")).strip(),
        "sse_remarks": str(wf_m.get("sse_remarks", "")).strip(),
        "verified_by": str(wf_m.get("verified_by", "")).strip(),
        "verified_at": str(wf_m.get("verified_at", "")).strip(),
        "aste_remarks": str(wf_m.get("aste_remarks", "")).strip(),
        "approved_at": ts_str,
        "approved_date": date_str,
        "approved_by": pub_clean,
        "approved_remarks": str(wf_m.get("approved_remarks", "")).strip(),
        "workflow_audit": list(wf_m.get("audit_trail") or []),
        "particulars": part_clean,
        "signature_mode": signature_mode,
        "signatures": _vc_strip_sig_images(full_sigs_map),
        "snapshot_path": snap_rel,
        "snapshot_file_id": (st.session_state.get("_gas_last_written_file") or {}).get("id", "") if (use_gas and not bundle_gas) else "",
        "snapshot_url": (st.session_state.get("_gas_last_written_file") or {}).get("url", "") if (use_gas and not bundle_gas) else "",
        "approved_pdf_path": approved_rel,
        "approved_pdf_name": approved_pdf_name if will_have_approved else "",
        "drive_approved_file_id": drive_approved_id,
        "drive_approved_url": drive_approved_url,
        "signed_pdf_path": signed_rel,
        "signed_pdf_name": signed_pdf_name if will_have_signed else "",
        "drive_signed_file_id": drive_signed_id,
        "drive_signed_url": drive_signed_url,
        "signed_pdf_uploaded_at": ts_str if will_have_signed else "",
    }
    revs.append(new_rec)
    d_entry["railway"] = str(meta.get("RAILWAY", "E.Co.R.")).strip()
    d_entry["division"] = str(meta.get("DIVISION", "DIV-KUR")).strip()
    d_entry["station"] = str(meta.get("STATION", "")).strip()
    d_entry["location"] = str(meta.get("LOCATION", "")).strip()
    d_entry["heading"] = str(meta.get("HEADING", "")).strip()
    d_entry["latest_rev"] = next_rev
    d_entry.pop("pending_workflow", None)

    ok_reg, msg_reg = vc_save_registry(
        reg,
        f"CTR Approve {drg_no} SH-{sh_no} {next_rev} ({short_hash})",
        changed_dkey=dkey,
        changed_entry=d_entry,
        snapshot_file=bundled_snap_payload,
        upload_pdf=bundled_pdf_payload,
    )
    if ok_reg and isinstance(d_entry.get("revisions"), list) and d_entry["revisions"]:
        new_rec = d_entry["revisions"][-1]
    if not ok_reg:
        return False, f"Failed to update central registry: {msg_reg}", None, alterations

    # 5. Best-effort mirror of Master Drawing Register (.xlsx) when using OAuth2 Drive (Apps Script updates live Google Sheets directly)
    drive_note = ""
    pdf_kind_lbl = "Signed PDF" if signed_pdf_bytes else "Approved PDF"
    if use_gas:
        drive_note = f" {pdf_kind_lbl} archived to 5 TB Google Drive."
    elif use_gdrive:
        drive_note = f" {pdf_kind_lbl} archived to Google Drive."
        try:
            _, _, _, root_name = _gdrive_config()
            reg_xlsx = vc_build_master_register_xlsx(reg)
            _gdrive_upload_binary(
                "_Master_Drawing_Register.xlsx",
                reg_xlsx,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                [root_name],
                replace_existing=True,
            )
        except Exception:
            pass

    if full_sigs_map:
        st.session_state.setdefault("_vc_rev_sigs_cache", {})[f"{dkey}::{next_rev}"] = dict(full_sigs_map)
    return True, f"Published **{_vc_display_sheet_id(stn_name, loc_name, sh_no, drg_no)} · {next_rev}** (`{short_hash}`). {msg_reg}{drive_note}", new_rec, final_alts


def _vc_serialize_sheet_snapshot(
    dkey: str,
    target_rev: str,
    full_hash: str,
    short_hash: str,
    meta: Dict[str, str],
    df: pd.DataFrame,
    alterations: List[Dict[str, str]],
    symbol_placement: str,
    group_style: str,
    symbol_scale: float,
    show_symbol_pin_nums: bool,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]],
    sheet_id: int = 0,
) -> Dict:
    clean_df = sanitize_for_render(df)
    rows_out = []
    if not clean_df.empty:
        for _, r in clean_df.iterrows():
            rows_out.append({
                "RowID": str(r["RowID"]),
                "Start": int(r["Start"]) if pd.notna(r["Start"]) else None,
                "End": int(r["End"]) if pd.notna(r["End"]) else None,
                "Function": str(r["Function"]),
                "GroupHeader": str(r["GroupHeader"]),
                "TopCable": str(r["TopCable"]),
                "Looped": bool(r["Looped"]),
                "CableDetail": str(r["CableDetail"]),
                "Symbol": str(r["Symbol"]),
            })
    sheet_adjs_out = {}
    for k, v in (symbol_adjustments or {}).items():
        if len(k) == 4 and int(k[0]) == int(sheet_id):
            sheet_adjs_out[f"{k[1]}|{k[2]}|{k[3]}"] = dict(v)
    return {
        "schema": "CTR_PENDING_SNAPSHOT_V1",
        "drg_key": dkey,
        "target_rev": target_rev,
        "draft_full_hash": full_hash,
        "draft_short_hash": short_hash,
        "meta": dict(meta),
        "rows": rows_out,
        "alterations": [dict(a) for a in (alterations or [])],
        "render_settings": {
            "symbol_placement": symbol_placement,
            "group_style": group_style,
            "symbol_scale": round(float(symbol_scale), 3),
            "show_symbol_pin_nums": bool(show_symbol_pin_nums),
            "symbol_adjustments": sheet_adjs_out,
        },
    }


def vc_sse_submit_for_checking(
    entered_pin: str,
    meta: Dict[str, str],
    df: pd.DataFrame,
    alterations: List[Dict[str, str]],
    sse_name: str,
    particulars: str,
    sse_remarks: str,
    signature_mode: str,
    auto_append_alt: bool,
    symbol_placement: str,
    group_style: str,
    symbol_scale: float,
    show_symbol_pin_nums: bool,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]],
    sheet_id: int = 0,
    forward_to_aste: str = "",
    sse_sig_b64: Optional[str] = None,
    workflow_pdf_bytes: Optional[bytes] = None,
    workflow_pdf_name: str = "",
) -> Tuple[bool, str, Optional[Dict]]:
    """Level 1 (SSE): Lock draft snapshot & forward to a specific ASTE for Level 2 verification."""
    sse_cand = str(sse_name or "").strip() or str(meta.get("CHECKED_1", "")).strip() or "SSE/SIGNAL"
    ok_pin, msg_pin, sse_canon = vc_verify_role_or_personal_pin("SSE", sse_cand, entered_pin)
    if not ok_pin:
        return False, msg_pin, None
    sse_name = sse_canon or sse_cand

    stn_name = str(meta.get("STATION", "")).strip()
    loc_name = str(meta.get("LOCATION", "")).strip()
    sh_no = str(meta.get("SHEET", "")).strip() or "001"
    drg_no = str(meta.get("DRG_NO", "")).strip()
    if not stn_name or not loc_name:
        return False, "Please fill both **Station Name** and **Rack / Location ID** in Tab 02 before forwarding.", None

    reg, err = vc_load_registry(force_refresh=False, station=stn_name)
    if err and (_gas_is_configured() or _vc_is_github_configured()):
        return False, f"Could not reach central registry: {err}", None

    stn_slug = _vc_safe_slug(stn_name).upper()
    loc_slug = _vc_safe_slug(loc_name).upper()
    dkey = _vc_drawing_key(stn_name, loc_name, sh_no)
    drawings = reg.setdefault("drawings", {})
    d_entry = drawings.setdefault(
        dkey,
        {
            "drg_no": drg_no,
            "sheet": sh_no,
            "railway": str(meta.get("RAILWAY", "E.Co.R.")).strip(),
            "division": str(meta.get("DIVISION", "DIV-KUR")).strip(),
            "station": stn_name,
            "location": loc_name,
            "heading": str(meta.get("HEADING", "")).strip(),
            "latest_rev": "",
            "revisions": [],
        },
    )

    revs = d_entry.setdefault("revisions", [])
    prev_pw_existing = d_entry.get("pending_workflow") if isinstance(d_entry.get("pending_workflow"), dict) else {}
    existing_rev_codes = {str(r.get("rev", "")).strip().upper() for r in revs}
    if (
        str(prev_pw_existing.get("stage", "")).upper() == "RETURNED"
        and str(prev_pw_existing.get("target_rev", "")).strip()
        and str(prev_pw_existing.get("target_rev", "")).strip().upper() not in existing_rev_codes
    ):
        next_rev = str(prev_pw_existing["target_rev"]).strip().upper()
    else:
        next_rev = _next_revision_code(revs, alterations=alterations)
    now_dt = datetime.datetime.now()
    date_str = now_dt.strftime("%d-%m-%Y")
    ts_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    sse_clean = str(sse_name or "").strip() or str(meta.get("CHECKED_1", "")).strip() or "SSE/SIGNAL"
    aste_target = str(forward_to_aste or "").strip() or str(meta.get("CHECKED_2", "")).strip() or "ASTE/DSTE"
    part_clean = str(particulars or "").strip() or ("Initial Issue" if next_rev == "R00" else f"Revision {next_rev}")
    is_esign_mode = "in-app e-signature" in str(signature_mode or "").lower()
    rem_clean = str(sse_remarks or "").strip() or (
        f"Checked, e-Signed in app & forwarded to {aste_target}" if is_esign_mode
        else f"Checked, signed hard copy & forwarded to {aste_target}"
    )

    # Check if raw drawing already matches latest approved revision before logging revision row
    raw_full_hash, raw_short_hash = compute_sheet_content_hash(
        meta=meta,
        df=df,
        alterations=alterations,
        symbol_placement=symbol_placement,
        group_style=group_style,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_id=sheet_id,
    )
    for r in reversed(revs):
        if str(r.get("status", "")).upper() == "APPROVED" and str(r.get("full_hash", "")).upper() == raw_full_hash:
            return False, f"This exact sheet is already published as latest approved revision **{r.get('rev')}** (`{raw_short_hash}`).", None

    # Always log/update the Revision # + Date entry in the upper ALTERATION column before hashing
    # so the printed signing PDF shows the exact Rxx + Date and keeps the identical hash after approval.
    locked_alts = _upsert_alteration_entry(alterations, next_rev, date_str, part_clean)
    alt_appended_now = True

    full_hash, short_hash = compute_sheet_content_hash(
        meta=meta,
        df=df,
        alterations=locked_alts,
        symbol_placement=symbol_placement,
        group_style=group_style,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_id=sheet_id,
    )

    slug = f"{stn_slug}_{loc_slug}_SH{_vc_safe_slug(sh_no)}_{next_rev}_PENDING"
    snap_rel = f"registry/pending/{stn_slug}/{slug}.json"
    sse_sig_rec = {
        "by": sse_clean,
        "at": ts_str,
        "date": date_str,
        "mode": ("in_app_esign" if is_esign_mode else "hard_copy"),
        "sig_b64": str(sse_sig_b64 or "").strip() if is_esign_mode else "",
    }
    init_signatures = {"sse": sse_sig_rec} if is_esign_mode else {}
    snap_obj = _vc_serialize_sheet_snapshot(
        dkey=dkey,
        target_rev=next_rev,
        full_hash=full_hash,
        short_hash=short_hash,
        meta=meta,
        df=df,
        alterations=locked_alts,
        symbol_placement=symbol_placement,
        group_style=group_style,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_id=sheet_id,
    )
    snap_obj["signatures"] = init_signatures
    use_gas = _gas_is_configured()
    bundle_gas = _gas_can_bundle_save()
    snap_bytes = json.dumps(snap_obj, ensure_ascii=False).encode("utf-8")
    bundled_snap = None
    if bundle_gas:
        bundled_snap = {
            "rel_path": snap_rel,
            "target": "pending",
            "content_b64": base64.b64encode(snap_bytes).decode("ascii"),
        }
    else:
        ok_snap, msg_snap = _vc_write_file_bytes(
            snap_rel,
            snap_bytes,
            f"CTR SSE Forward {dkey} {next_rev} ({short_hash})",
        )
        if not ok_snap:
            return False, f"Failed to save pending snapshot: {msg_snap}", None

    prev_pw = d_entry.get("pending_workflow") if isinstance(d_entry.get("pending_workflow"), dict) else {}
    audit_trail = list(prev_pw.get("audit_trail") or [])
    audit_trail.append({
        "stage": "SSE_CHECKED",
        "role": "SSE",
        "by": sse_clean,
        "to": aste_target,
        "at": ts_str,
        "remarks": rem_clean,
        "hash": short_hash,
    })

    pw_rec = {
        "stage": "PENDING_ASTE",
        "target_rev": next_rev,
        "draft_full_hash": full_hash,
        "draft_short_hash": short_hash,
        "particulars": part_clean,
        "signature_mode": signature_mode,
        "auto_append_alt": bool(auto_append_alt),
        "alt_already_appended": bool(alt_appended_now),
        "snapshot_path": snap_rel,
        "snapshot_file_id": (st.session_state.get("_gas_last_written_file") or {}).get("id", "") if (use_gas and not bundle_gas) else "",
        "snapshot_url": (st.session_state.get("_gas_last_written_file") or {}).get("url", "") if (use_gas and not bundle_gas) else "",
        "sse_checked_by": sse_clean,
        "sse_checked_at": ts_str,
        "sse_remarks": rem_clean,
        "forwarded_to_aste": aste_target,
        "aste_verified_by": "",
        "aste_verified_at": "",
        "aste_remarks": "",
        "forwarded_to_officer": "",
        "pending_with_role": "ASTE",
        "pending_with_user": aste_target,
        "returned_by": "",
        "returned_role": "",
        "returned_at": "",
        "return_remarks": "",
        "signatures": init_signatures,
        "workflow_pdf_path": "",
        "workflow_pdf_file_id": "",
        "workflow_pdf_name": "",
        "workflow_pdf_by": "",
        "workflow_pdf_at": "",
        "workflow_pdf_stage": "",
        "audit_trail": audit_trail,
    }
    if workflow_pdf_bytes:
        w_rel, w_fid, w_fname, w_err = vc_save_workflow_pdf(
            meta, dkey, next_rev, "SSE", workflow_pdf_bytes, orig_filename=workflow_pdf_name
        )
        if w_err:
            return False, f"Failed to upload SSE signed PDF: {w_err}", None
        pw_rec["workflow_pdf_path"] = w_rel
        pw_rec["workflow_pdf_file_id"] = w_fid
        pw_rec["workflow_pdf_name"] = w_fname
        pw_rec["workflow_pdf_by"] = sse_clean
        pw_rec["workflow_pdf_at"] = ts_str
        pw_rec["workflow_pdf_stage"] = "SSE"
    d_entry["railway"] = str(meta.get("RAILWAY", "E.Co.R.")).strip()
    d_entry["division"] = str(meta.get("DIVISION", "DIV-KUR")).strip()
    d_entry["station"] = stn_name
    d_entry["location"] = loc_name
    d_entry["drg_no"] = drg_no
    d_entry["heading"] = str(meta.get("HEADING", "")).strip()
    d_entry["pending_workflow"] = pw_rec

    ok_reg, msg_reg = vc_save_registry(
        reg,
        f"CTR SSE Checked {dkey} {next_rev} ({short_hash})",
        changed_dkey=dkey,
        changed_entry=d_entry,
        snapshot_file=bundled_snap,
    )
    if ok_reg and isinstance(d_entry.get("pending_workflow"), dict):
        pw_rec = d_entry["pending_workflow"]
    if not ok_reg:
        return False, f"Failed to update central registry: {msg_reg}", None

    st.session_state.pop("_vc_snapshot_cache", None)
    st.session_state["_vc_last_sse_forward"] = {
        "dkey": dkey,
        "rev": next_rev,
        "short_hash": short_hash,
        "forwarded_to": aste_target,
        "alterations": locked_alts,
    }
    done_msg = (
        f"**Level 1 Complete (SSE e-Signed):** Locked **{next_rev}** (`{short_hash}`), stamped SSE e-Signature, and forwarded online to **{aste_target}**. {msg_reg}"
        if is_esign_mode
        else f"**Level 1 Complete (SSE):** Locked **{next_rev}** (`{short_hash}`) and forwarded to **{aste_target}**. Please print the clean watermark-free A3 signing copy below, sign in ink, and send it physically to ASTE/DSTE. {msg_reg}"
    )
    return True, done_msg, pw_rec


def vc_aste_verify_and_forward(
    entered_pin: str,
    station: str,
    location: str,
    sheet_no: str,
    aste_name: str,
    aste_remarks: str = "",
    forward_to_officer: str = "",
    aste_sig_b64: Optional[str] = None,
    workflow_pdf_bytes: Optional[bytes] = None,
    workflow_pdf_name: str = "",
    manual_confirm_hash: str = "",
) -> Tuple[bool, str, Optional[Dict]]:
    """Level 2 (ASTE/DSTE): Check & sign hard copy and forward to Dy.CSTE/Sr.DSTE for approval."""
    aste_cand = str(aste_name or "").strip() or "ASTE/DSTE"
    ok_pin, msg_pin, aste_canon = vc_verify_role_or_personal_pin("ASTE", aste_cand, entered_pin)
    if not ok_pin:
        return False, msg_pin, None

    stn_clean = str(station or "").strip()
    loc_clean = str(location or "").strip()
    sh_clean = str(sheet_no or "").strip() or "001"
    dkey = _vc_drawing_key(stn_clean, loc_clean, sh_clean)
    reg, err = vc_load_registry(force_refresh=False, station=stn_clean)
    d_entry = (reg.get("drawings") or {}).get(dkey)
    if not d_entry:
        reg, err = vc_load_registry(force_refresh=True, station=stn_clean)
        if err and (_gas_is_configured() or _vc_is_github_configured()):
            return False, f"Could not reach central registry: {err}", None
        d_entry = (reg.get("drawings") or {}).get(dkey)
    pw = (d_entry or {}).get("pending_workflow") if isinstance((d_entry or {}).get("pending_workflow"), dict) else None
    if not d_entry or not pw:
        return False, f"No pending SSE submission found for `{dkey}`.", None
    if str(pw.get("stage", "")).upper() != "PENDING_ASTE":
        return False, f"Cannot check at ASTE/DSTE stage — current stage is `{vc_format_stage_label(pw.get('stage', ''))}`.", None

    if workflow_pdf_bytes:
        ok_pdf_chk, msg_pdf_chk, _ = vc_validate_uploaded_pdf(
            pdf_bytes=workflow_pdf_bytes,
            expected_dkey=dkey,
            expected_hashes=[pw.get("draft_short_hash", "")],
            expected_rev=str(pw.get("target_rev", "")),
            expected_station=d_entry.get("station", stn_clean),
            expected_location=d_entry.get("location", loc_clean),
            expected_sheet=d_entry.get("sheet", sh_clean),
            manual_confirm_hash=manual_confirm_hash,
            filename=workflow_pdf_name,
        )
        if not ok_pdf_chk:
            return False, msg_pdf_chk, None

    now_dt = datetime.datetime.now()
    ts_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    date_str = now_dt.strftime("%d-%m-%Y")
    aste_clean = aste_canon or aste_cand
    off_target = str(forward_to_officer or "").strip() or DEFAULT_META.get("APPROVED_BY", "DY.CSTE/C/BBS")
    orig_aste = str(pw.get("forwarded_to_aste", "") or "").strip()
    is_esign_mode = (
        "in-app e-signature" in str(pw.get("signature_mode", "") or "").lower()
        or bool(aste_sig_b64)
        or bool((pw.get("signatures") or {}).get("sse"))
    )
    rem_clean = str(aste_remarks or "").strip() or (
        f"Checked, e-Signed in app & forwarded to {off_target}" if is_esign_mode
        else f"Checked, signed hard copy & forwarded to {off_target}"
    )
    if orig_aste and orig_aste.upper() != aste_clean.upper():
        rem_clean = f"{rem_clean} [Acting for {orig_aste}]"

    pw["stage"] = "PENDING_APPROVAL"
    pw["aste_verified_by"] = aste_clean
    pw["aste_verified_at"] = ts_str
    pw["aste_remarks"] = rem_clean
    pw["forwarded_to_officer"] = off_target
    pw["pending_with_role"] = "APPROVER"
    pw["pending_with_user"] = off_target
    if is_esign_mode and not workflow_pdf_bytes:
        sigs_cur = dict(pw.get("signatures") or {})
        sigs_cur["aste"] = {
            "by": aste_clean,
            "at": ts_str,
            "date": date_str,
            "mode": "in_app_esign",
            "sig_b64": str(aste_sig_b64 or "").strip(),
        }
        pw["signatures"] = sigs_cur
    if workflow_pdf_bytes:
        meta_stub_a = {"STATION": stn_clean, "LOCATION": loc_clean, "SHEET": sh_clean}
        w_rel, w_fid, w_fname, w_err = vc_save_workflow_pdf(
            meta_stub_a, dkey, str(pw.get("target_rev", "R00")), "ASTE", workflow_pdf_bytes, orig_filename=workflow_pdf_name
        )
        if w_err:
            return False, f"Failed to save ASTE/DSTE signed PDF: {w_err}", None
        pw["workflow_pdf_path"] = w_rel
        pw["workflow_pdf_file_id"] = w_fid
        pw["workflow_pdf_name"] = w_fname
        pw["workflow_pdf_by"] = aste_clean
        pw["workflow_pdf_at"] = ts_str
        pw["workflow_pdf_stage"] = "ASTE"
        st.session_state.pop("_vc_rev_pdf_cache", None)
    pw.setdefault("audit_trail", []).append({
        "stage": "ASTE_VERIFIED",
        "role": "ASTE",
        "by": aste_clean,
        "to": off_target,
        "at": ts_str,
        "remarks": rem_clean,
        "hash": pw.get("draft_short_hash", ""),
    })

    ok_reg, msg_reg = vc_save_registry(
        reg,
        f"CTR ASTE Verified {dkey} {pw.get('target_rev', '')}",
        changed_dkey=dkey,
        changed_entry=d_entry,
    )
    if not ok_reg:
        return False, f"Failed to update central registry: {msg_reg}", None

    l2_msg = (
        f"**Level 2 Complete (ASTE/DSTE e-Signed):** Checked & stamped e-Signature by **{aste_clean}** — forwarded online **{_vc_display_sheet_id(stn_clean, loc_clean, sh_clean, d_entry.get('drg_no', ''))} · {pw.get('target_rev', '')}** (`{pw.get('draft_short_hash', '')}`) to **{off_target}**. {msg_reg}"
        if is_esign_mode
        else f"**Level 2 Complete (ASTE/DSTE):** Checked & signed hard copy sent by **{aste_clean}** — forwarded **{_vc_display_sheet_id(stn_clean, loc_clean, sh_clean, d_entry.get('drg_no', ''))} · {pw.get('target_rev', '')}** (`{pw.get('draft_short_hash', '')}`) to **{off_target}**. {msg_reg}"
    )
    return True, l2_msg, pw


def vc_workflow_return(
    role: str,
    entered_pin: str,
    station: str,
    location: str,
    sheet_no: str,
    returned_by: str,
    return_remarks: str,
) -> Tuple[bool, str, Optional[Dict]]:
    """Return a pending submission back to SSE/Drafter with mandatory remarks."""
    role_u = str(role or "").strip().upper()
    if role_u not in ("ASTE", "APPROVER"):
        return False, "Only ASTE/DSTE or Dy.CSTE/Sr.DSTE can return a pending submission.", None
    by_cand = str(returned_by or "").strip() or role_u
    ok_pin, msg_pin, by_canon = vc_verify_role_or_personal_pin(role_u, by_cand, entered_pin)
    if not ok_pin:
        return False, msg_pin, None
    returned_by = by_canon or by_cand
    rem_clean = str(return_remarks or "").strip()
    if not rem_clean:
        return False, "Please enter clear **Return Remarks** explaining what needs correction before returning.", None

    stn_clean = str(station or "").strip()
    loc_clean = str(location or "").strip()
    sh_clean = str(sheet_no or "").strip() or "001"
    dkey = _vc_drawing_key(stn_clean, loc_clean, sh_clean)
    reg, err = vc_load_registry(force_refresh=False, station=stn_clean)
    d_entry = (reg.get("drawings") or {}).get(dkey)
    if not d_entry:
        reg, err = vc_load_registry(force_refresh=True, station=stn_clean)
        if err and (_gas_is_configured() or _vc_is_github_configured()):
            return False, f"Could not reach central registry: {err}", None
        d_entry = (reg.get("drawings") or {}).get(dkey)
    pw = (d_entry or {}).get("pending_workflow") if isinstance((d_entry or {}).get("pending_workflow"), dict) else None
    if not d_entry or not pw:
        return False, f"No pending submission found for `{dkey}`.", None

    cur_stage = str(pw.get("stage", "")).upper()
    if role_u == "ASTE" and cur_stage != "PENDING_ASTE":
        return False, f"ASTE/DSTE can only return sheets in `Pending ASTE/DSTE Check` (current: `{vc_format_stage_label(cur_stage)}`).", None
    if role_u == "APPROVER" and cur_stage != "PENDING_APPROVAL":
        return False, f"Dy.CSTE/Sr.DSTE can only return sheets in `Pending Dy.CSTE/Sr.DSTE Approval` (current: `{vc_format_stage_label(cur_stage)}`).", None

    ts_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    by_clean = str(returned_by or "").strip() or role_u
    target_sse = str(pw.get("sse_checked_by", "") or "").strip()
    pw["stage"] = "RETURNED"
    pw["returned_by"] = by_clean
    pw["returned_role"] = role_u
    pw["returned_at"] = ts_str
    pw["return_remarks"] = rem_clean
    pw["pending_with_role"] = "SSE"
    pw["pending_with_user"] = target_sse
    pw.setdefault("audit_trail", []).append({
        "stage": "RETURNED",
        "role": role_u,
        "by": by_clean,
        "to": target_sse,
        "at": ts_str,
        "remarks": rem_clean,
        "hash": pw.get("draft_short_hash", ""),
    })

    ok_reg, msg_reg = vc_save_registry(
        reg,
        f"CTR Returned by {role_u} {dkey} {pw.get('target_rev', '')}",
        changed_dkey=dkey,
        changed_entry=d_entry,
    )
    if not ok_reg:
        return False, f"Failed to update central registry: {msg_reg}", None

    return (
        True,
        f"Returned **{_vc_display_sheet_id(stn_clean, loc_clean, sh_clean, d_entry.get('drg_no', ''))}** to SSE by **{by_clean} ({vc_format_role_label(role_u)})**. Remarks: *{rem_clean}*. {msg_reg}",
        pw,
    )


def vc_officer_approve_pending(
    entered_pin: str,
    station: str,
    location: str,
    sheet_no: str,
    officer_name: str,
    officer_remarks: str = "",
    signed_pdf_bytes: Optional[bytes] = None,
    symbol_library: Optional[Dict[str, Image.Image]] = None,
    auto_match_keys: Optional[List[str]] = None,
    officer_sig_b64: Optional[str] = None,
    use_in_app_esign: bool = False,
    signed_pdf_filename: str = "",
    manual_confirm_hash: str = "",
) -> Tuple[bool, str, Optional[Dict], Optional[Dict]]:
    """Level 3 (Approving Officer): Final approval & publication directly from the locked SSE+ASTE snapshot."""
    off_cand = str(officer_name or "").strip()
    ok_pin, msg_pin, off_canon = vc_verify_role_or_personal_pin("APPROVER", off_cand, entered_pin)
    if not ok_pin:
        return False, msg_pin, None, None
    officer_name = off_canon or off_cand

    stn_clean = str(station or "").strip()
    loc_clean = str(location or "").strip()
    sh_clean = str(sheet_no or "").strip() or "001"
    dkey = _vc_drawing_key(stn_clean, loc_clean, sh_clean)
    reg, err = vc_load_registry(force_refresh=False, station=stn_clean)
    d_entry = (reg.get("drawings") or {}).get(dkey)
    if not d_entry:
        reg, err = vc_load_registry(force_refresh=True, station=stn_clean)
        if err and (_gas_is_configured() or _vc_is_github_configured()):
            return False, f"Could not reach central registry: {err}", None, None
        d_entry = (reg.get("drawings") or {}).get(dkey)
    pw = (d_entry or {}).get("pending_workflow") if isinstance((d_entry or {}).get("pending_workflow"), dict) else None
    if not d_entry or not pw:
        return False, f"No pending submission found for `{dkey}`.", None, None
    if str(pw.get("stage", "")).upper() != "PENDING_APPROVAL":
        return False, f"Final approval requires SSE and ASTE/DSTE checking first (current stage: `{vc_format_stage_label(pw.get('stage', ''))}`).", None, None

    if signed_pdf_bytes:
        ok_pdf_chk, msg_pdf_chk, _ = vc_validate_uploaded_pdf(
            pdf_bytes=signed_pdf_bytes,
            expected_dkey=dkey,
            expected_hashes=[pw.get("draft_short_hash", "")],
            expected_rev=str(pw.get("target_rev", "")),
            expected_station=d_entry.get("station", stn_clean),
            expected_location=d_entry.get("location", loc_clean),
            expected_sheet=d_entry.get("sheet", sh_clean),
            manual_confirm_hash=manual_confirm_hash,
            filename=signed_pdf_filename,
        )
        if not ok_pdf_chk:
            return False, msg_pdf_chk, None, None

    snap_data, snap_err = vc_load_snapshot(pw.get("snapshot_path", ""), pw.get("snapshot_file_id", ""))
    if not snap_data:
        return False, f"Unable to load locked SSE + ASTE/DSTE snapshot for approval: {snap_err}", None, None

    snap_meta = dict(DEFAULT_META)
    snap_meta.update(snap_data.get("meta") or {})
    snap_df = normalize_editor_df(pd.DataFrame(snap_data.get("rows", []), columns=TERMINAL_COLUMNS))
    snap_alts = list(snap_data.get("alterations") or [])
    rs = snap_data.get("render_settings") or {}
    snap_adjs = {}
    for sk, sv in (rs.get("symbol_adjustments") or {}).items():
        parts = str(sk).split("|")
        if len(parts) == 3:
            try:
                snap_adjs[(0, parts[0], int(parts[1]), int(parts[2]))] = dict(sv)
            except Exception:
                pass

    now_dt = datetime.datetime.now()
    ts_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    date_str = now_dt.strftime("%d-%m-%Y")
    off_clean = str(officer_name or "").strip() or str(snap_meta.get("APPROVED_BY", "")).strip() or "DY.CSTE/C/BBS"
    orig_off = str(pw.get("forwarded_to_officer", "") or "").strip()
    is_esign_final = bool(
        use_in_app_esign
        and not signed_pdf_bytes
        and (
            "in-app e-signature" in str(pw.get("signature_mode", "") or "").lower()
            or bool(officer_sig_b64)
            or bool(pw.get("signatures"))
        )
    )
    off_rem = str(officer_remarks or "").strip() or (
        "e-Signed in app, approved & published" if is_esign_final else "Approved & published"
    )
    if orig_off and orig_off.upper() != off_clean.upper():
        off_rem = f"{off_rem} [Acting for {orig_off}]"
    final_sigs = dict(pw.get("signatures") or snap_data.get("signatures") or {})
    if is_esign_final:
        if "sse" not in final_sigs and pw.get("sse_checked_by"):
            final_sigs["sse"] = {
                "by": pw.get("sse_checked_by", ""),
                "at": pw.get("sse_checked_at", ""),
                "date": str(pw.get("sse_checked_at", ""))[:10],
                "mode": "in_app_esign",
                "sig_b64": "",
            }
        if "aste" not in final_sigs and pw.get("aste_verified_by"):
            final_sigs["aste"] = {
                "by": pw.get("aste_verified_by", ""),
                "at": pw.get("aste_verified_at", ""),
                "date": str(pw.get("aste_verified_at", ""))[:10],
                "mode": "in_app_esign",
                "sig_b64": "",
            }
        final_sigs["approver"] = {
            "by": off_clean,
            "at": ts_str,
            "date": date_str,
            "mode": "in_app_esign",
            "sig_b64": str(officer_sig_b64 or "").strip(),
        }
    audit_trail = list(pw.get("audit_trail") or [])
    audit_trail.append({
        "stage": "APPROVED",
        "role": "APPROVER",
        "by": off_clean,
        "to": "",
        "at": ts_str,
        "remarks": off_rem,
        "hash": pw.get("draft_short_hash", ""),
    })

    wf_meta = {
        "checked_by": pw.get("sse_checked_by", ""),
        "checked_at": pw.get("sse_checked_at", ""),
        "sse_remarks": pw.get("sse_remarks", ""),
        "verified_by": pw.get("aste_verified_by", ""),
        "verified_at": pw.get("aste_verified_at", ""),
        "aste_remarks": pw.get("aste_remarks", ""),
        "approved_remarks": off_rem,
        "audit_trail": audit_trail,
        "signing_full_hash": pw.get("draft_full_hash", ""),
        "signing_short_hash": pw.get("draft_short_hash", ""),
        "signatures": final_sigs,
    }

    alt_already_done = bool(pw.get("alt_already_appended", False))
    ok_p, msg_p, new_rec, final_alts = vc_publish_revision(
        entered_pin=entered_pin,
        meta=snap_meta,
        df=snap_df,
        alterations=snap_alts,
        publisher_name=off_clean,
        particulars=pw.get("particulars", ""),
        signature_mode=(SIGNATURE_MODE_OPTIONS[0] if is_esign_final else pw.get("signature_mode", SIGNATURE_MODE_OPTIONS[0])),
        auto_append_alt=(False if alt_already_done else bool(pw.get("auto_append_alt", True))),
        symbol_placement=str(rs.get("symbol_placement", "replace")),
        group_style=str(rs.get("group_style", "detached_bracket")),
        symbol_scale=float(rs.get("symbol_scale", 1.35)),
        show_symbol_pin_nums=bool(rs.get("show_symbol_pin_nums", False)),
        symbol_adjustments=snap_adjs,
        sheet_id=0,
        signed_pdf_bytes=signed_pdf_bytes,
        symbol_library=symbol_library,
        auto_match_keys=auto_match_keys,
        archive_approved_pdf=True,
        workflow_meta=wf_meta,
        skip_pin_check=True,
        preloaded_registry=reg,
        forced_rev=str(pw.get("target_rev", "")).strip().upper(),
    )
    if not ok_p:
        return False, msg_p, None, None

    approved_payload = {
        "meta": snap_meta,
        "df": snap_df,
        "alterations": final_alts,
        "render_settings": rs,
    }
    return True, f"**Level 3 Complete (Approved by Dy.CSTE/Sr.DSTE):** {msg_p}", new_rec, approved_payload


def vc_attach_signed_pdf(
    entered_pin: str,
    drg_no: str,
    sheet_no: str,
    rev_code: str,
    signed_pdf_bytes: bytes,
    signature_mode: str,
    meta: Optional[Dict[str, str]] = None,
    station: str = "",
    location: str = "",
    officer_name: str = "",
    signed_pdf_filename: str = "",
    manual_confirm_hash: str = "",
) -> Tuple[bool, str]:
    """Attach a DSC-signed or wet-signed scanned PDF to an already-approved revision without changing its REV/hash."""
    off_cand = str(officer_name or (meta or {}).get("APPROVED_BY", "")).strip()
    ok_pin, msg_pin, _ = vc_verify_role_or_personal_pin("APPROVER", off_cand, entered_pin)
    if not ok_pin:
        return False, msg_pin
    if not signed_pdf_bytes:
        return False, "No PDF file provided."

    stn_name = str(station or (meta or {}).get("STATION", "")).strip() or "GENERAL"
    loc_name = str(location or (meta or {}).get("LOCATION", "")).strip() or "GENERAL"
    dkey = _vc_drawing_key(stn_name, loc_name, sheet_no)
    reg, err = vc_load_registry(force_refresh=False, station=stn_name)
    d_entry = (reg.get("drawings") or {}).get(dkey)
    if not d_entry:
        reg, err = vc_load_registry(force_refresh=True, station=stn_name)
        if err and (_gas_is_configured() or _vc_is_github_configured()):
            return False, f"Could not load central registry: {err}"
        d_entry = (reg.get("drawings") or {}).get(dkey)
    if not d_entry and _gas_is_configured():
        l_res, _ = _gas_post(
            "lookup_drawing",
            {"dkey": dkey, "station": stn_name, "location": loc_name, "sheet_no": sheet_no, "drg_no": drg_no},
            timeout=25,
        )
        if l_res and l_res.get("found") and isinstance(l_res.get("entry"), dict):
            dkey = str(l_res.get("dkey") or dkey)
            d_entry = l_res["entry"]
            reg.setdefault("drawings", {})[dkey] = d_entry
    if not d_entry:
        return False, f"Drawing `{dkey}` not found in central registry."

    revs_all = d_entry.get("revisions", [])
    latest_approved = next(
        (r for r in reversed(revs_all) if str(r.get("status", "")).upper() == "APPROVED"),
        revs_all[-1] if revs_all else None,
    )
    if latest_approved is None:
        return False, f"No published revision found for `{dkey}`."

    req_code = str(rev_code or "").strip().upper()
    if req_code and req_code != str(latest_approved.get("rev", "")).upper():
        return (
            False,
            f"Only the latest approved revision (**{latest_approved.get('rev')}**) can be signed; `{rev_code}` is superseded.",
        )
    target_rev = latest_approved

    ok_pdf_chk, msg_pdf_chk, _ = vc_validate_uploaded_pdf(
        pdf_bytes=signed_pdf_bytes,
        expected_dkey=dkey,
        expected_hashes=[
            target_rev.get("short_hash", ""),
            target_rev.get("signing_short_hash", ""),
        ],
        expected_rev=str(target_rev.get("rev", "")),
        expected_station=d_entry.get("station", stn_name),
        expected_location=d_entry.get("location", loc_name),
        expected_sheet=d_entry.get("sheet", sheet_no),
        manual_confirm_hash=manual_confirm_hash,
        filename=signed_pdf_filename,
    )
    if not ok_pdf_chk:
        return False, msg_pdf_chk

    folder_meta = dict(meta or {})
    folder_meta.setdefault("RAILWAY", d_entry.get("railway", "E.Co.R."))
    folder_meta.setdefault("DIVISION", d_entry.get("division", "DIV-KUR"))
    folder_meta["STATION"] = d_entry.get("station", stn_name) or stn_name
    folder_meta["LOCATION"] = d_entry.get("location", loc_name) or loc_name
    folder_meta.setdefault("DRG_NO", d_entry.get("drg_no", drg_no))

    stn_slug = _vc_safe_slug(folder_meta.get("STATION", "GENERAL")).upper()
    loc_slug = _vc_safe_slug(folder_meta.get("LOCATION", "GENERAL")).upper()
    slug = f"{stn_slug}_{loc_slug}_SH{_vc_safe_slug(sheet_no)}_{target_rev['rev']}"
    signed_pdf_name = f"{slug}_SIGNED.pdf"
    old_approved_id = str(target_rev.get("drive_approved_file_id", "")).strip()
    old_approved_name = str(target_rev.get("approved_pdf_name", "")).strip()
    old_approved_rel = str(target_rev.get("approved_pdf_path", "")).strip()
    trash_names = [n for n in {old_approved_name, f"{slug}_APPROVED.pdf"} if n]
    replaced_unsigned = False

    bundled_sig_pdf = None
    if _gas_is_configured() or _gdrive_is_configured():
        if _gas_can_bundle_save():
            bundled_sig_pdf = {
                "kind": "signed",
                "rev_code": target_rev["rev"],
                "filename": signed_pdf_name,
                "mime_type": "application/pdf",
                "folder_parts": _gdrive_drawing_folder_parts(folder_meta),
                "replace_existing": True,
                "trash_file_ids": [old_approved_id] if old_approved_id else [],
                "trash_filenames": trash_names,
                "content_b64": base64.b64encode(signed_pdf_bytes).decode("ascii"),
            }
            target_rev["signed_pdf_name"] = signed_pdf_name
            target_rev["drive_approved_file_id"] = ""
            target_rev["drive_approved_url"] = ""
            target_rev["approved_pdf_path"] = ""
            target_rev["approved_pdf_name"] = ""
            dest_lbl = "5 TB Google Drive (Apps Script)"
        else:
            if _gas_is_configured():
                gs_res, gs_err = _gas_upload_binary(
                    signed_pdf_name,
                    signed_pdf_bytes,
                    "application/pdf",
                    _gdrive_drawing_folder_parts(folder_meta),
                    replace_existing=True,
                    trash_file_ids=[old_approved_id] if old_approved_id else [],
                    trash_filenames=trash_names,
                )
                if gs_res and (gs_res.get("trashed_count", 0) > 0 or old_approved_id):
                    replaced_unsigned = True
            else:
                gs_res, gs_err = _gdrive_upload_binary(
                    signed_pdf_name,
                    signed_pdf_bytes,
                    "application/pdf",
                    _gdrive_drawing_folder_parts(folder_meta),
                    replace_existing=True,
                )
                if gs_res and old_approved_id:
                    ok_tr, _ = _gdrive_trash_file(old_approved_id)
                    replaced_unsigned = bool(ok_tr)
            if not gs_res:
                return False, f"Google Drive upload failed: {gs_err}"
            target_rev["drive_signed_file_id"] = str(gs_res["id"])
            target_rev["drive_signed_url"] = str(gs_res.get("webViewLink", ""))
            target_rev["signed_pdf_name"] = signed_pdf_name
            target_rev["drive_approved_file_id"] = ""
            target_rev["drive_approved_url"] = ""
            target_rev["approved_pdf_path"] = ""
            target_rev["approved_pdf_name"] = ""
            dest_lbl = "5 TB Google Drive (Apps Script)" if _gas_is_configured() else "Google Drive"
    else:
        signed_rel = f"registry/signed_pdfs/{stn_slug}/{signed_pdf_name}"
        ok_pdf, msg_pdf = _vc_write_file_bytes(
            signed_rel,
            signed_pdf_bytes,
            f"CTR Attach Signed PDF {drg_no} SH-{sheet_no} {target_rev['rev']}",
        )
        if not ok_pdf:
            return False, f"Failed to save signed PDF: {msg_pdf}"
        if old_approved_rel:
            _vc_delete_file_bytes(
                old_approved_rel,
                f"CTR Remove Replaced Unsigned PDF {drg_no} SH-{sheet_no} {target_rev['rev']}",
            )
            replaced_unsigned = True
        target_rev["signed_pdf_path"] = signed_rel
        target_rev["signed_pdf_name"] = signed_pdf_name
        target_rev["drive_approved_file_id"] = ""
        target_rev["drive_approved_url"] = ""
        target_rev["approved_pdf_path"] = ""
        target_rev["approved_pdf_name"] = ""
        dest_lbl = "central repository"

    target_rev["signed_pdf_uploaded_at"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if signature_mode:
        target_rev["signature_mode"] = signature_mode

    ok_reg, msg_reg = vc_save_registry(
        reg,
        f"CTR Link Signed PDF {drg_no} SH-{sheet_no} {target_rev['rev']}",
        changed_dkey=dkey,
        changed_entry=d_entry,
        upload_pdf=bundled_sig_pdf,
    )
    if ok_reg and bundled_sig_pdf:
        pdf_m = (st.session_state.get("_gas_last_save_meta") or {}).get("pdf_info") or {}
        if pdf_m.get("trashed_count", 0) > 0 or old_approved_id:
            replaced_unsigned = True
    if not ok_reg:
        return False, f"Signed PDF uploaded, but registry update failed: {msg_reg}"

    if not _gas_is_configured() and _gdrive_is_configured():
        try:
            _, _, _, root_name = _gdrive_config()
            _gdrive_upload_binary(
                "_Master_Drawing_Register.xlsx",
                vc_build_master_register_xlsx(reg),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                [root_name],
                replace_existing=True,
            )
        except Exception:
            pass

    trash_note = " Unsigned copy moved to Trash." if replaced_unsigned else ""
    return True, f"Archived signed PDF to **{dest_lbl}** for **{_vc_display_sheet_id(folder_meta['STATION'], folder_meta['LOCATION'], sheet_no, folder_meta.get('DRG_NO', ''))} · {target_rev['rev']}** (hash `{target_rev.get('short_hash', '')}` unchanged).{trash_note}"


def vc_load_snapshot(snapshot_path: str, snapshot_file_id: str = "") -> Tuple[Optional[Dict], str]:
    cache_key = f"{str(snapshot_file_id or '').strip()}|{str(snapshot_path or '').strip()}"
    snap_cache = st.session_state.setdefault("_vc_snapshot_cache", {})
    if cache_key and cache_key in snap_cache:
        return snap_cache[cache_key], ""

    raw = None
    err = ""
    if snapshot_file_id and _gas_is_configured():
        raw, err = _gas_download_file(snapshot_file_id)
    if not raw and snapshot_path:
        raw, _, err = _vc_read_file_bytes(snapshot_path)
    if err or not raw:
        return None, err or "Snapshot file not found."
    try:
        parsed = json.loads(raw.decode("utf-8"))
        if cache_key and isinstance(parsed, dict):
            snap_cache[cache_key] = parsed
        return parsed, ""
    except Exception as exc:
        return None, f"Invalid snapshot JSON: {exc}"


def _vc_revision_pdf_cache_key(rev_rec: Optional[Dict], prefer: str = "signed") -> str:
    if not rev_rec:
        return ""
    return "|".join([
        prefer,
        str(rev_rec.get("drive_signed_file_id", "")).strip(),
        str(rev_rec.get("signed_pdf_path", "")).strip(),
        str(rev_rec.get("drive_approved_file_id", "")).strip(),
        str(rev_rec.get("approved_pdf_path", "")).strip(),
    ])


def _vc_fetch_revision_pdf_cached(rev_rec: Optional[Dict], prefer: str = "signed") -> Tuple[Optional[bytes], str, str]:
    """Fetch archived revision PDF with session caching so repeated downloads avoid extra network round-trips."""
    ck = _vc_revision_pdf_cache_key(rev_rec, prefer=prefer)
    pdf_cache = st.session_state.setdefault("_vc_rev_pdf_cache", {})
    if ck and ck in pdf_cache:
        data, fname = pdf_cache[ck]
        return data, fname, ""
    data, fname, err = _vc_fetch_revision_pdf(rev_rec, prefer=prefer)
    if data and ck:
        # Keep cache bounded to last 6 PDFs to stay lean on RAM
        if len(pdf_cache) >= 6:
            pdf_cache.pop(next(iter(pdf_cache)))
        pdf_cache[ck] = (data, fname)
    return data, fname, err


def vc_get_division_pending_queue(registry: Optional[Dict] = None) -> List[Dict]:
    """Return division-wide pending 3-level workflow items across ALL stations (Apps Script + local/GitHub)."""
    by_dkey: Dict[str, Dict] = {}

    # 1. Start from Apps Script O(1) division_index.json pending_queue (covers all 100+ stations)
    if _gas_is_configured():
        for item in (st.session_state.get("_vc_pending_queue") or []):
            if not isinstance(item, dict):
                continue
            dk = str(item.get("dkey", "")).strip().upper()
            st_u = str(item.get("stage", "")).strip().upper()
            if dk and st_u in ("PENDING_ASTE", "PENDING_APPROVAL", "RETURNED"):
                rec = dict(item)
                rec["dkey"] = dk
                rec["stage"] = st_u
                rec["station_slug"] = str(rec.get("station_slug") or _vc_safe_slug(rec.get("station", "GENERAL"))).upper()
                by_dkey[dk] = rec

    # 2. Merge live drawings from loaded registry (authoritative for loaded stations & local/GitHub mode)
    drawings = (registry or {}).get("drawings") or {}
    for dk_raw, en in drawings.items():
        if not isinstance(en, dict):
            continue
        dk = str(dk_raw).strip().upper()
        pw = en.get("pending_workflow")
        if isinstance(pw, dict) and str(pw.get("stage", "")).upper() in ("PENDING_ASTE", "PENDING_APPROVAL", "RETURNED"):
            stn_val = str(en.get("station", "") or "GENERAL").strip()
            by_dkey[dk] = {
                "dkey": dk,
                "station": stn_val,
                "station_slug": _vc_safe_slug(stn_val).upper(),
                "location": str(en.get("location", "") or "").strip(),
                "sheet": str(en.get("sheet", "") or "").strip(),
                "drg_no": str(en.get("drg_no", "") or "").strip(),
                "heading": str(en.get("heading", "") or "").strip(),
                "stage": str(pw.get("stage", "")).upper(),
                "target_rev": str(pw.get("target_rev", "") or "").strip(),
                "draft_short_hash": str(pw.get("draft_short_hash", "") or "").strip().upper(),
                "sse_checked_by": str(pw.get("sse_checked_by", "") or "").strip(),
                "sse_checked_at": str(pw.get("sse_checked_at", "") or "").strip(),
                "forwarded_to_aste": str(pw.get("forwarded_to_aste", "") or "").strip(),
                "aste_verified_by": str(pw.get("aste_verified_by", "") or "").strip(),
                "aste_verified_at": str(pw.get("aste_verified_at", "") or "").strip(),
                "forwarded_to_officer": str(pw.get("forwarded_to_officer", "") or "").strip(),
                "pending_with_role": str(pw.get("pending_with_role", "") or (
                    "ASTE" if str(pw.get("stage", "")).upper() == "PENDING_ASTE"
                    else ("APPROVER" if str(pw.get("stage", "")).upper() == "PENDING_APPROVAL" else "SSE")
                )).strip().upper(),
                "pending_with_user": str(pw.get("pending_with_user", "") or (
                    pw.get("forwarded_to_aste", "") if str(pw.get("stage", "")).upper() == "PENDING_ASTE"
                    else (pw.get("forwarded_to_officer", "") if str(pw.get("stage", "")).upper() == "PENDING_APPROVAL" else pw.get("sse_checked_by", ""))
                )).strip(),
                "particulars": str(pw.get("particulars", "") or "").strip(),
                "return_remarks": str(pw.get("return_remarks", "") or "").strip(),
                "returned_by": str(pw.get("returned_by", "") or "").strip(),
                "returned_role": str(pw.get("returned_role", "") or "").strip(),
                "snapshot_path": str(pw.get("snapshot_path", "") or "").strip(),
                "snapshot_file_id": str(pw.get("snapshot_file_id", "") or "").strip(),
            }
        elif dk in by_dkey:
            # Drawing is loaded in current station shard and no longer has a pending workflow (e.g. just approved)
            by_dkey.pop(dk, None)

    items = list(by_dkey.values())
    items.sort(key=lambda x: (str(x.get("station", "")).upper(), str(x.get("location", "")).upper(), str(x.get("sheet", "")).upper()))
    return items


def vc_get_division_pending_signatures(registry: Optional[Dict] = None) -> List[Dict]:
    """Return division-wide APPROVED drawings still awaiting their DSC / wet-signed PDF upload."""
    by_dkey: Dict[str, Dict] = {}

    if _gas_is_configured():
        for item in (st.session_state.get("_vc_pending_signatures") or []):
            if not isinstance(item, dict):
                continue
            dk = str(item.get("dkey", "")).strip().upper()
            if dk:
                rec = dict(item)
                rec["dkey"] = dk
                rec["station_slug"] = str(rec.get("station_slug") or _vc_safe_slug(rec.get("station", "GENERAL"))).upper()
                by_dkey[dk] = rec

    drawings = (registry or {}).get("drawings") or {}
    for dk_raw, en in drawings.items():
        if not isinstance(en, dict):
            continue
        dk = str(dk_raw).strip().upper()
        revs = en.get("revisions") or []
        latest = next((r for r in reversed(revs) if str(r.get("status", "")).upper() == "APPROVED"), None)
        if not latest:
            by_dkey.pop(dk, None)
            continue
        is_signed = bool(latest.get("drive_signed_url") or latest.get("drive_signed_file_id") or latest.get("signed_pdf_path"))
        if is_signed:
            by_dkey.pop(dk, None)
        else:
            stn_val = str(en.get("station", "") or "GENERAL").strip()
            by_dkey[dk] = {
                "dkey": dk,
                "station": stn_val,
                "station_slug": _vc_safe_slug(stn_val).upper(),
                "location": str(en.get("location", "") or "").strip(),
                "sheet": str(en.get("sheet", "") or "").strip(),
                "drg_no": str(en.get("drg_no", "") or "").strip(),
                "heading": str(en.get("heading", "") or "").strip(),
                "rev": str(latest.get("rev", "") or "").strip(),
                "short_hash": str(latest.get("short_hash", "") or "").strip().upper(),
                "approved_by": str(latest.get("approved_by", "") or "").strip(),
                "approved_date": str(latest.get("approved_date", "") or "").strip(),
                "approved_at": str(latest.get("approved_at", "") or "").strip(),
                "checked_by": str(latest.get("checked_by", "") or "").strip(),
                "verified_by": str(latest.get("verified_by", "") or "").strip(),
                "signature_mode": str(latest.get("signature_mode", "") or "").strip(),
                "particulars": str(latest.get("particulars", "") or "").strip(),
                "drive_approved_url": str(latest.get("drive_approved_url", "") or "").strip(),
                "snapshot_path": str(latest.get("snapshot_path", "") or "").strip(),
                "snapshot_file_id": str(latest.get("snapshot_file_id", "") or "").strip(),
            }

    items = list(by_dkey.values())
    items.sort(key=lambda x: (str(x.get("station", "")).upper(), str(x.get("location", "")).upper(), str(x.get("sheet", "")).upper()))
    return items


def vc_summarize_pending_counts(
    pending_wf: List[Dict],
    pending_sigs: List[Dict],
) -> Dict[str, int]:
    """Compute live pending counts across all workflow stages & unsigned approved PDFs."""
    c_aste = sum(1 for it in (pending_wf or []) if str(it.get("stage", "")).upper() == "PENDING_ASTE")
    c_off = sum(1 for it in (pending_wf or []) if str(it.get("stage", "")).upper() == "PENDING_APPROVAL")
    c_ret = sum(1 for it in (pending_wf or []) if str(it.get("stage", "")).upper() == "RETURNED")
    c_sig = len(pending_sigs or [])
    return {
        "aste": c_aste,
        "officer": c_off,
        "returned": c_ret,
        "signed_pdf": c_sig,
        "workflow_total": c_aste + c_off + c_ret,
        "total": c_aste + c_off + c_ret + c_sig,
    }


def _vc_item_pending_with(item: Dict) -> str:
    """Resolve who a pending workflow item is currently sitting with."""
    p_u = str(item.get("pending_with_user", "") or "").strip()
    if p_u:
        return p_u
    stg = str(item.get("stage", "") or "").upper()
    if stg == "PENDING_ASTE":
        return str(item.get("forwarded_to_aste", "") or "").strip()
    if stg == "PENDING_APPROVAL":
        return str(item.get("forwarded_to_officer", "") or "").strip()
    if stg == "RETURNED":
        return str(item.get("sse_checked_by", "") or "").strip()
    return ""


def _vc_item_from_user(item: Dict) -> str:
    """Resolve who forwarded or returned this pending workflow item."""
    stg = str(item.get("stage", "") or "").upper()
    if stg == "PENDING_ASTE":
        return str(item.get("sse_checked_by", "") or "").strip()
    if stg == "PENDING_APPROVAL":
        return str(item.get("aste_verified_by", "") or item.get("sse_checked_by", "") or "").strip()
    if stg == "RETURNED":
        rb = str(item.get("returned_by", "") or "").strip()
        rr = vc_format_role_label(item.get("returned_role", ""))
        return f"{rb} ({rr})" if (rb and rr) else rb
    return ""


def vc_filter_person_inbox(
    pending_wf: List[Dict],
    pending_sigs: List[Dict],
    role_view: str = "All Roles",
    selected_person: str = "ALL",
    tray_mode: str = "Pending With Me",
    station_filter: str = "All Stations",
    allowed_stations: Optional[List[str]] = None,
) -> Tuple[List[Dict], List[Dict]]:
    """Filter online 3-level workflow items and pending signed PDFs by Role, Person/Designation, Tray Mode & Station."""
    def _stn_ok(it: Dict) -> bool:
        if allowed_stations and not vc_user_station_matches(allowed_stations, it):
            return False
        if station_filter == "All Stations":
            return True
        return str(it.get("station", "") or it.get("station_slug", "")).strip() == station_filter

    person_clean = str(selected_person or "ALL").strip()
    is_all_people = (not person_clean) or person_clean.upper() == "ALL" or person_clean.upper().startswith("ALL ")
    person_up = person_clean.upper()

    role_norm = vc_normalize_role(role_view) if role_view != "All Roles" else ""
    if not role_norm:
        wf_out = [it for it in (pending_wf or []) if _stn_ok(it)]
        sig_out = [it for it in (pending_sigs or []) if _stn_ok(it)]
        return wf_out, sig_out

    wf_out: List[Dict] = []
    sig_out: List[Dict] = []

    if tray_mode == "Sent / Tracking" and not is_all_people:
        for it in (pending_wf or []):
            if not _stn_ok(it):
                continue
            stg = str(it.get("stage", "")).upper()
            if role_norm == "SSE":
                if stg in ("PENDING_ASTE", "PENDING_APPROVAL") and str(it.get("sse_checked_by", "")).strip().upper() == person_up:
                    wf_out.append(it)
            elif role_norm == "ASTE":
                if (
                    (stg == "PENDING_APPROVAL" and str(it.get("aste_verified_by", "")).strip().upper() == person_up)
                    or (stg == "RETURNED" and str(it.get("returned_by", "")).strip().upper() == person_up)
                ):
                    wf_out.append(it)
            elif role_norm == "APPROVER":
                if stg == "RETURNED" and str(it.get("returned_by", "")).strip().upper() == person_up:
                    wf_out.append(it)
        return wf_out, []

    # Default: Pending With Me
    stage_map = {
        "SSE": "RETURNED",
        "ASTE": "PENDING_ASTE",
        "APPROVER": "PENDING_APPROVAL",
    }
    want_stage = stage_map.get(role_norm, "")
    for it in (pending_wf or []):
        if not _stn_ok(it) or str(it.get("stage", "")).upper() != want_stage:
            continue
        if is_all_people:
            wf_out.append(it)
        else:
            assignee = _vc_item_pending_with(it).upper()
            if assignee == person_up:
                wf_out.append(it)

    if role_norm == "APPROVER":
        for sig in (pending_sigs or []):
            if not _stn_ok(sig):
                continue
            if is_all_people or str(sig.get("approved_by", "")).strip().upper() == person_up:
                sig_out.append(sig)

    return wf_out, sig_out


def vc_count_pending_for_person(
    role_view: str,
    person: str,
    pending_wf: List[Dict],
    pending_sigs: List[Dict],
) -> int:
    wf_m, sig_m = vc_filter_person_inbox(
        pending_wf, pending_sigs, role_view=role_view, selected_person=person, tray_mode="Pending With Me"
    )
    return len(wf_m) + len(sig_m)


def _vc_apply_render_settings_to_session(sheet_idx: int, render_settings: Optional[Dict]) -> None:
    """Apply saved snapshot render settings (scale, placement, group style, pin # toggle, per-symbol dx/dy/scale)."""
    if not isinstance(render_settings, dict):
        return
    if render_settings.get("symbol_placement") in ("replace", "above"):
        st.session_state["symbol_placement"] = str(render_settings["symbol_placement"])
    if render_settings.get("group_style") in ("detached_bracket", "horizontal_bar"):
        st.session_state["group_style"] = str(render_settings["group_style"])
    if render_settings.get("symbol_scale") is not None:
        try:
            sc_val = float(render_settings["symbol_scale"])
            st.session_state["symbol_scale"] = max(0.50, min(2.50, round(sc_val, 2)))
        except Exception:
            pass
    if "show_symbol_pin_nums" in render_settings:
        st.session_state["show_symbol_pin_nums"] = bool(render_settings["show_symbol_pin_nums"])

    # Replace per-symbol adjustments ONLY for this sheet_idx so other sheets in the booklet stay intact
    adjs = dict(st.session_state.get("symbol_adjustments") or {})
    for k in list(adjs.keys()):
        if isinstance(k, tuple) and len(k) == 4 and int(k[0]) == int(sheet_idx):
            adjs.pop(k, None)

    saved_adjs = render_settings.get("symbol_adjustments") or {}
    if isinstance(saved_adjs, dict):
        for sk, sv in saved_adjs.items():
            parts = str(sk).split("|")
            if len(parts) == 3 and isinstance(sv, dict):
                try:
                    adjs[(int(sheet_idx), str(parts[0]).strip(), int(parts[1]), int(parts[2]))] = {
                        "scale": float(sv.get("scale", st.session_state.get("symbol_scale", 1.35))),
                        "dx": float(sv.get("dx", 0.0)),
                        "dy": float(sv.get("dy", 0.0)),
                        "func_dy": float(sv.get("func_dy", 0.0)),
                    }
                except Exception:
                    pass
    st.session_state["symbol_adjustments"] = adjs


def _vc_restore_snapshot_into_workbench(sheet_idx: int, snap_data: Dict) -> Dict[str, str]:
    """Restore a revision or pending snapshot (meta, rows, alterations, and exact symbol tuning) into workbench."""
    _push_global_undo()
    snap_meta = dict(DEFAULT_META)
    snap_meta.update(snap_data.get("meta") or {})
    snap_df = normalize_editor_df(pd.DataFrame(snap_data.get("rows", []), columns=TERMINAL_COLUMNS))
    restored_alts = normalize_alterations_df(snap_data.get("alterations", []))

    _vc_apply_render_settings_to_session(sheet_idx, snap_data.get("render_settings"))

    st.session_state["base_sheets"][sheet_idx] = (dict(snap_meta), snap_df.copy())
    st.session_state["sheets"][sheet_idx] = (dict(snap_meta), snap_df.copy())
    st.session_state["base_alterations"] = restored_alts.copy()
    st.session_state["alterations"] = restored_alts.copy()
    st.session_state["active_row_id"] = "ALL"
    st.session_state["prev_row_filter"] = "ALL"
    st.session_state["data_version"] = int(st.session_state.get("data_version", 0)) + 1
    st.session_state["undo_version"] = int(st.session_state.get("undo_version", 0)) + 1
    _refresh_undo_checkpoint()

    # Pre-warm target station's registry shard so Tab 04 immediately displays its Level 2/3 workflow state
    target_stn = str(snap_meta.get("STATION", "")).strip()
    if target_stn:
        vc_load_registry(force_refresh=False, station=target_stn)
    return snap_meta


def vc_parse_verify_string(raw_text: str) -> Dict[str, str]:
    """Parse a scanned QR URL, CTR_VERIFY|... tag, or compact 'R01-8F3A2C91' code (V3 + legacy V1/V2)."""
    txt = str(raw_text or "").strip()
    out = {"ID": "", "STN": "", "LOC": "", "DRG": "", "SH": "", "REV": "", "HASH": ""}
    if not txt:
        return out
    if "?" in txt and "verify=" in txt:
        qs = urllib.parse.parse_qs(urllib.parse.urlparse(txt).query)
        ver_val = (qs.get("verify", [""])[0] or "").strip()
        stn_val = (qs.get("stn", [""])[0] or "").strip()
        loc_val = (qs.get("loc", [""])[0] or "").strip()
        drg_val = (qs.get("drg", [""])[0] or "").strip()
        if "::" in ver_val:
            out["ID"] = ver_val.upper()
            out["DRG"] = drg_val
        else:
            out["DRG"] = drg_val or ver_val
        out["STN"] = stn_val
        out["LOC"] = loc_val
        out["SH"] = (qs.get("sh", [""])[0] or "").strip()
        out["REV"] = (qs.get("rev", [""])[0] or "").strip().upper()
        out["HASH"] = (qs.get("hash", [""])[0] or "").strip().upper()
        return out
    if "CTR_VERIFY|" in txt:
        part = txt[txt.find("CTR_VERIFY|"):]
        for token in part.split("|")[1:]:
            if "=" in token:
                k, v = token.split("=", 1)
                k_u = k.strip().upper()
                if k_u in out:
                    out[k_u] = v.strip()
        out["ID"] = out["ID"].upper()
        out["REV"] = out["REV"].upper()
        out["HASH"] = out["HASH"].upper()
        return out
    txt_u = txt.upper()
    m = re.fullmatch(r"(R\d+|DRAFT)\s*[-:|/ ]+\s*([0-9A-F]{8,64})", txt_u)
    if m:
        out["REV"] = m.group(1)
        out["HASH"] = m.group(2)[:8]
        return out
    if re.fullmatch(r"[0-9A-F]{8,64}", txt_u):
        out["HASH"] = txt_u[:8]
    return out


def vc_extract_pdf_verify_tag(pdf_bytes: bytes) -> Optional[Dict[str, str]]:
    """Extract embedded CTR_VERIFY metadata tag or printed VERSION/HASH block from a CTR Studio PDF."""
    if not pdf_bytes:
        return None
    file_sha8 = hashlib.sha256(pdf_bytes).hexdigest().upper()[:8]
    candidates: List[str] = []
    page_text = ""
    if HAS_PYPDF:
        try:
            reader = _pypdf.PdfReader(io.BytesIO(pdf_bytes))
            md = reader.metadata or {}
            for k in ("/Subject", "/Keywords", "/Title"):
                v = md.get(k)
                if v:
                    candidates.append(str(v))
            if reader.pages:
                try:
                    page_text = reader.pages[0].extract_text() or ""
                except Exception:
                    page_text = ""
        except Exception:
            pass
    try:
        latin = pdf_bytes.decode("latin-1", errors="ignore")
        for m in re.finditer(r"CTR_VERIFY\|[A-Za-z0-9._:=,\-|/ ]{10,320}", latin):
            candidates.append(m.group(0))
    except Exception:
        pass

    for c_str in candidates:
        if "CTR_VERIFY|" in c_str:
            parsed = vc_parse_verify_string(c_str)
            if parsed.get("HASH") or parsed.get("ID") or parsed.get("DRG"):
                parsed["FILE_SHA8"] = file_sha8
                parsed["SOURCE"] = "metadata"
                return parsed

    # Fallback: parse printed VERSION / HASH box from page 1 vector text (survives metadata-stripping PDF printers)
    if page_text:
        m_vh = re.search(r"\b(R\d{1,3}|DRAFT)\s*\|\s*([0-9A-Fa-f]{8})\b", page_text, re.IGNORECASE)
        if m_vh:
            out = {
                "ID": "",
                "STN": "",
                "LOC": "",
                "DRG": "",
                "SH": "",
                "REV": m_vh.group(1).upper(),
                "HASH": m_vh.group(2).upper(),
                "FILE_SHA8": file_sha8,
                "SOURCE": "page_text",
            }
            m_sh = re.search(r"SH\s*NO\s*[:\-]\s*([A-Za-z0-9_\-]+)", page_text, re.IGNORECASE)
            if m_sh:
                out["SH"] = m_sh.group(1).strip()
            return out

    return None


def vc_validate_uploaded_pdf(
    pdf_bytes: bytes,
    expected_dkey: str,
    expected_hashes: List[str],
    expected_rev: str = "",
    expected_station: str = "",
    expected_location: str = "",
    expected_sheet: str = "",
    manual_confirm_hash: str = "",
    filename: str = "",
) -> Tuple[bool, str, Dict]:
    """Validate that an uploaded signed PDF actually matches the target drawing & locked hash.

    Prevents an arbitrary or wrong drawing PDF from inheriting the hash of the drawing currently
    loaded in the workbench.
    """
    if not pdf_bytes:
        return False, "Uploaded PDF file is empty.", {"status": "EMPTY"}

    file_sha8 = hashlib.sha256(pdf_bytes).hexdigest().upper()[:8]
    clean_expected = {
        str(h or "").strip().upper()[:8]
        for h in (expected_hashes or [])
        if str(h or "").strip()
    }
    primary_exp_hash = next((str(h).strip().upper()[:8] for h in (expected_hashes or []) if str(h or "").strip()), "")
    exp_disp = _vc_display_sheet_id(expected_station, expected_location, expected_sheet)
    exp_rev_u = str(expected_rev or "").strip().upper()
    exp_dk_u = str(expected_dkey or "").strip().upper()

    tag = vc_extract_pdf_verify_tag(pdf_bytes)
    if tag:
        pdf_hash = str(tag.get("HASH", "") or "").strip().upper()[:8]
        pdf_rev = str(tag.get("REV", "") or "").strip().upper()
        pdf_id = str(tag.get("ID", "") or "").strip().upper()
        pdf_stn = str(tag.get("STN", "") or "").strip()
        pdf_loc = str(tag.get("LOC", "") or "").strip()
        pdf_sh = str(tag.get("SH", "") or "").strip()
        pdf_disp = (
            _vc_display_sheet_id(pdf_stn, pdf_loc, pdf_sh, tag.get("DRG", ""))
            if (pdf_stn or pdf_loc or pdf_sh)
            else (pdf_id or filename or "Uploaded PDF")
        )
        info = {
            "status": "VERIFIED",
            "tag": tag,
            "pdf_hash": pdf_hash,
            "pdf_rev": pdf_rev,
            "pdf_dkey": pdf_id,
            "pdf_station": pdf_stn,
            "pdf_location": pdf_loc,
            "pdf_sheet": pdf_sh,
            "pdf_disp": pdf_disp,
            "file_sha8": file_sha8,
            "source": tag.get("SOURCE", "metadata"),
        }

        # 1. Block unapproved DRAFT PDFs when a locked/approved revision is expected
        if pdf_rev == "DRAFT" and exp_rev_u and exp_rev_u != "DRAFT":
            info["status"] = "DRAFT_PDF"
            return (
                False,
                f"Uploaded PDF (`{filename or 'file.pdf'}`) is an unapproved **DRAFT** copy (`{pdf_hash or '—'}`), "
                f"not the locked signing copy **{exp_rev_u}** (`{primary_exp_hash}`). "
                "Please download the signing PDF from Step A above, sign it, and upload that file.",
                info,
            )

        # 2. Check drawing identity mismatch (different station / location / sheet)
        dkey_mismatch = False
        if pdf_id and exp_dk_u and pdf_id != exp_dk_u:
            # Allow unpadded vs zero-padded sheet equality (e.g. SH5 vs SH005)
            same_stn = _vc_safe_slug(pdf_stn).upper() == _vc_safe_slug(expected_station).upper() if (pdf_stn and expected_station) else False
            same_loc = _vc_safe_slug(pdf_loc).upper() == _vc_safe_slug(expected_location).upper() if (pdf_loc and expected_location) else False
            same_sh = _vc_norm_sheet_token(pdf_sh) == _vc_norm_sheet_token(expected_sheet) if (pdf_sh and expected_sheet) else False
            if not (same_stn and same_loc and same_sh):
                dkey_mismatch = True
        elif not pdf_id and pdf_sh and expected_sheet:
            if _vc_norm_sheet_token(pdf_sh) != _vc_norm_sheet_token(expected_sheet):
                dkey_mismatch = True

        if dkey_mismatch:
            info["status"] = "MISMATCH_DRAWING"
            return (
                False,
                f"**Wrong drawing uploaded!** `{filename or 'This PDF'}` belongs to **{pdf_disp}** "
                f"(`{pdf_rev or '—'}` · Hash `{pdf_hash or '—'}`), NOT the active drawing **{exp_disp}** "
                f"(expected `{exp_rev_u or '—'}` · Hash `{primary_exp_hash or '—'}`). "
                "Open the matching drawing first or upload the correct signed PDF.",
                info,
            )

        # 3. Check 8-char content hash mismatch
        if clean_expected and pdf_hash and pdf_hash not in clean_expected:
            info["status"] = "MISMATCH_HASH"
            return (
                False,
                f"**Hash mismatch!** `{filename or 'Uploaded PDF'}` carries Hash **`{pdf_hash}`** (`{pdf_rev or '—'}`), "
                f"which does NOT match **{exp_disp}** (expected Hash **`{primary_exp_hash}`**). "
                "The drawing was modified or this PDF is from a different revision — upload blocked.",
                info,
            )

        return (
            True,
            f"Verified PDF matches **{exp_disp}** (`{pdf_rev or exp_rev_u}` · Hash `{pdf_hash or primary_exp_hash}`).",
            info,
        )

    # No CTR Studio metadata or vector hash text detected (scanned image PDF or external non-CTR drawing)
    conf_clean = str(manual_confirm_hash or "").strip().upper()
    if conf_clean:
        parsed_c = vc_parse_verify_string(conf_clean)
        conf_hash = parsed_c.get("HASH") or conf_clean[:8]
    else:
        conf_hash = ""

    info_scan = {
        "status": "NO_TAG_NEED_CONFIRM",
        "tag": None,
        "pdf_hash": "",
        "pdf_rev": "",
        "pdf_dkey": "",
        "pdf_station": "",
        "pdf_location": "",
        "pdf_sheet": "",
        "pdf_disp": filename or "Scanned / External PDF",
        "file_sha8": file_sha8,
        "source": "untagged",
    }
    if conf_hash and clean_expected and conf_hash in clean_expected:
        info_scan["status"] = "VERIFIED_SCANNED"
        info_scan["pdf_hash"] = conf_hash
        return (
            True,
            f"Scanned PDF confirmed against printed Hash `{conf_hash}` (File SHA: `{file_sha8}`).",
            info_scan,
        )
    if conf_hash and clean_expected and conf_hash not in clean_expected:
        info_scan["status"] = "NO_TAG_MISMATCH"
        return (
            False,
            f"**Scanned hash mismatch!** Entered printed hash `{conf_hash}` does NOT match active drawing "
            f"**{exp_disp}** (expected **`{primary_exp_hash}`**). Upload blocked.",
            info_scan,
        )
    return (
        False,
        f"No CTR Studio verification hash detected inside `{filename or 'this PDF'}` (image-only scan or external drawing). "
        f"To confirm it belongs to **{exp_disp}**, please enter the 8-character hash (**`{primary_exp_hash}`**) "
        "printed in the ALTERATION box of the scanned sheet.",
        info_scan,
    )


def _vc_pdf_has_dsc_signature(reader) -> bool:
    """Return True if the PDF contains at least one signed AcroForm /FT /Sig field."""
    try:
        acro = reader.trailer.get("/Root", {}).get("/AcroForm")
        if acro is not None:
            acro_obj = acro.get_object() if hasattr(acro, "get_object") else acro
            fields = acro_obj.get("/Fields") or []
            for f_ref in fields:
                f_obj = f_ref.get_object() if hasattr(f_ref, "get_object") else f_ref
                if str(f_obj.get("/FT", "")) == "/Sig" and f_obj.get("/V") is not None:
                    return True
        for page in reader.pages:
            annots = page.get("/Annots") or []
            if hasattr(annots, "get_object"):
                annots = annots.get_object()
            for a_ref in annots or []:
                a_obj = a_ref.get_object() if hasattr(a_ref, "get_object") else a_ref
                if str(a_obj.get("/FT", "")) == "/Sig" and a_obj.get("/V") is not None:
                    return True
    except Exception:
        pass
    return False


def _vc_format_page_range(pages: List[int]) -> str:
    if not pages:
        return ""
    ps = sorted(set(int(p) for p in pages))
    if len(ps) == 1:
        return f"Page {ps[0]}"
    if ps[-1] - ps[0] + 1 == len(ps):
        return f"Pages {ps[0]}–{ps[-1]}"
    return "Pages " + ", ".join(str(p) for p in ps)


def vc_extract_pdf_sheets(pdf_bytes: bytes) -> Dict:
    """Inspect every page of a single-sheet or multi-sheet PDF and group consecutive overflow pages."""
    file_sha8 = hashlib.sha256(pdf_bytes).hexdigest().upper()[:8] if pdf_bytes else ""
    out = {
        "total_pages": 0,
        "has_dsc": False,
        "file_sha8": file_sha8,
        "sheets": [],           # list of dicts: {pages, page_label, hash, rev, dkey, stn, loc, sh, drg, source}
        "untagged_pages": [],   # 1-based page numbers with no readable REV|HASH (image-only scans)
        "meta_tags": [],
    }
    if not pdf_bytes or not HAS_PYPDF:
        return out

    try:
        reader = _pypdf.PdfReader(io.BytesIO(pdf_bytes))
    except Exception:
        return out

    out["total_pages"] = len(reader.pages)
    out["has_dsc"] = _vc_pdf_has_dsc_signature(reader)

    # 1. Collect all embedded CTR_VERIFY tags from /Keywords, /Subject, /Title
    md = reader.metadata or {}
    meta_by_hash: Dict[str, Dict[str, str]] = {}
    meta_list: List[Dict[str, str]] = []
    for k in ("/Keywords", "/Subject", "/Title"):
        val = md.get(k)
        if not val:
            continue
        for chunk in str(val).split(";"):
            if "CTR_VERIFY|" in chunk:
                parsed = vc_parse_verify_string(chunk)
                h_u = str(parsed.get("HASH", "")).strip().upper()[:8]
                if h_u or parsed.get("ID"):
                    meta_list.append(parsed)
                    if h_u and h_u not in meta_by_hash:
                        meta_by_hash[h_u] = parsed
    out["meta_tags"] = meta_list

    # 2. Scan every page's vector text for REV | HASH and SH NO
    grouped: List[Dict] = []
    for p_idx, page in enumerate(reader.pages, start=1):
        try:
            txt = page.extract_text() or ""
        except Exception:
            txt = ""
        m_vh = re.search(r"\b(R\d{1,3}|DRAFT)\s*\|\s*([0-9A-Fa-f]{8})\b", txt, re.IGNORECASE)
        if not m_vh:
            # Single-page PDF fallback to /Subject metadata if text extraction returned empty
            if len(reader.pages) == 1 and meta_list:
                mt = meta_list[0]
                grouped.append({
                    "pages": [1],
                    "page_label": "Page 1",
                    "hash": str(mt.get("HASH", "")).upper()[:8],
                    "rev": str(mt.get("REV", "")).upper(),
                    "dkey": str(mt.get("ID", "")).upper(),
                    "stn": str(mt.get("STN", "")),
                    "loc": str(mt.get("LOC", "")),
                    "sh": str(mt.get("SH", "")),
                    "drg": str(mt.get("DRG", "")),
                    "source": "metadata",
                })
            else:
                out["untagged_pages"].append(p_idx)
            continue

        p_rev = m_vh.group(1).upper()
        p_hash = m_vh.group(2).upper()
        m_sh = re.search(r"SH\s*NO\s*[:\-]\s*([A-Za-z0-9_\-]+)", txt, re.IGNORECASE)
        p_sh = m_sh.group(1).strip() if m_sh else ""

        mt = meta_by_hash.get(p_hash)
        if mt:
            rec_dkey = str(mt.get("ID", "")).upper()
            rec_stn = str(mt.get("STN", ""))
            rec_loc = str(mt.get("LOC", ""))
            rec_sh = str(mt.get("SH", "")) or p_sh
            rec_drg = str(mt.get("DRG", ""))
            rec_src = "metadata+text"
        else:
            rec_dkey, rec_stn, rec_loc, rec_sh, rec_drg, rec_src = "", "", "", p_sh, "", "page_text"

        # Group consecutive overflow pages belonging to the same CTR sheet (identical HASH + SH NO)
        if (
            grouped
            and grouped[-1]["hash"] == p_hash
            and _vc_norm_sheet_token(grouped[-1]["sh"]) == _vc_norm_sheet_token(rec_sh)
            and grouped[-1]["pages"][-1] == p_idx - 1
        ):
            grouped[-1]["pages"].append(p_idx)
            grouped[-1]["page_label"] = _vc_format_page_range(grouped[-1]["pages"])
        else:
            grouped.append({
                "pages": [p_idx],
                "page_label": f"Page {p_idx}",
                "hash": p_hash,
                "rev": p_rev,
                "dkey": rec_dkey,
                "stn": rec_stn,
                "loc": rec_loc,
                "sh": rec_sh,
                "drg": rec_drg,
                "source": rec_src,
            })

    out["sheets"] = grouped
    return out


def _vc_is_drive_file_shared(registry: Optional[Dict], file_id: str, exclude_dkey: str = "") -> bool:
    """Return True if any other drawing/revision in registry still references this Drive file_id."""
    fid = str(file_id or "").strip()
    if not fid:
        return False
    ex_u = str(exclude_dkey or "").strip().upper()
    for dk, en in ((registry or {}).get("drawings") or {}).items():
        if str(dk).strip().upper() == ex_u or not isinstance(en, dict):
            continue
        pw = en.get("pending_workflow") if isinstance(en.get("pending_workflow"), dict) else {}
        if str(pw.get("workflow_pdf_file_id", "")).strip() == fid:
            return True
        for r in en.get("revisions", []) or []:
            if (
                str(r.get("drive_signed_file_id", "")).strip() == fid
                or str(r.get("drive_approved_file_id", "")).strip() == fid
            ):
                return True
    return False


def vc_validate_pdf_package(
    pdf_bytes: bytes,
    role_stage: str,
    registry: Optional[Dict] = None,
    expected_dkey: str = "",
    manual_page_hashes: Optional[Dict[int, str]] = None,
    filename: str = "",
) -> Tuple[bool, str, Dict]:
    """Strictly verify every sheet in a 1-sheet or multi-sheet PDF against Drive records.

    Only allows forwarding/approval if 100% of sheets inside the PDF are current/latest for `role_stage`.
    If any sheet is outdated, draft, hash-mismatched, wrong stage, or missing, blocks the entire PDF
    and reports the exact page(s) and drawing(s) with problems.
    """
    if not pdf_bytes:
        return False, "Uploaded PDF file is empty.", {"status": "EMPTY", "items": [], "problems": [], "table_rows": []}

    extracted = vc_extract_pdf_sheets(pdf_bytes)
    total_pages = extracted["total_pages"]
    has_dsc = extracted["has_dsc"]
    file_sha8 = extracted["file_sha8"]
    stage_u = str(role_stage or "VERIFY").strip().upper()
    manual_map = {int(k): str(v or "").strip().upper() for k, v in (manual_page_hashes or {}).items() if str(v or "").strip()}

    # Combine detected text/metadata sheets + manually confirmed untagged scanned pages
    candidates: List[Dict] = list(extracted["sheets"])
    unconfirmed_pages: List[int] = []
    for up_pg in extracted["untagged_pages"]:
        raw_m = manual_map.get(up_pg, "")
        if raw_m:
            parsed_m = vc_parse_verify_string(raw_m)
            mh = parsed_m.get("HASH") or raw_m[:8]
            candidates.append({
                "pages": [up_pg],
                "page_label": f"Page {up_pg}",
                "hash": mh.upper()[:8],
                "rev": parsed_m.get("REV", ""),
                "dkey": "",
                "stn": "",
                "loc": "",
                "sh": "",
                "drg": "",
                "source": "manual_scan_confirm",
            })
        else:
            unconfirmed_pages.append(up_pg)

    candidates.sort(key=lambda x: x["pages"][0] if x.get("pages") else 9999)

    if registry is None:
        registry, _ = vc_load_registry(force_refresh=False)

    valid_items: List[Dict] = []
    problems: List[Dict] = []
    table_rows: List[Dict] = []
    seen_dkeys = set()

    for cand in candidates:
        p_lbl = cand["page_label"]
        p_hash = str(cand.get("hash", "")).upper()[:8]
        p_rev = str(cand.get("rev", "")).upper()
        p_dkey = str(cand.get("dkey", "")).upper()
        p_stn = str(cand.get("stn", "")).strip()
        p_loc = str(cand.get("loc", "")).strip()
        p_sh = str(cand.get("sh", "")).strip()
        p_drg = str(cand.get("drg", "")).strip()

        # 1. Block DRAFT copies in any workflow stage
        if p_rev == "DRAFT" and stage_u != "VERIFY":
            disp = _vc_display_sheet_id(p_stn or "?", p_loc or "?", p_sh or "?", p_drg) if (p_stn or p_sh) else (p_dkey or p_lbl)
            prob_txt = f"{p_lbl} ({disp}): Unapproved DRAFT copy (`{p_hash}`). Lock & download a controlled signing copy first."
            problems.append({"page_label": p_lbl, "drawing": disp, "reason": prob_txt})
            table_rows.append({
                "Pages": p_lbl, "Drawing": disp, "PDF Rev / Hash": f"DRAFT | {p_hash}",
                "Drive Current": "—", "Status": "Blocked", "Problem": "Unapproved DRAFT copy",
            })
            continue

        # 2. Look up drawing in Drive / central registry
        lk = vc_verify_lookup(
            drg_no=p_drg,
            sheet_no=p_sh,
            short_hash=p_hash,
            rev_hint=p_rev,
            registry=registry,
            force_remote=False,
            station=p_stn,
            location=p_loc,
            dkey_hint=p_dkey,
        )
        d_entry = lk.get("entry")
        resolved_dk = str(lk.get("dkey") or p_dkey).upper()
        if not d_entry:
            disp = _vc_display_sheet_id(p_stn or "?", p_loc or "?", p_sh or "?", p_drg) if (p_stn or p_sh) else f"Hash {p_hash}"
            prob_txt = f"{p_lbl} ({disp}): Not found in Drive registry (Hash `{p_hash}`)."
            problems.append({"page_label": p_lbl, "drawing": disp, "reason": prob_txt})
            table_rows.append({
                "Pages": p_lbl, "Drawing": disp, "PDF Rev / Hash": f"{p_rev or '—'} | {p_hash}",
                "Drive Current": "Not Found", "Status": "Blocked", "Problem": "Not found in Drive registry",
            })
            continue

        disp_found = _vc_display_sheet_id(
            d_entry.get("station", p_stn),
            d_entry.get("location", p_loc),
            d_entry.get("sheet", p_sh),
            d_entry.get("drg_no", p_drg),
        )
        pw = d_entry.get("pending_workflow") if isinstance(d_entry.get("pending_workflow"), dict) else None
        revs = d_entry.get("revisions", []) or []
        latest_app = next((r for r in reversed(revs) if str(r.get("status", "")).upper() == "APPROVED"), None)

        # Duplicate check: same drawing + same revision/hash is a duplicate;
        # same drawing + different revision (e.g. R00 vs R01) proceeds to Drive stage/hash check.
        dup_key = (resolved_dk, p_rev or "", p_hash or "")
        if dup_key in seen_dkeys:
            prob_txt = f"{p_lbl} ({disp_found} · {p_rev or '—'} | {p_hash}): Duplicate sheet inside the same PDF."
            problems.append({"page_label": p_lbl, "drawing": disp_found, "reason": prob_txt})
            table_rows.append({
                "Pages": p_lbl, "Drawing": disp_found, "PDF Rev / Hash": f"{p_rev or '—'} | {p_hash}",
                "Drive Current": "Duplicate", "Status": "Blocked", "Problem": "Duplicate sheet in PDF",
            })
            continue
        seen_dkeys.add(dup_key)

        # Resolve expected Drive state for this role_stage
        pw_stage = str((pw or {}).get("stage", "")).upper()
        pw_rev = str((pw or {}).get("target_rev", "")).upper()
        pw_hash = str((pw or {}).get("draft_short_hash", "")).upper()[:8]
        lat_rev = str((latest_app or {}).get("rev", "")).upper()
        lat_hash = str((latest_app or {}).get("short_hash", "")).upper()[:8]
        lat_shash = str((latest_app or {}).get("signing_short_hash", "")).upper()[:8]

        drive_cur_lbl = (
            f"{pw_rev} | {pw_hash} ({vc_format_stage_label(pw_stage)})"
            if pw_stage in ("PENDING_ASTE", "PENDING_APPROVAL", "RETURNED")
            else (f"{lat_rev} | {lat_hash} (Approved)" if latest_app else "None")
        )

        verdict = lk.get("verdict", "")
        ok_sheet = False
        err_reason = ""

        if stage_u == "VERIFY":
            if verdict == "VALID_LATEST":
                ok_sheet = True
            elif verdict == "PENDING_WORKFLOW":
                ok_sheet = True
                err_reason = f"In progress ({vc_format_stage_label(pw_stage)})"
            elif verdict == "SUPERSEDED":
                err_reason = f"Superseded — latest in Drive is {lat_rev} ({lat_hash})"
            else:
                err_reason = f"Modified / unapproved — latest in Drive is {lat_rev or 'None'} ({lat_hash or '—'})"

        elif stage_u in ("SSE", "ASTE"):
            if pw_stage != "PENDING_ASTE":
                if verdict == "SUPERSEDED":
                    err_reason = f"Outdated revision — Drive is at {lat_rev} ({lat_hash})"
                elif pw_stage == "RETURNED":
                    err_reason = "Returned to SSE — re-lock & download updated PDF first"
                elif pw_stage == "PENDING_APPROVAL":
                    err_reason = "Already forwarded to Dy.CSTE/Sr.DSTE"
                elif latest_app:
                    err_reason = f"Already approved as {lat_rev} ({lat_hash})"
                else:
                    err_reason = "Not locked for ASTE/DSTE checking"
            elif p_hash != pw_hash:
                err_reason = f"Outdated/modified hash `{p_hash}` — Drive locked copy is {pw_rev} (`{pw_hash}`)"
            else:
                ok_sheet = True

        elif stage_u == "APPROVER_PENDING":
            if pw_stage != "PENDING_APPROVAL":
                if verdict == "SUPERSEDED":
                    err_reason = f"Outdated revision — Drive is at {lat_rev} ({lat_hash})"
                elif pw_stage == "PENDING_ASTE":
                    err_reason = "Still pending ASTE/DSTE check & forward"
                elif pw_stage == "RETURNED":
                    err_reason = "Returned to SSE"
                elif latest_app:
                    err_reason = f"Already approved as {lat_rev} ({lat_hash})"
                else:
                    err_reason = "Not pending Dy.CSTE/Sr.DSTE approval"
            elif p_hash != pw_hash:
                err_reason = f"Outdated/modified hash `{p_hash}` — Drive locked copy is {pw_rev} (`{pw_hash}`)"
            else:
                ok_sheet = True

        elif stage_u == "APPROVER_SIGNED":
            if not latest_app:
                err_reason = "No approved revision found in Drive"
            elif p_hash not in {h for h in (lat_hash, lat_shash) if h}:
                err_reason = f"Outdated/wrong hash `{p_hash}` — latest approved in Drive is {lat_rev} (`{lat_hash}`)"
            else:
                ok_sheet = True

        if ok_sheet:
            valid_items.append({
                "dkey": resolved_dk,
                "station": str(d_entry.get("station", p_stn)).strip(),
                "location": str(d_entry.get("location", p_loc)).strip(),
                "sheet": str(d_entry.get("sheet", p_sh)).strip(),
                "drg_no": str(d_entry.get("drg_no", p_drg)).strip(),
                "display": disp_found,
                "pages": cand["pages"],
                "page_label": p_lbl,
                "rev": pw_rev if stage_u in ("SSE", "ASTE", "APPROVER_PENDING") else (lat_rev or p_rev),
                "hash": p_hash,
                "entry": d_entry,
                "pending_workflow": pw,
                "latest_approved": latest_app,
            })
            table_rows.append({
                "Pages": p_lbl,
                "Drawing": disp_found,
                "PDF Rev / Hash": f"{p_rev or '—'} | {p_hash}",
                "Drive Current": drive_cur_lbl,
                "Status": "Verified",
                "Problem": err_reason or "Matches current Drive record",
            })
        else:
            prob_txt = f"{p_lbl} ({disp_found}): {err_reason}"
            problems.append({"page_label": p_lbl, "drawing": disp_found, "reason": prob_txt})
            table_rows.append({
                "Pages": p_lbl,
                "Drawing": disp_found,
                "PDF Rev / Hash": f"{p_rev or '—'} | {p_hash}",
                "Drive Current": drive_cur_lbl,
                "Status": "Blocked",
                "Problem": err_reason,
            })

    # Add unconfirmed scanned pages as blocking items
    for up_pg in unconfirmed_pages:
        p_lbl = f"Page {up_pg}"
        prob_txt = f"{p_lbl}: No readable CTR hash (scanned image page) — enter printed 8-char hash to verify."
        problems.append({"page_label": p_lbl, "drawing": "Scanned Page", "reason": prob_txt})
        table_rows.append({
            "Pages": p_lbl,
            "Drawing": "Scanned Page (No Text Layer)",
            "PDF Rev / Hash": "Needs confirmation",
            "Drive Current": "—",
            "Status": "Needs Hash",
            "Problem": "Enter printed 8-char hash from ALTERATION box",
        })

    is_multi = (len(candidates) + len(unconfirmed_pages) > 1) or (total_pages > 1 and len(valid_items) + len(problems) > 1)
    all_ok = (len(valid_items) > 0 and len(problems) == 0 and len(unconfirmed_pages) == 0)

    if all_ok:
        dsc_note = " (USB DSC preserved intact)" if has_dsc else ""
        msg = f"All **{len(valid_items)}** sheet(s) in `{filename or 'PDF'}` verified against Drive{dsc_note}."
    elif not valid_items and not problems:
        msg = f"No CTR Studio sheets could be read from `{filename or 'this PDF'}`."
    else:
        bad_list = " ; ".join(p["reason"] for p in problems[:5])
        if len(problems) > 5:
            bad_list += f" (+{len(problems) - 5} more)"
        msg = f"Blocked — {len(problems)} sheet(s) failed Drive verification: {bad_list}"

    return all_ok, msg, {
        "status": "VERIFIED" if all_ok else ("NEEDS_SCAN_CONFIRM" if (unconfirmed_pages and len(problems) == len(unconfirmed_pages)) else "BLOCKED"),
        "is_multi": is_multi,
        "total_pages": total_pages,
        "has_dsc": has_dsc,
        "file_sha8": file_sha8,
        "valid_items": valid_items,
        "problems": problems,
        "unconfirmed_pages": unconfirmed_pages,
        "table_rows": table_rows,
    }


def vc_attach_workflow_pdf_package(
    role: str,
    entered_pin: str,
    signer_name: str,
    pdf_bytes: bytes,
    orig_filename: str = "",
    manual_page_hashes: Optional[Dict[int, str]] = None,
    forward_to_officer: str = "",
    aste_remarks: str = "",
) -> Tuple[bool, str, int]:
    """Upload one intact single- or multi-sheet PDF once and link/forward all verified sheets."""
    role_u = vc_normalize_role(role)
    if role_u not in ("SSE", "ASTE"):
        return False, "Only SSE or ASTE/DSTE can attach a workflow PDF package.", 0
    ok_pin, msg_pin, canon = vc_verify_role_or_personal_pin(role_u, signer_name, entered_pin)
    if not ok_pin:
        return False, msg_pin, 0

    reg, _ = vc_load_registry(force_refresh=False)
    ok_pkg, msg_pkg, info = vc_validate_pdf_package(
        pdf_bytes=pdf_bytes,
        role_stage=role_u,
        registry=reg,
        manual_page_hashes=manual_page_hashes,
        filename=orig_filename,
    )
    if not ok_pkg:
        return False, msg_pkg, 0

    items = info["valid_items"]
    first = items[0]
    is_multi = len(items) > 1
    meta_stub = {
        "STATION": first["station"],
        "LOCATION": first["location"],
        "SHEET": f"PKG_{len(items)}SH" if is_multi else first["sheet"],
    }
    rev_tag = f"PKG_{info['file_sha8']}" if is_multi else first["rev"]
    w_rel, w_fid, w_fname, w_err = vc_save_workflow_pdf(
        meta_stub, first["dkey"], rev_tag, role_u, pdf_bytes, orig_filename=orig_filename
    )
    if w_err:
        return False, f"Could not save PDF package: {w_err}", 0

    ts_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    by_clean = canon or signer_name
    off_target = str(forward_to_officer or "").strip() or DEFAULT_META.get("APPROVED_BY", "DY.CSTE/C/BBS")

    updated = 0
    for it in items:
        dkey = it["dkey"]
        d_entry = (reg.get("drawings") or {}).get(dkey) or it["entry"]
        pw = d_entry.get("pending_workflow") if isinstance(d_entry.get("pending_workflow"), dict) else None
        if not pw:
            continue
        pw["workflow_pdf_path"] = w_rel
        pw["workflow_pdf_file_id"] = w_fid
        pw["workflow_pdf_name"] = w_fname
        pw["workflow_pdf_by"] = by_clean
        pw["workflow_pdf_at"] = ts_str
        pw["workflow_pdf_stage"] = role_u
        pw["workflow_pdf_pages"] = it["page_label"]
        pw["workflow_pdf_file_sha8"] = info["file_sha8"]
        if role_u == "ASTE":
            rem_clean = str(aste_remarks or "").strip() or f"Checked, signed PDF ({it['page_label']}) & forwarded to {off_target}"
            pw["stage"] = "PENDING_APPROVAL"
            pw["aste_verified_by"] = by_clean
            pw["aste_verified_at"] = ts_str
            pw["aste_remarks"] = rem_clean
            pw["forwarded_to_officer"] = off_target
            pw["pending_with_role"] = "APPROVER"
            pw["pending_with_user"] = off_target
            pw.setdefault("audit_trail", []).append({
                "stage": "ASTE_VERIFIED",
                "role": "ASTE",
                "by": by_clean,
                "to": off_target,
                "at": ts_str,
                "remarks": rem_clean,
                "hash": pw.get("draft_short_hash", ""),
            })
        else:
            pw.setdefault("audit_trail", []).append({
                "stage": "SSE_PDF_UPLOADED",
                "role": "SSE",
                "by": by_clean,
                "to": str(pw.get("pending_with_user", "")),
                "at": ts_str,
                "remarks": f"Attached signed PDF ({w_fname} · {it['page_label']})",
                "hash": pw.get("draft_short_hash", ""),
            })
        ok_s, msg_s = vc_save_registry(
            reg,
            f"CTR {role_u} Package {dkey} {pw.get('target_rev', '')}",
            changed_dkey=dkey,
            changed_entry=d_entry,
        )
        if not ok_s:
            return False, f"Failed updating `{dkey}`: {msg_s}", updated
        updated += 1

    st.session_state.pop("_vc_rev_pdf_cache", None)
    if role_u == "ASTE":
        return True, f"Forwarded **{updated}** verified sheet(s) with intact signed PDF **`{w_fname}`** to **{off_target}**.", updated
    return True, f"Attached intact signed PDF **`{w_fname}`** to **{updated}** verified sheet(s) for ASTE/DSTE.", updated


def vc_approve_pdf_package(
    entered_pin: str,
    officer_name: str,
    pdf_bytes: bytes,
    orig_filename: str = "",
    manual_page_hashes: Optional[Dict[int, str]] = None,
    officer_remarks: str = "",
    signature_mode: str = "",
    is_attach_only: bool = False,
    symbol_library: Optional[Dict[str, Image.Image]] = None,
    auto_match_keys: Optional[List[str]] = None,
) -> Tuple[bool, str, int]:
    """Approve/publish OR attach a signed single/multi-sheet PDF once to all verified sheets."""
    ok_pin, msg_pin, off_canon = vc_verify_role_or_personal_pin("APPROVER", officer_name, entered_pin)
    if not ok_pin:
        return False, msg_pin, 0

    reg, _ = vc_load_registry(force_refresh=False)
    stage_req = "APPROVER_SIGNED" if is_attach_only else "APPROVER_PENDING"
    ok_pkg, msg_pkg, info = vc_validate_pdf_package(
        pdf_bytes=pdf_bytes,
        role_stage=stage_req,
        registry=reg,
        manual_page_hashes=manual_page_hashes,
        filename=orig_filename,
    )
    if not ok_pkg:
        return False, msg_pkg, 0

    items = info["valid_items"]
    first = items[0]
    is_multi = len(items) > 1
    off_clean = off_canon or officer_name
    folder_meta = {
        "RAILWAY": first["entry"].get("railway", "E.Co.R."),
        "DIVISION": first["entry"].get("division", "DIV-KUR"),
        "STATION": first["station"],
        "LOCATION": first["location"],
    }
    stn_slug = _vc_safe_slug(first["station"]).upper()
    loc_slug = _vc_safe_slug(first["location"]).upper()
    signed_pdf_name = (
        f"{stn_slug}_{loc_slug}_BOOKLET_{len(items)}SH_{info['file_sha8']}_SIGNED.pdf"
        if is_multi
        else f"{stn_slug}_{loc_slug}_SH{_vc_safe_slug(first['sheet'])}_{first['rev']}_SIGNED.pdf"
    )

    # Upload intact signed PDF ONCE to Drive or local/GitHub registry
    drive_signed_id = ""
    drive_signed_url = ""
    signed_rel = ""
    use_gas = _gas_is_configured()
    use_gdrive = use_gas or _gdrive_is_configured()
    if use_gdrive:
        if use_gas:
            gs_res, gs_err = _gas_upload_binary(
                signed_pdf_name, pdf_bytes, "application/pdf", _gdrive_drawing_folder_parts(folder_meta), replace_existing=True
            )
        else:
            gs_res, gs_err = _gdrive_upload_binary(
                signed_pdf_name, pdf_bytes, "application/pdf", _gdrive_drawing_folder_parts(folder_meta), replace_existing=True
            )
        if not gs_res:
            return False, f"Google Drive upload failed: {gs_err}", 0
        drive_signed_id = str(gs_res["id"])
        drive_signed_url = str(gs_res.get("webViewLink", ""))
    else:
        signed_rel = f"registry/signed_pdfs/{stn_slug}/{signed_pdf_name}"
        ok_w, msg_w = _vc_write_file_bytes(signed_rel, pdf_bytes, f"CTR Signed Package {signed_pdf_name}")
        if not ok_w:
            return False, f"Failed to save signed PDF: {msg_w}", 0

    ts_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    updated = 0
    for it in items:
        dkey = it["dkey"]
        d_entry = (reg.get("drawings") or {}).get(dkey) or it["entry"]
        if is_attach_only:
            revs_all = d_entry.get("revisions", []) or []
            target_rev = next((r for r in reversed(revs_all) if str(r.get("status", "")).upper() == "APPROVED"), None)
            if not target_rev:
                continue
            old_app_id = str(target_rev.get("drive_approved_file_id", "")).strip()
            if old_app_id and not _vc_is_drive_file_shared(reg, old_app_id, exclude_dkey=dkey):
                if use_gas:
                    _gas_post("trash_file", {"file_id": old_app_id}, timeout=20)
                elif _gdrive_is_configured():
                    _gdrive_trash_file(old_app_id)
            target_rev["drive_signed_file_id"] = drive_signed_id
            target_rev["drive_signed_url"] = drive_signed_url
            target_rev["signed_pdf_path"] = signed_rel
            target_rev["signed_pdf_name"] = signed_pdf_name
            target_rev["signed_pdf_pages"] = it["page_label"]
            target_rev["signed_pdf_uploaded_at"] = ts_str
            target_rev["drive_approved_file_id"] = ""
            target_rev["drive_approved_url"] = ""
            target_rev["approved_pdf_path"] = ""
            target_rev["approved_pdf_name"] = ""
            if signature_mode:
                target_rev["signature_mode"] = signature_mode
            ok_s, msg_s = vc_save_registry(reg, f"CTR Link Signed Package {dkey} {target_rev.get('rev', '')}", changed_dkey=dkey, changed_entry=d_entry)
            if not ok_s:
                return False, f"Failed linking `{dkey}`: {msg_s}", updated
            updated += 1
        else:
            ok_p, msg_p, new_rec, _ = vc_officer_approve_pending(
                entered_pin=entered_pin,
                station=it["station"],
                location=it["location"],
                sheet_no=it["sheet"],
                officer_name=off_clean,
                officer_remarks=officer_remarks,
                signed_pdf_bytes=None,
                symbol_library=symbol_library,
                auto_match_keys=auto_match_keys,
                use_in_app_esign=False,
            )
            if not ok_p:
                return False, f"Failed approving `{dkey}`: {msg_p}", updated
            # Link the already-uploaded intact signed booklet to this newly approved revision
            d_entry_now = (reg.get("drawings") or {}).get(dkey)
            if d_entry_now and d_entry_now.get("revisions"):
                rec_now = d_entry_now["revisions"][-1]
                old_app_id = str(rec_now.get("drive_approved_file_id", "")).strip()
                if old_app_id and not _vc_is_drive_file_shared(reg, old_app_id, exclude_dkey=dkey):
                    if use_gas:
                        _gas_post("trash_file", {"file_id": old_app_id}, timeout=20)
                    elif _gdrive_is_configured():
                        _gdrive_trash_file(old_app_id)
                rec_now["drive_signed_file_id"] = drive_signed_id
                rec_now["drive_signed_url"] = drive_signed_url
                rec_now["signed_pdf_path"] = signed_rel
                rec_now["signed_pdf_name"] = signed_pdf_name
                rec_now["signed_pdf_pages"] = it["page_label"]
                rec_now["signed_pdf_uploaded_at"] = ts_str
                rec_now["drive_approved_file_id"] = ""
                rec_now["drive_approved_url"] = ""
                rec_now["approved_pdf_path"] = ""
                rec_now["approved_pdf_name"] = ""
                vc_save_registry(reg, f"CTR Link Approved Booklet {dkey} {rec_now.get('rev', '')}", changed_dkey=dkey, changed_entry=d_entry_now)
            updated += 1

    st.session_state.pop("_vc_rev_pdf_cache", None)
    verb = "Archived signed PDF for" if is_attach_only else "Approved & archived signed PDF for"
    return True, f"{verb} **{updated}** verified sheet(s) using intact file **`{signed_pdf_name}`**.", updated


def _vc_norm_sheet_token(sheet_val: str) -> str:
    s = str(sheet_val or "").strip().upper()
    if s.isdigit():
        return str(int(s))
    return s.lstrip("0") or s


def _vc_sheet_lookup_variants(sheet_val: str) -> List[str]:
    s = str(sheet_val or "").strip().upper()
    if not s:
        return []
    out = [s]
    if s.isdigit():
        padded = s.zfill(3)
        stripped = str(int(s))
        for cand in (padded, stripped):
            if cand and cand not in out:
                out.append(cand)
    return out


def vc_verify_lookup(
    drg_no: str = "",
    sheet_no: str = "",
    short_hash: str = "",
    rev_hint: str = "",
    registry: Optional[Dict] = None,
    force_remote: bool = False,
    station: str = "",
    location: str = "",
    dkey_hint: str = "",
) -> Dict:
    """Lookup a drawing by either (a) 8-char hash code OR (b) Station + Location/CTR + Sheet No."""
    h_clean = str(short_hash or "").strip().upper()[:8]
    stn_clean = str(station or "").strip()
    loc_clean = str(location or "").strip()
    drg_clean = str(drg_no or "").strip()
    sh_clean = str(sheet_no or "").strip()

    dkey = str(dkey_hint or "").strip().upper()
    if not dkey and stn_clean and loc_clean and sh_clean:
        dkey = _vc_drawing_key(stn_clean, loc_clean, sh_clean)
    legacy_key = _vc_legacy_drawing_key(drg_clean, sh_clean) if (drg_clean and sh_clean) else ""
    d_entry = None

    def _scan_drawings_local(drawings_map: Dict) -> Tuple[str, Optional[Dict]]:
        if not isinstance(drawings_map, dict):
            return "", None
        # 1. Exact V3 key
        if dkey and dkey in drawings_map:
            return dkey, drawings_map.get(dkey)
        # 2. Normalized Station + Location/CTR + Sheet match (exact first, then partial Location >= 3 chars)
        if stn_clean and loc_clean and sh_clean:
            stn_s = _vc_safe_slug(stn_clean).upper()
            loc_s = _vc_safe_slug(loc_clean).upper()
            sh_norm = _vc_norm_sheet_token(sh_clean)
            partial_hit = None
            for k, en in drawings_map.items():
                if not isinstance(en, dict):
                    continue
                if (
                    _vc_safe_slug(en.get("station", "")).upper() == stn_s
                    and _vc_norm_sheet_token(en.get("sheet", "")) == sh_norm
                ):
                    en_loc = _vc_safe_slug(en.get("location", "")).upper()
                    if en_loc == loc_s:
                        return k, en
                    if partial_hit is None and len(loc_s) >= 3 and (loc_s in en_loc or en_loc in loc_s):
                        partial_hit = (k, en)
            if partial_hit is not None:
                return partial_hit
        # 3. Hash match across revisions AND pending workflows
        if h_clean:
            for k, entry in drawings_map.items():
                if not isinstance(entry, dict):
                    continue
                for r in entry.get("revisions", []):
                    if (
                        str(r.get("short_hash", "")).upper() == h_clean
                        or str(r.get("full_hash", "")).upper().startswith(h_clean)
                        or str(r.get("signing_short_hash", "")).upper() == h_clean
                        or str(r.get("signing_full_hash", "")).upper().startswith(h_clean)
                    ):
                        return k, entry
                pw_c = entry.get("pending_workflow") if isinstance(entry.get("pending_workflow"), dict) else None
                if pw_c and (
                    str(pw_c.get("draft_short_hash", "")).upper() == h_clean
                    or str(pw_c.get("draft_full_hash", "")).upper().startswith(h_clean)
                ):
                    return k, entry
        # 4. Legacy DRG_NO + Sheet fallback
        if legacy_key:
            if legacy_key in drawings_map:
                return legacy_key, drawings_map.get(legacy_key)
            for k, entry in drawings_map.items():
                if isinstance(entry, dict) and _vc_legacy_drawing_key(entry.get("drg_no", ""), entry.get("sheet", "")) == legacy_key:
                    return k, entry
        return "", None

    def _remote_lookup_once(sh_val: str) -> Tuple[str, Optional[Dict]]:
        dk_try = _vc_drawing_key(stn_clean, loc_clean, sh_val) if (stn_clean and loc_clean and sh_val) else dkey
        payload = {
            "dkey": dk_try,
            "station": stn_clean,
            "location": loc_clean,
            "sheet_no": sh_val,
            "drg_no": drg_clean,
            "short_hash": h_clean,
        }
        l_res, l_err = _gas_post("lookup_drawing", payload, timeout=25)
        if l_err:
            st.session_state["_vc_registry_err"] = l_err
            return "", None
        if l_res and l_res.get("found") and isinstance(l_res.get("entry"), dict):
            return str(l_res.get("dkey") or dk_try), l_res["entry"]
        return "", None

    # Remote-first lookup when explicitly requested (Verify & Download search / URL query link)
    if _gas_is_configured() and force_remote:
        sh_candidates_r = _vc_sheet_lookup_variants(sh_clean) or [""]
        for sh_try in sh_candidates_r:
            f_dk, f_en = _remote_lookup_once(sh_try)
            if f_en is not None:
                dkey, d_entry = f_dk, f_en
                cache = st.session_state.get("_vc_registry_cache")
                if isinstance(cache, dict) and isinstance(cache.get("drawings"), dict):
                    cache["drawings"][dkey] = d_entry
                break
        # Fallback 1: force-refresh target station shard & run normalized/partial local scan
        if d_entry is None and stn_clean:
            stn_reg, _ = vc_load_registry(force_refresh=True, station=stn_clean)
            found_k, found_e = _scan_drawings_local((stn_reg or {}).get("drawings") or {})
            if found_e is not None:
                dkey, d_entry = found_k, found_e
        # Fallback 2: if searching by hash without station and index missed it (e.g., signing_short_hash), scan full registry
        if d_entry is None and h_clean and not stn_clean:
            full_reg, _ = vc_load_registry(force_refresh=True, full=True)
            found_k, found_e = _scan_drawings_local((full_reg or {}).get("drawings") or {})
            if found_e is not None:
                dkey, d_entry = found_k, found_e

    # Local / cached shard lookup
    if d_entry is None:
        if registry is None:
            registry, _ = vc_load_registry(force_refresh=False, station=stn_clean)
        drawings = (registry or {}).get("drawings") or {}
        found_k, found_e = _scan_drawings_local(drawings)
        if found_e is not None:
            dkey, d_entry = found_k, found_e

    # Cross-station remote lookup (checks hash across all 100+ stations AND sheet number variants like 5 <-> 005)
    if d_entry is None and _gas_is_configured() and not force_remote:
        sh_candidates = _vc_sheet_lookup_variants(sh_clean) or [""]
        for sh_try in sh_candidates:
            f_dk, f_en = _remote_lookup_once(sh_try)
            if f_en is not None:
                dkey, d_entry = f_dk, f_en
                if isinstance(registry, dict) and isinstance(registry.get("drawings"), dict):
                    registry["drawings"][dkey] = d_entry
                break
        # Fallback: load station shard directly and scan normalized Location/CTR + Sheet
        if d_entry is None and stn_clean:
            stn_reg, _ = vc_load_registry(force_refresh=False, station=stn_clean)
            found_k, found_e = _scan_drawings_local((stn_reg or {}).get("drawings") or {})
            if found_e is not None:
                dkey, d_entry = found_k, found_e

    if stn_clean or loc_clean or sh_clean:
        disp_target = _vc_display_sheet_id(stn_clean or "?", loc_clean or "?", sh_clean or "?", drg_clean)
    else:
        disp_target = f"hash `{h_clean}`" if h_clean else "requested drawing"

    pw_entry = (d_entry or {}).get("pending_workflow") if isinstance((d_entry or {}).get("pending_workflow"), dict) else None
    revs = (d_entry or {}).get("revisions", [])
    if not d_entry or (not revs and not pw_entry):
        miss_txt = (
            f"No drawing matching hash `{h_clean}` was found in the central registry."
            if (h_clean and not (stn_clean or loc_clean or sh_clean))
            else f"No approved revision exists in the central registry for `{disp_target}`."
        )
        return {
            "verdict": "NOT_FOUND",
            "title": "NOT FOUND IN CENTRAL REGISTRY",
            "detail": miss_txt,
            "dkey": dkey,
            "entry": None,
            "matched_rev": None,
            "latest_rev": None,
        }

    latest = None
    for r in reversed(revs):
        if str(r.get("status", "")).upper() == "APPROVED":
            latest = r
            break

    def _approval_chain_text(rec: Dict) -> str:
        parts = []
        if rec.get("checked_by"):
            parts.append(f"SSE: **{rec.get('checked_by')}**")
        if rec.get("verified_by"):
            parts.append(f"ASTE/DSTE: **{rec.get('verified_by')}**")
        parts.append(f"Dy.CSTE/Sr.DSTE: **{rec.get('approved_by', '—')}** ({rec.get('approved_date', '')})")
        return " → ".join(parts)

    # Hash-optional lookup by Station + Location/CTR + Sheet No.
    if not h_clean:
        disp_found = _vc_display_sheet_id(
            d_entry.get("station", stn_clean),
            d_entry.get("location", loc_clean),
            d_entry.get("sheet", sh_clean),
            d_entry.get("drg_no", drg_clean),
        )
        if latest:
            return {
                "verdict": "LATEST_FOUND",
                "title": "CURRENT APPROVED DRAWING FOUND",
                "detail": (
                    f"**{disp_found}** — Latest revision **{latest.get('rev')}** (`{latest.get('short_hash')}`) · "
                    f"{_approval_chain_text(latest)}."
                ),
                "dkey": dkey,
                "entry": d_entry,
                "matched_rev": latest,
                "latest_rev": latest,
            }
        if pw_entry:
            st_pw = str(pw_entry.get("stage", "PENDING_ASTE")).upper()
            stage_lbl = vc_format_stage_label(st_pw)
            return {
                "verdict": "PENDING_WORKFLOW",
                "title": "UNDER CHECKING — NOT YET APPROVED",
                "detail": f"**{disp_found}** (`{pw_entry.get('target_rev', '')}` · `{pw_entry.get('draft_short_hash', '')}`) is currently **{stage_lbl}**.",
                "dkey": dkey,
                "entry": d_entry,
                "matched_rev": None,
                "latest_rev": None,
            }
        return {
            "verdict": "NOT_FOUND",
            "title": "NO APPROVED REVISION FOUND",
            "detail": f"No approved revision exists yet for **{disp_found}**.",
            "dkey": dkey,
            "entry": d_entry,
            "matched_rev": None,
            "latest_rev": None,
        }

    matched = None
    for r in reversed(revs):
        if (
            str(r.get("short_hash", "")).upper() == h_clean
            or str(r.get("full_hash", "")).upper().startswith(h_clean)
            or str(r.get("signing_short_hash", "")).upper() == h_clean
            or str(r.get("signing_full_hash", "")).upper().startswith(h_clean)
        ):
            matched = r
            break

    if pw_entry and (
        str(pw_entry.get("draft_short_hash", "")).upper() == h_clean
        or str(pw_entry.get("draft_full_hash", "")).upper().startswith(h_clean)
    ):
        st_pw = str(pw_entry.get("stage", "PENDING_ASTE")).upper()
        stage_lbl = vc_format_stage_label(st_pw)
        lat_note = f" Latest official revision is **{latest.get('rev')}** (`{latest.get('short_hash')}`)." if latest else ""
        return {
            "verdict": "PENDING_WORKFLOW",
            "title": "UNDER CHECKING — NOT APPROVED FOR SITE EXECUTION",
            "detail": f"Hash `{h_clean}` (`{pw_entry.get('target_rev', '')}`) is currently **{stage_lbl}** (SSE: `{pw_entry.get('sse_checked_by', '—')}`, ASTE/DSTE: `{pw_entry.get('aste_verified_by', '—')}`).{lat_note}",
            "dkey": dkey,
            "entry": d_entry,
            "matched_rev": None,
            "latest_rev": latest,
        }

    disp_found = _vc_display_sheet_id(
        d_entry.get("station", ""), d_entry.get("location", ""), d_entry.get("sheet", ""), d_entry.get("drg_no", "")
    )
    if latest and matched and matched.get("rev") == latest.get("rev"):
        return {
            "verdict": "VALID_LATEST",
            "title": "VALID & LATEST APPROVED DRAWING",
            "detail": f"**{disp_found}** matches latest approved revision **{latest.get('rev')}** (`{latest.get('short_hash')}`) — {_approval_chain_text(latest)}.",
            "dkey": dkey,
            "entry": d_entry,
            "matched_rev": matched,
            "latest_rev": latest,
        }

    if matched is not None and latest is not None:
        return {
            "verdict": "SUPERSEDED",
            "title": "SUPERSEDED / OUTDATED VERSION — DO NOT EXECUTE",
            "detail": f"**{disp_found}** hash `{h_clean}` is older revision **{matched.get('rev')}**. Current latest approved revision is **{latest.get('rev')}** (`{latest.get('short_hash')}`) dated **{latest.get('approved_date')}** ({latest.get('particulars')}).",
            "dkey": dkey,
            "entry": d_entry,
            "matched_rev": matched,
            "latest_rev": latest,
        }

    return {
        "verdict": "UNAPPROVED_OR_MODIFIED",
        "title": "UNAPPROVED DRAFT OR MODIFIED DRAWING",
        "detail": f"Hash `{h_clean}` does NOT match any approved revision for **{disp_found}**. Latest approved revision is **{latest.get('rev') if latest else 'None'}** (`{latest.get('short_hash') if latest else '—'}`).",
        "dkey": dkey,
        "entry": d_entry,
        "matched_rev": None,
        "latest_rev": latest,
    }


def _vc_fmt_diff_val(val) -> str:
    if isinstance(val, bool):
        return "Yes" if val else "No"
    s = str(val if val is not None else "").strip().replace("\n", " / ")
    return s if s else "—"


def _vc_summarize_pin_fields(rec: Dict) -> str:
    parts = []
    for key, lbl in (
        ("Function", "Fn"),
        ("Symbol", "Sym"),
        ("GroupHeader", "Grp"),
        ("TopCable", "Top"),
        ("CableDetail", "Bot"),
    ):
        v = str(rec.get(key, "") or "").strip().replace("\n", " / ")
        if v:
            parts.append(f"{lbl}={v}")
    if rec.get("Looped"):
        parts.append("Looped=Yes")
    return " | ".join(parts) if parts else "Empty"


def vc_compute_terminal_diff(old_rows: List[Dict], new_rows: List[Dict]) -> pd.DataFrame:
    """Compute a smart pin-by-pin terminal diff (range-split aware & coalesced into clean pin spans)."""
    cmp_fields = [
        ("Function", "Function"),
        ("Symbol", "Symbol"),
        ("GroupHeader", "Group Header"),
        ("TopCable", "Top Cable"),
        ("CableDetail", "Bottom Cable"),
        ("Looped", "Looped"),
    ]

    def _expand(rows):
        pin_map: Dict[Tuple[str, int], Dict] = {}
        blank_rows: List[str] = []
        row_order: List[str] = []
        for r in rows or []:
            rid = str(r.get("RowID", "") or "").strip()
            if not rid:
                continue
            if rid not in row_order:
                row_order.append(rid)
            s_raw = r.get("Start")
            e_raw = r.get("End")
            try:
                s = int(s_raw) if s_raw is not None and str(s_raw).strip() != "" else 0
            except Exception:
                s = 0
            try:
                e = int(e_raw) if e_raw is not None and str(e_raw).strip() != "" else s
            except Exception:
                e = s
            if s <= 0:
                if rid not in blank_rows:
                    blank_rows.append(rid)
                continue
            if e < s:
                e = s
            norm_rec = {
                "Function": str(r.get("Function", "") or "").strip(),
                "Symbol": str(r.get("Symbol", "") or "").strip().upper(),
                "GroupHeader": str(r.get("GroupHeader", "") or "").strip(),
                "TopCable": str(r.get("TopCable", "") or "").strip(),
                "CableDetail": str(r.get("CableDetail", "") or "").strip(),
                "Looped": bool(r.get("Looped", False)),
            }
            for pin in range(s, e + 1):
                pin_map[(rid, pin)] = norm_rec
        return pin_map, blank_rows, row_order

    old_pins, old_blanks, old_order = _expand(old_rows)
    new_pins, new_blanks, new_order = _expand(new_rows)

    all_rids: List[str] = []
    for rid in old_order + new_order:
        if rid not in all_rids:
            all_rids.append(rid)

    # Collect atomic pin-level events: (rid, pin, change, field_lbl, old_val, new_val)
    raw_events: List[Tuple[str, int, str, str, str, str]] = []
    for rid in all_rids:
        pins_for_row = sorted({p for (r_k, p) in old_pins.keys() if r_k == rid} | {p for (r_k, p) in new_pins.keys() if r_k == rid})
        for pin in pins_for_row:
            in_old = (rid, pin) in old_pins
            in_new = (rid, pin) in new_pins
            if not in_old and in_new:
                raw_events.append((rid, pin, "Added", "Terminal", "—", _vc_summarize_pin_fields(new_pins[(rid, pin)])))
            elif in_old and not in_new:
                raw_events.append((rid, pin, "Removed", "Terminal", _vc_summarize_pin_fields(old_pins[(rid, pin)]), "—"))
            else:
                orec = old_pins[(rid, pin)]
                nrec = new_pins[(rid, pin)]
                for fkey, flbl in cmp_fields:
                    if orec[fkey] != nrec[fkey]:
                        raw_events.append((rid, pin, "Modified", flbl, _vc_fmt_diff_val(orec[fkey]), _vc_fmt_diff_val(nrec[fkey])))

    # Coalesce contiguous pins sharing the exact same (rid, change, field_lbl, old_val, new_val)
    grouped: Dict[Tuple[str, str, str, str, str], List[int]] = {}
    key_order: List[Tuple[str, str, str, str, str]] = []
    for rid, pin, chg, flbl, ov, nv in raw_events:
        gk = (rid, chg, flbl, ov, nv)
        if gk not in grouped:
            grouped[gk] = []
            key_order.append(gk)
        grouped[gk].append(pin)

    rows_out: List[Dict] = []
    for gk in key_order:
        rid, chg, flbl, ov, nv = gk
        pins_sorted = sorted(set(grouped[gk]))
        # Split into contiguous pin intervals
        start_p = prev_p = pins_sorted[0]
        intervals = []
        for p in pins_sorted[1:]:
            if p == prev_p + 1:
                prev_p = p
            else:
                intervals.append((start_p, prev_p))
                start_p = prev_p = p
        intervals.append((start_p, prev_p))
        for a, b in intervals:
            pin_lbl = f"{a:02d}" if a == b else f"{a:02d}–{b:02d}"
            rows_out.append({
                "Change": chg,
                "Row": rid,
                "Pins": pin_lbl,
                "Field": flbl,
                "Old Value": ov,
                "New Value": nv,
                "Details": f"{flbl}: {ov} → {nv}",
                "_sort_row": all_rids.index(rid),
                "_sort_pin": a,
            })

    # Blank row placeholders added/removed
    for rid in new_blanks:
        if rid not in old_blanks:
            rows_out.append({
                "Change": "Added",
                "Row": rid,
                "Pins": "BLANK ROW",
                "Field": "Row Spacer",
                "Old Value": "—",
                "New Value": "Blank Row",
                "Details": "Added blank row spacer",
                "_sort_row": all_rids.index(rid) if rid in all_rids else 999,
                "_sort_pin": 0,
            })
    for rid in old_blanks:
        if rid not in new_blanks:
            rows_out.append({
                "Change": "Removed",
                "Row": rid,
                "Pins": "BLANK ROW",
                "Field": "Row Spacer",
                "Old Value": "Blank Row",
                "New Value": "—",
                "Details": "Removed blank row spacer",
                "_sort_row": all_rids.index(rid) if rid in all_rids else 999,
                "_sort_pin": 0,
            })

    # Row order change check (only when the same set of rows was reordered)
    common_old = [r for r in old_order if r in new_order]
    common_new = [r for r in new_order if r in old_order]
    if common_old != common_new and len(common_old) >= 2:
        rows_out.append({
            "Change": "Modified",
            "Row": "ALL",
            "Pins": "ORDER",
            "Field": "Row Order",
            "Old Value": ", ".join(common_old),
            "New Value": ", ".join(common_new),
            "Details": f"Row order: {', '.join(common_old)} → {', '.join(common_new)}",
            "_sort_row": 9999,
            "_sort_pin": 0,
        })

    rows_out.sort(key=lambda d: (d["_sort_row"], d["_sort_pin"], d["Field"]))
    for d in rows_out:
        d.pop("_sort_row", None)
        d.pop("_sort_pin", None)
    return pd.DataFrame(rows_out, columns=["Change", "Row", "Pins", "Field", "Old Value", "New Value", "Details"])


def vc_compute_snapshot_diff(old_snap: Optional[Dict], new_snap: Optional[Dict]) -> pd.DataFrame:
    """Compare two full CTR revision snapshots across Terminals, Title Block, Alterations, and Symbol/Layout."""
    cols = ["Category", "Change", "Location", "Field", "Old Value", "New Value"]
    if not old_snap or not new_snap:
        return pd.DataFrame(columns=cols)

    records: List[Dict] = []

    # 1. Pin-by-pin Terminal Schedule differences
    term_df = vc_compute_terminal_diff(old_snap.get("rows", []), new_snap.get("rows", []))
    for _, tr in term_df.iterrows():
        loc_txt = f"Row {tr['Row']} [{tr['Pins']}]" if tr["Pins"] not in ("BLANK ROW", "ORDER") else f"Row {tr['Row']} ({tr['Pins']})"
        records.append({
            "Category": "Terminal",
            "Change": tr["Change"],
            "Location": loc_txt,
            "Field": tr["Field"],
            "Old Value": tr["Old Value"],
            "New Value": tr["New Value"],
        })

    # 2. Title Block & Metadata differences
    old_meta = dict(old_snap.get("meta") or {})
    new_meta = dict(new_snap.get("meta") or {})
    meta_labels = {
        "HEADING": "Sheet Heading",
        "RAILWAY": "Railway Zone",
        "DIVISION": "Division",
        "STATION": "Station",
        "LOCATION": "Location / Rack",
        "TITLE": "Drawing Title",
        "SIP_REF": "SIP / PCSTE Ref",
        "DRG_NO": "Drawing No",
        "DRG_SUB": "Drawing Sub-Code",
        "SHEET": "Sheet No",
        "PREPARED_BY": "Prepared By",
        "DRAWN_BY": "Drawn By",
        "CHECKED_1": "Checked By (1)",
        "CHECKED_2": "Checked By (2)",
        "APPROVED_BY": "Approved By",
        "PINS_PER_ROW": "Pins Per Row",
    }
    all_meta_keys = sorted(
        {k for k in (set(old_meta.keys()) | set(new_meta.keys())) if str(k).upper() != "FILENAME"}
    )
    for mk in all_meta_keys:
        ov = str(old_meta.get(mk, "") or "").strip()
        nv = str(new_meta.get(mk, "") or "").strip()
        if ov != nv:
            chg = "Added" if (not ov and nv) else ("Removed" if (ov and not nv) else "Modified")
            records.append({
                "Category": "Title Block",
                "Change": chg,
                "Location": "Title Block",
                "Field": meta_labels.get(mk, mk),
                "Old Value": _vc_fmt_diff_val(ov),
                "New Value": _vc_fmt_diff_val(nv),
            })

    # 3. Alteration Column Ledger differences
    def _clean_alt_list(alts):
        out = []
        for a in alts or []:
            rec = {c: str(a.get(c, "") or "").strip() for c in ALT_COLUMNS}
            if any(rec.values()):
                out.append(rec)
        return out

    old_alts = _clean_alt_list(old_snap.get("alterations"))
    new_alts = _clean_alt_list(new_snap.get("alterations"))

    def _alt_key(rec, idx):
        an = rec.get("AltNo", "").strip().upper()
        return f"ALT:{an}" if an else f"IDX:{idx}"

    old_alt_map = {_alt_key(a, i): a for i, a in enumerate(old_alts)}
    new_alt_map = {_alt_key(a, i): a for i, a in enumerate(new_alts)}
    for ak in list(dict.fromkeys(list(old_alt_map.keys()) + list(new_alt_map.keys()))):
        oa = old_alt_map.get(ak)
        na = new_alt_map.get(ak)
        lbl = (na or oa).get("AltNo") or ak.replace("IDX:", "Entry #")
        if oa is None and na is not None:
            txt = " | ".join(p for p in [na["Date"], na["Particulars"], f"Sign: {na['Sign']}" if na["Sign"] else ""] if p)
            records.append({
                "Category": "Alteration",
                "Change": "Added",
                "Location": f"Alt {lbl}",
                "Field": "Revision Entry",
                "Old Value": "—",
                "New Value": txt or "—",
            })
        elif na is None and oa is not None:
            txt = " | ".join(p for p in [oa["Date"], oa["Particulars"], f"Sign: {oa['Sign']}" if oa["Sign"] else ""] if p)
            records.append({
                "Category": "Alteration",
                "Change": "Removed",
                "Location": f"Alt {lbl}",
                "Field": "Revision Entry",
                "Old Value": txt or "—",
                "New Value": "—",
            })
        elif oa != na:
            for col in ALT_COLUMNS:
                if oa[col] != na[col]:
                    records.append({
                        "Category": "Alteration",
                        "Change": "Modified",
                        "Location": f"Alt {lbl}",
                        "Field": col,
                        "Old Value": _vc_fmt_diff_val(oa[col]),
                        "New Value": _vc_fmt_diff_val(na[col]),
                    })

    # 4. Layout Settings & Per-Symbol Position/Scale Tuning differences
    old_rs = dict(old_snap.get("render_settings") or {})
    new_rs = dict(new_snap.get("render_settings") or {})
    rs_fields = [
        ("symbol_placement", "Symbol Placement"),
        ("group_style", "Grouping Style"),
        ("symbol_scale", "Global Symbol Scale"),
        ("show_symbol_pin_nums", "Show Pin # Under Symbols"),
    ]
    for rk, rlbl in rs_fields:
        ov = old_rs.get(rk)
        nv = new_rs.get(rk)
        if ov != nv:
            records.append({
                "Category": "Symbol / Layout",
                "Change": "Modified",
                "Location": "Sheet Settings",
                "Field": rlbl,
                "Old Value": _vc_fmt_diff_val(ov),
                "New Value": _vc_fmt_diff_val(nv),
            })

    old_adjs = dict(old_rs.get("symbol_adjustments") or {})
    new_adjs = dict(new_rs.get("symbol_adjustments") or {})
    for sk in sorted(set(old_adjs.keys()) | set(new_adjs.keys())):
        parts = str(sk).split("|")
        if len(parts) == 3:
            s_loc = f"Row {parts[0]} [{int(parts[1]):02d}–{int(parts[2]):02d}]" if parts[1] != parts[2] else f"Row {parts[0]} [{int(parts[1]):02d}]"
        else:
            s_loc = str(sk)
        oa = old_adjs.get(sk)
        na = new_adjs.get(sk)
        if oa is None and na is not None:
            records.append({
                "Category": "Symbol / Layout",
                "Change": "Added",
                "Location": s_loc,
                "Field": "Symbol Tuning",
                "Old Value": "Default",
                "New Value": ", ".join(f"{k}={v}" for k, v in sorted(na.items())),
            })
        elif na is None and oa is not None:
            records.append({
                "Category": "Symbol / Layout",
                "Change": "Removed",
                "Location": s_loc,
                "Field": "Symbol Tuning",
                "Old Value": ", ".join(f"{k}={v}" for k, v in sorted(oa.items())),
                "New Value": "Default",
            })
        elif oa != na:
            for ak in ("scale", "dx", "dy", "func_dy"):
                if oa.get(ak) != na.get(ak):
                    records.append({
                        "Category": "Symbol / Layout",
                        "Change": "Modified",
                        "Location": s_loc,
                        "Field": f"Tuning ({ak})",
                        "Old Value": _vc_fmt_diff_val(oa.get(ak)),
                        "New Value": _vc_fmt_diff_val(na.get(ak)),
                    })

    return pd.DataFrame(records, columns=cols)


def vc_build_master_register_xlsx(
    registry: Dict,
    station_links: Optional[Dict[str, Dict]] = None,
) -> bytes:
    """Generate a styled Master Drawing Register (.xlsx) for CRS / S&T audits."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Master_Drawing_Register"
    navy = PatternFill("solid", fgColor="0F3D4C")
    zebra = PatternFill("solid", fgColor="F8FAFC")
    white = PatternFill("solid", fgColor="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    links_map = station_links if station_links is not None else (st.session_state.get("_vc_station_sheet_links") or {})

    headers = [
        "Unique ID", "Station", "Rack / Location", "Sheet", "Drawing No", "Heading",
        "Latest Rev", "Short Hash", "Status", "Checked By (SSE)", "Checked By (ASTE/DSTE)",
        "Approved By (Dy.CSTE/Sr.DSTE)", "Approved Date", "Signature Mode", "Drive Upload Status", "Particulars", "Concerned Station Sheet",
    ]
    ws.merge_cells("A1:Q1")
    ws["A1"] = f"CTR STUDIO — CENTRAL MASTER DRAWING REGISTER (Generated {datetime.datetime.now().strftime('%d-%m-%Y %H:%M')})"
    ws["A1"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    ws["A1"].fill = navy
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.row_dimensions[2].height = 22
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(row=2, column=ci, value=h)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="334E68")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr

    r_idx = 3
    for dkey in sorted((registry.get("drawings") or {}).keys()):
        entry = registry["drawings"][dkey]
        revs = entry.get("revisions", [])
        latest = next((r for r in reversed(revs) if str(r.get("status", "")).upper() == "APPROVED"), revs[-1] if revs else {})
        stn_name = str(entry.get("station", "") or "").strip()
        stn_slug = _vc_safe_slug(stn_name or "GENERAL").upper()
        stn_sheet_lbl = f"{stn_slug}_CTR_Register"
        stn_sheet_url = str((links_map.get(stn_slug) or {}).get("sheet_url", "") or "").strip()

        pw = entry.get("pending_workflow") if isinstance(entry.get("pending_workflow"), dict) else {}
        row_status = latest.get("status", "") or pw.get("stage", "DRAFT")
        vals = [
            dkey,
            stn_name,
            entry.get("location", ""),
            entry.get("sheet", ""),
            entry.get("drg_no", ""),
            entry.get("heading", ""),
            latest.get("rev", "") or pw.get("target_rev", ""),
            latest.get("short_hash", "") or pw.get("draft_short_hash", ""),
            row_status,
            latest.get("checked_by", "") or pw.get("sse_checked_by", ""),
            latest.get("verified_by", "") or pw.get("aste_verified_by", ""),
            latest.get("approved_by", ""),
            latest.get("approved_date", ""),
            latest.get("signature_mode", "") or pw.get("signature_mode", ""),
            ("Signed PDF Uploaded" if (latest.get("drive_signed_file_id") or latest.get("signed_pdf_path")) else "Pending Signed PDF Upload") if latest else "Not Issued",
            latest.get("particulars", "") or pw.get("particulars", ""),
            stn_sheet_lbl,
        ]
        fill = zebra if r_idx % 2 == 0 else white
        for ci, v in enumerate(vals, start=1):
            c = ws.cell(row=r_idx, column=ci, value=v)
            if ci == 17 and stn_sheet_url:
                c.hyperlink = stn_sheet_url
                c.font = Font(name="Calibri", size=10, color="0F3D4C", underline="single")
            else:
                c.font = Font(name="Calibri", size=10, color="0F172A")
            c.fill = fill
            c.border = bdr
            c.alignment = Alignment(horizontal="center" if ci in (4, 7, 8, 9, 13, 15) else "left", vertical="center", wrap_text=True)
        ws.row_dimensions[r_idx].height = 20
        r_idx += 1

    widths = {1: 34, 2: 16, 3: 20, 4: 8, 5: 20, 6: 18, 7: 11, 8: 12, 9: 16, 10: 16, 11: 16, 12: 18, 13: 14, 14: 26, 15: 18, 16: 36, 17: 28}
    for ci, w in widths.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# ReportLab A3 Landscape PDF Engine (E.Co.R. / MRDL CTR Layout)
# ---------------------------------------------------------------------------
def _draw_titleblock_signature(
    c: canvas.Canvas,
    x_left: float,
    x_right: float,
    y_bot: float,
    y_top: float,
    sig_rec: Optional[Dict],
):
    """Stamp an officer's in-app e-Signature image + verification date cleanly inside a title-block box."""
    if not isinstance(sig_rec, dict) or not sig_rec:
        return
    if str(sig_rec.get("mode", "")).lower() == "hard_copy" and not sig_rec.get("sig_b64"):
        return
    box_w = max(10.0, (x_right - x_left) - 6.0)
    box_h = max(10.0, (y_top - y_bot) - 2.0)
    cx = (x_left + x_right) / 2.0
    dt_raw = str(sig_rec.get("date", "") or str(sig_rec.get("at", ""))[:10]).strip()
    by_txt = str(sig_rec.get("by", "")).strip()
    sig_b64 = str(sig_rec.get("sig_b64", "") or "").strip()

    date_band_h = 8.5
    img_drawn = False
    if sig_b64:
        try:
            raw_png = base64.b64decode(sig_b64)
            with Image.open(io.BytesIO(raw_png)) as im_s:
                im_rgba = im_s.convert("RGBA")
                aspect = im_rgba.width / max(1.0, float(im_rgba.height))
                avail_h = max(8.0, box_h - date_band_h - 3.0)
                avail_w = box_w - 4.0
                dw = min(avail_w, avail_h * aspect)
                dh = dw / max(0.05, aspect)
                if dh > avail_h:
                    dh = avail_h
                    dw = dh * aspect
                iy = y_bot + date_band_h + max(1.0, (avail_h - dh) / 2.0)
                c.drawImage(ImageReader(im_rgba), cx - dw / 2.0, iy, width=dw, height=dh, mask="auto")
                img_drawn = True
        except Exception:
            img_drawn = False

    if not img_drawn and by_txt:
        # Clean typographic PIN e-Signed stamp when officer signed without a custom ink image
        c.saveState()
        c.setFillColorRGB(0.06, 0.16, 0.36)
        fsize = 7.4
        lbl = by_txt[:20]
        while fsize > 5.4 and _measure_pdf_text_width_pt(lbl, fsize, "Times-BoldItalic") > box_w - 2.0:
            fsize -= 0.4
        c.setFont("Times-BoldItalic", fsize)
        c.drawCentredString(cx, y_bot + date_band_h + (box_h - date_band_h) * 0.42, lbl)
        c.restoreState()

    stamp_txt = f"e-Signed {dt_raw}" if dt_raw else "e-Signed"
    c.saveState()
    c.setFillColorRGB(0.18, 0.28, 0.36)
    c.setFont("Helvetica", 4.9)
    c.drawCentredString(cx, y_bot + 2.4, stamp_txt[:24])
    c.restoreState()
    c.setFillColor(colors.black)


def draw_mrdl_frame(
    c: canvas.Canvas,
    meta: Dict[str, str],
    alterations: Optional[List[Dict[str, str]]] = None,
    vc_stamp: Optional[Dict] = None,
):
    """Draw A3 border, left-most ALTERATION column, optional QR/version stamp, SIP line, and bottom title block."""
    alterations = alterations or []
    inner_x = MARGIN
    inner_y = MARGIN
    inner_w = PAGE_WIDTH - 2 * MARGIN
    inner_h = PAGE_HEIGHT - 2 * MARGIN
    footer_top = inner_y + FOOTER_H
    draw_left = inner_x + ALT_COL_W

    # 1. Outer A3 Border
    c.setStrokeColor(colors.black)
    c.setFillColor(colors.black)
    c.setLineWidth(1.4)
    c.rect(inner_x, inner_y, inner_w, inner_h)

    # 2. Left-most ALTERATION column (top border down to footer_top)
    c.setLineWidth(0.9)
    c.line(draw_left, footer_top, draw_left, PAGE_HEIGHT - MARGIN)
    c.setFont("Helvetica-Bold", 8.5)
    c.drawCentredString(inner_x + ALT_COL_W / 2, PAGE_HEIGHT - MARGIN - 24, "ALTERATION")

    has_vc_box = bool(vc_stamp and vc_stamp.get("show_stamp", True))
    alt_floor_y = footer_top + (48.0 if has_vc_box else 14.0)
    alt_y = PAGE_HEIGHT - MARGIN - 46
    skipped_alts, vis_blocks = _prepare_alteration_blocks(alterations, alt_y, alt_floor_y, max_chars=18)
    if skipped_alts > 0:
        c.setFont("Helvetica-Oblique", 5.6)
        c.drawCentredString(inner_x + ALT_COL_W / 2.0, alt_y + 2, f"... {skipped_alts} earlier rev(s) in History")
        alt_y -= 11.0
    for blk in vis_blocks:
        if alt_y < alt_floor_y:
            break
        if blk["header"]:
            c.setFont("Helvetica-Bold", 6.8)
            c.drawString(inner_x + 4, alt_y, blk["header"])
            alt_y -= 9.0
        c.setFont("Helvetica", 6.5)
        for ln in blk["lines"]:
            if alt_y > alt_floor_y - 4:
                c.drawString(inner_x + 4, alt_y, ln)
                alt_y -= 8.5
        if blk["sign"] and alt_y > alt_floor_y - 4:
            c.setFont("Helvetica-Oblique", 6.2)
            c.drawString(inner_x + 4, alt_y, f"Sign: {blk['sign']}")
            alt_y -= 9.0
        c.setLineWidth(0.4)
        c.line(inner_x + 3, alt_y + 3, draw_left - 3, alt_y + 3)
        alt_y -= 7.0

    # 2b. Compact Hash-Only Version & Verification Box at bottom of ALTERATION column (no QR code)
    if has_vc_box:
        box_top = footer_top + 42.0
        cx_alt = inner_x + ALT_COL_W / 2.0
        c.setStrokeColor(colors.black)
        c.setFillColor(colors.black)
        c.setLineWidth(0.75)
        c.line(inner_x, box_top, draw_left, box_top)
        c.setFont("Helvetica-Bold", 5.6)
        c.drawCentredString(cx_alt, box_top - 8.0, "VERSION / HASH")

        rev_txt = str(vc_stamp.get("rev", "DRAFT"))
        hash_txt = str(vc_stamp.get("short_hash", ""))
        status_txt = str(vc_stamp.get("status", "DRAFT")).upper()
        c.setFillColor(colors.black)
        c.setFont("Helvetica-Bold", 6.8)
        c.drawCentredString(cx_alt, footer_top + 23.0, f"{rev_txt} | {hash_txt}")
        c.setFont("Helvetica-Bold", 5.3)
        if status_txt == "APPROVED":
            dt_short = str(vc_stamp.get("approved_at", ""))[:10]
            c.drawCentredString(cx_alt, footer_top + 13.5, f"APPROVED {dt_short}".strip())
        elif status_txt == "SUPERSEDED":
            c.drawCentredString(cx_alt, footer_top + 13.5, "SUPERSEDED REV")
        elif status_txt in ("PENDING_ASTE", "PENDING_APPROVAL"):
            c.drawCentredString(cx_alt, footer_top + 13.5, "CONTROLLED COPY")
        elif status_txt == "RETURNED":
            c.drawCentredString(cx_alt, footer_top + 13.5, "RETURNED TO SSE")
        else:
            c.drawCentredString(cx_alt, footer_top + 13.5, "DRAFT")
        c.setFont("Helvetica", 4.7)
        c.drawCentredString(cx_alt, footer_top + 5.0, "VERIFY HASH IN CTR STUDIO")

    # Watermarks intentionally disabled across all sheet statuses (clean A3 drawing canvas)

    # 3. Sheet Heading centered in drawing canvas
    draw_center_x = draw_left + (PAGE_WIDTH - MARGIN - draw_left) / 2
    c.setFont("Helvetica-Bold", 14.5)
    c.drawCentredString(draw_center_x, PAGE_HEIGHT - MARGIN - 28, str(meta.get("HEADING", "")))

    # 4. SIP / PCSTE Reference line directly above bottom title block
    sip_ref = str(meta.get("SIP_REF", "")).strip()
    if sip_ref:
        c.setFont("Helvetica", 7.8)
        c.drawRightString(PAGE_WIDTH - MARGIN - 4, footer_top + 4, sip_ref)

    # 5. Full-width Bottom Title Block (8 proportional sections)
    c.setLineWidth(1.2)
    c.line(inner_x, footer_top, PAGE_WIDTH - MARGIN, footer_top)

    ratios = [0.165, 0.105, 0.050, 0.185, 0.150, 0.125, 0.140, 0.080]
    xs = [inner_x]
    for r in ratios:
        xs.append(xs[-1] + inner_w * r)
    xs[-1] = PAGE_WIDTH - MARGIN

    c.setLineWidth(0.9)
    for x in xs[1:-1]:
        c.line(x, inner_y, x, footer_top)

    hdr_y = footer_top - 16
    desig_y = inner_y + 15

    # Box 0: PREPARED BY
    c.line(xs[0], hdr_y, xs[1], hdr_y)
    c.setFont("Helvetica-Bold", 8.5)
    c.drawCentredString((xs[0] + xs[1]) / 2, hdr_y + 4.5, "PREPARED BY")
    c.setFont("Helvetica-Bold", 9.0)
    c.drawCentredString((xs[0] + xs[1]) / 2, inner_y + (FOOTER_H - 16) / 2 - 3, str(meta.get("PREPARED_BY", "")))

    # Box 1: DRAWN BY
    c.line(xs[1], hdr_y, xs[2], hdr_y)
    c.line(xs[1], desig_y, xs[2], desig_y)
    c.setFont("Helvetica-Bold", 8.5)
    c.drawCentredString((xs[1] + xs[2]) / 2, hdr_y + 4.5, "DRAWN BY")
    drawn_by = str(meta.get("DRAWN_BY", "")).strip()
    if drawn_by:
        c.setFont("Helvetica", 7.5)
        c.drawCentredString((xs[1] + xs[2]) / 2, inner_y + 4.5, drawn_by[:22])

    # Box 2: Railway / Division
    c.setFont("Times-Roman", 11)
    c.drawCentredString((xs[2] + xs[3]) / 2, inner_y + FOOTER_H * 0.56, str(meta.get("RAILWAY", "E.Co.R.")))
    c.setFont("Helvetica", 8)
    c.drawCentredString((xs[2] + xs[3]) / 2, inner_y + 5, str(meta.get("DIVISION", "DIV-KUR")))

    # Box 3: CHECKED (split into 2 sub-columns)
    mid_chk = xs[3] + (xs[4] - xs[3]) * 0.44
    c.line(xs[3], hdr_y, xs[4], hdr_y)
    c.line(xs[3], desig_y, xs[4], desig_y)
    c.line(mid_chk, inner_y, mid_chk, hdr_y)
    c.setFont("Helvetica", 7.5)
    c.drawCentredString((xs[3] + xs[4]) / 2, hdr_y + 4.5, "CHECKED")
    c.setFont("Helvetica", 7.0)
    c.drawCentredString((xs[3] + mid_chk) / 2, inner_y + 4.5, str(meta.get("CHECKED_1", ""))[:18])
    c.drawCentredString((mid_chk + xs[4]) / 2, inner_y + 4.5, str(meta.get("CHECKED_2", ""))[:20])

    # Box 4: APPROVED
    c.line(xs[4], hdr_y, xs[5], hdr_y)
    c.line(xs[4], desig_y, xs[5], desig_y)
    c.setFont("Helvetica", 7.5)
    c.drawCentredString((xs[4] + xs[5]) / 2, hdr_y + 4.5, "APPROVED")
    c.setFont("Helvetica", 7.0)
    c.drawCentredString((xs[4] + xs[5]) / 2, inner_y + 4.5, str(meta.get("APPROVED_BY", ""))[:24])

    # Stamp In-App e-Signatures cleanly inside CHECKED (SSE Left, ASTE/DSTE Right) & APPROVED boxes
    tb_sigs = (vc_stamp or {}).get("signatures") if isinstance(vc_stamp, dict) else None
    if isinstance(tb_sigs, dict) and tb_sigs:
        if tb_sigs.get("sse"):
            _draw_titleblock_signature(c, xs[3], mid_chk, desig_y, hdr_y, tb_sigs.get("sse"))
        if tb_sigs.get("aste"):
            _draw_titleblock_signature(c, mid_chk, xs[4], desig_y, hdr_y, tb_sigs.get("aste"))
        if tb_sigs.get("approver"):
            _draw_titleblock_signature(c, xs[4], xs[5], desig_y, hdr_y, tb_sigs.get("approver"))

    # Box 5: LOCATION & DRAWING TITLE
    cx5 = (xs[5] + xs[6]) / 2
    loc_line = str(meta.get("LOCATION", "")).strip()
    title_raw = str(meta.get("TITLE", "CABLE LAYOUT & TERMINATION DETAILS")).strip()
    if "&" in title_raw:
        t1, t2 = title_raw.split("&", 1)
        title_lines = [loc_line, f"{t1.strip()} &", t2.strip()]
    else:
        title_lines = [loc_line, title_raw]
    c.setFont("Helvetica", 8.5)
    start_ty = footer_top - 22
    for idx_l, tline in enumerate(title_lines[:3]):
        c.drawCentredString(cx5, start_ty - idx_l * 14, tline[:28])

    # Box 6: STATION NAME
    c.setFont("Times-Bold", 12.5)
    c.drawCentredString((xs[6] + xs[7]) / 2, inner_y + FOOTER_H / 2 - 4, str(meta.get("STATION", "")))

    # Box 7: SH NO. / DRG NO. / DRG SUB
    c.line(xs[7], footer_top - 14, xs[8], footer_top - 14)
    c.line(xs[7], inner_y + 24, xs[8], inner_y + 24)
    c.setFont("Helvetica", 7.2)
    c.drawString(xs[7] + 4, footer_top - 10, f"SH NO :   {meta.get('SHEET', '')}")

    drg_no = str(meta.get("DRG_NO", "")).strip()
    c.setFont("Helvetica", 8.5)
    if len(drg_no) > 13 and "." in drg_no:
        split_at = drg_no.rfind(".", 0, 14) + 1
        c.drawString(xs[7] + 3, footer_top - 27, drg_no[:split_at])
        c.drawString(xs[7] + 3, footer_top - 39, drg_no[split_at:])
    else:
        c.drawString(xs[7] + 3, footer_top - 33, drg_no)

    c.setFont("Helvetica", 8.5)
    c.drawString(xs[7] + 8, inner_y + 8, str(meta.get("DRG_SUB", "OD")))


def draw_ara_pin(c: canvas.Canvas, cx: float, cy_bottom: float, pin_num: int, pin_h: float = 24.0):
    """Draw one vertical oblong ARA terminal link with screw circles and rotated number."""
    half_w = 2.6
    r = 1.9
    cy_top = cy_bottom + pin_h

    c.setStrokeColor(colors.black)
    c.setFillColor(colors.white)
    c.setLineWidth(0.8)
    c.roundRect(cx - half_w, cy_bottom - 2.6, 2 * half_w, pin_h + 5.2, half_w, stroke=1, fill=1)

    c.setLineWidth(0.75)
    c.circle(cx, cy_top, r, stroke=1, fill=1)
    c.circle(cx, cy_bottom, r, stroke=1, fill=1)
    c.setFillColor(colors.black)
    c.circle(cx, cy_top, 0.75, stroke=0, fill=1)
    c.circle(cx, cy_bottom, 0.75, stroke=0, fill=1)

    c.saveState()
    c.translate(cx - 5.2, cy_bottom + pin_h / 2)
    c.rotate(90)
    c.setFont("Helvetica-Bold", 6.5)
    c.drawCentredString(0, 0, f"{pin_num:02d}")
    c.restoreState()


def draw_split_link_pin(c: canvas.Canvas, cx: float, cy_bottom: float, pin_num: int, pin_h: float = 24.0):
    """Draw one disconnected terminal link: single circular lug on top side and single circular lug on bottom side."""
    half_w = 2.6
    r = 1.9
    cy_top = cy_bottom + pin_h

    c.setStrokeColor(colors.black)
    c.setFillColor(colors.white)
    c.setLineWidth(0.8)
    # Upper disconnected circular lug (1 circle on top side — identical to bottom side)
    c.roundRect(cx - half_w, cy_top - half_w, 2 * half_w, 2 * half_w, half_w, stroke=1, fill=1)
    # Lower disconnected circular lug (1 circle on bottom side)
    c.roundRect(cx - half_w, cy_bottom - half_w, 2 * half_w, 2 * half_w, half_w, stroke=1, fill=1)

    # Screw circles: 1 on top side, 1 on bottom side
    c.setLineWidth(0.75)
    for y_c in (cy_top, cy_bottom):
        c.setFillColor(colors.white)
        c.circle(cx, y_c, r, stroke=1, fill=1)
        c.setFillColor(colors.black)
        c.circle(cx, y_c, 0.72, stroke=0, fill=1)

    # Center terminal number directly along the link centerline (x = cx) in the open gap
    c.saveState()
    c.translate(cx + 2.33, cy_bottom + pin_h / 2)
    c.rotate(90)
    c.setFont("Helvetica-Bold", 6.5)
    c.drawCentredString(0, 0, f"{pin_num:02d}")
    c.restoreState()


def _get_entry_symbol_adjustment(
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]],
    sheet_id: int,
    row_id: str,
    start: int,
    end: int,
    default_scale: float,
) -> Tuple[float, float, float, float]:
    """Return (eff_scale, dx, dy, func_dy) for a specific (sheet_id, RowID, Start, End) entry."""
    if not symbol_adjustments:
        return max(0.3, float(default_scale)), 0.0, 0.0, 0.0
    adj = symbol_adjustments.get((int(sheet_id), str(row_id).strip(), int(start), int(end)))
    if not adj:
        return max(0.3, float(default_scale)), 0.0, 0.0, 0.0
    eff_scale = max(0.3, float(adj.get("scale", default_scale)))
    dx = float(adj.get("dx", 0.0))
    dy = float(adj.get("dy", 0.0))
    func_dy = float(adj.get("func_dy", 0.0))
    return eff_scale, dx, dy, func_dy


def _adjustments_fingerprint(
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]],
) -> Tuple:
    if not symbol_adjustments:
        return ()
    return tuple(
        (
            k,
            round(float(v.get("scale", 1.0)), 3),
            round(float(v.get("dx", 0.0)), 2),
            round(float(v.get("dy", 0.0)), 2),
            round(float(v.get("func_dy", 0.0)), 2),
        )
        for k, v in sorted(symbol_adjustments.items())
    )



def _measure_pdf_text_width_pt(text: str, font_size: float = 6.8, font_name: str = "Helvetica") -> float:
    """Measure rendered single-line text width in points for collision & skyline checks."""
    clean = str(text or "")
    if not clean:
        return 0.0
    try:
        from reportlab.pdfbase.pdfmetrics import stringWidth
        return float(stringWidth(clean, font_name, font_size))
    except Exception:
        return len(clean) * font_size * 0.56


def _intervals_overlap(l1: float, r1: float, l2: float, r2: float, pad: float = 2.0) -> bool:
    return (r1 + pad) >= l2 and (r2 + pad) >= l1


def _compute_ctr_row_layout(
    row_id: str,
    group_df: pd.DataFrame,
    strip_x: float,
    pin_pitch: float,
    symbol_library: Optional[Dict[str, Image.Image]] = None,
    available_symbol_keys: Optional[List[str]] = None,
    symbol_placement: str = "replace",
    group_style: str = "detached_bracket",
    auto_match_keys: Optional[List[str]] = None,
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_id: int = 0,
    is_dxf: bool = False,
    row_idx: int = 0,
    cable_continuity_map: Optional[Dict[Tuple[int, str, int, int], Dict]] = None,
) -> Dict:
    """Compute exact per-element relative Y positions and X-interval top/bottom skylines for one CTR row.

    All Y values are relative to row_y = 0 (positive upward, negative downward).
    Single source of truth shared by PDF rendering, DXF/DWG rendering, and pairwise row-pitch spacing.
    """
    pin_h = 24.0
    pin_top = pin_h
    sorted_df = group_df.sort_values("Start")

    def pin_x(n: int) -> float:
        return strip_x + (n - 1) * pin_pitch

    active_pins = set()
    replaced_pins = set()
    entries = []
    # Skylines: list of (x_left, x_right, y_edge)
    top_boxes: List[Tuple[float, float, float]] = []
    bot_boxes: List[Tuple[float, float, float]] = []

    sym_keys_pool = (
        list(available_symbol_keys)
        if available_symbol_keys is not None
        else list((symbol_library or {}).keys())
    )

    for _, r in sorted_df.iterrows():
        s = int(r["Start"])
        e = int(r["End"])
        if s <= 0 or e < s:
            continue
        sym_col = str(r.get("Symbol", "")).strip()
        func_text = str(r.get("Function", "")).strip()
        if _is_blank_entry(row_id, s, e, func_text, sym_col):
            continue

        is_split_link = sym_col.upper() == BUILTIN_SPLIT_LINK_SYMBOL
        is_builtin_pins = sym_col.upper() == BUILTIN_PIN_SYMBOL
        if is_dxf:
            if is_builtin_pins or is_split_link:
                sym_key = None
            else:
                sym_key = resolve_symbol_key(sym_col, func_text, sym_keys_pool, auto_match_keys=auto_match_keys)
                if sym_key is None and sym_col:
                    sym_key = os.path.splitext(sym_col.upper())[0]
            sym_img = None
            has_symbol = sym_key is not None
        else:
            sym_key, sym_img = resolve_symbol(
                sym_col, func_text, symbol_library or {}, auto_match_keys=auto_match_keys
            )
            has_symbol = sym_img is not None

        for p in range(s, e + 1):
            active_pins.add(p)
            if has_symbol and symbol_placement == "replace":
                replaced_pins.add(p)

        x_s, x_e = pin_x(s), pin_x(e)
        x_mid = (x_s + x_e) / 2.0
        span_w = max(pin_pitch * 0.85, (x_e - x_s) + pin_pitch * 0.55)
        lines = [ln.strip() for ln in func_text.split("\n") if ln.strip()]
        is_looped = bool(r.get("Looped", False))

        ent = {
            "row": r,
            "s": s,
            "e": e,
            "x_s": x_s,
            "x_e": x_e,
            "x_mid": x_mid,
            "span_w": span_w,
            "func_text": func_text,
            "lines": lines,
            "is_looped": is_looped,
            "sym_key": sym_key,
            "sym_img": sym_img,
            "has_symbol": has_symbol,
        }

        if has_symbol and symbol_placement == "replace":
            eff_scale, dx, dy, func_dy = _get_entry_symbol_adjustment(
                symbol_adjustments, sheet_id, row_id, s, e, symbol_scale
            )
            if sym_img is not None:
                aspect = sym_img.width / max(1, sym_img.height)
                max_h = (pin_h + 4.0) * eff_scale
                max_w = span_w * eff_scale
                sym_w = min(max_w, max_h * aspect)
                sym_h = sym_w / max(0.05, aspect)
                if sym_h > max_h:
                    sym_h = max_h
                    sym_w = sym_h * aspect
            else:
                sym_w = span_w * eff_scale
                sym_h = pin_h * eff_scale
            sym_cx = x_mid + dx
            sym_bottom = (pin_h - sym_h) / 2.0 + dy
            lbl_base = max(pin_top + 4.5 + dy, sym_bottom + sym_h + 3.5) + func_dy
            top_ink = sym_bottom + sym_h
            if lines:
                line_step = 8.2 if not is_dxf else 7.6
                top_ink = max(top_ink, lbl_base + (len(lines) - 1) * line_step + 5.2)
            max_lw = max((_measure_pdf_text_width_pt(ln, 6.8) for ln in lines), default=0.0)
            half_w = max(sym_w / 2.0, max_lw / 2.0) + 1.5
            top_boxes.append((sym_cx - half_w, sym_cx + half_w, top_ink))
            bot_edge = sym_bottom
            if show_symbol_pin_nums:
                tag_y = min(-5.2, sym_bottom - 5.2)
                bot_edge = min(bot_edge, tag_y - 1.5)
            bot_boxes.append((sym_cx - sym_w / 2.0 - 1.5, sym_cx + sym_w / 2.0 + 1.5, bot_edge))
            ent.update({
                "mode": "sym_replace",
                "sym_w": sym_w,
                "sym_h": sym_h,
                "sym_cx": sym_cx,
                "sym_bottom": sym_bottom,
                "lbl_base": lbl_base,
                "dx": dx,
                "dy": dy,
                "func_dy": func_dy,
            })

        elif has_symbol and symbol_placement == "above":
            eff_scale, dx, dy, func_dy = _get_entry_symbol_adjustment(
                symbol_adjustments, sheet_id, row_id, s, e, symbol_scale
            )
            if sym_img is not None:
                aspect = sym_img.width / max(1, sym_img.height)
                max_h = 15.0 * eff_scale
                max_w = span_w * eff_scale
                sym_w = min(max_w, max_h * aspect)
                sym_h = sym_w / max(0.05, aspect)
                if sym_h > max_h:
                    sym_h = max_h
                    sym_w = sym_h * aspect
            else:
                sym_w = span_w * eff_scale
                sym_h = 14.5 * eff_scale
            sym_cx = x_mid + dx
            sym_y = pin_top + (4.5 if not is_dxf else 5.5) + dy
            if e > s:
                lbl_base = sym_y + sym_h + (3.0 if not is_dxf else 5.0) + func_dy
                line_step = 8.2 if not is_dxf else 7.6
                top_ink = sym_y + sym_h
                if lines:
                    top_ink = max(top_ink, lbl_base + (len(lines) - 1) * line_step + 5.2)
                max_lw = max((_measure_pdf_text_width_pt(ln, 6.8) for ln in lines), default=0.0)
                half_w = max(sym_w / 2.0, max_lw / 2.0) + 1.5
                top_boxes.append((sym_cx - half_w, sym_cx + half_w, top_ink))
            else:
                v_txt = func_text.replace("\n", " ")
                lbl_base = sym_y + sym_h + (3.0 if not is_dxf else 4.5) + func_dy
                v_w = _measure_pdf_text_width_pt(v_txt, 6.8) if v_txt else 0.0
                top_ink = max(sym_y + sym_h, lbl_base + v_w)
                top_boxes.append((min(x_s - 3.5, sym_cx - sym_w / 2.0 - 1.5), max(x_s + 4.5, sym_cx + sym_w / 2.0 + 1.5), top_ink))
            bot_boxes.append((x_s - 3.0, x_e + 3.0, -2.6))
            ent.update({
                "mode": "sym_above",
                "sym_w": sym_w,
                "sym_h": sym_h,
                "sym_cx": sym_cx,
                "sym_y": sym_y,
                "lbl_base": lbl_base,
                "dx": dx,
                "dy": dy,
                "func_dy": func_dy,
            })

        else:
            pad_x = min(3.8, pin_pitch * 0.16)
            if is_split_link and "||" in func_text:
                top_fn_raw, bot_fn_raw = [p.strip() for p in func_text.split("||", 1)]
            else:
                top_fn_raw, bot_fn_raw = func_text, ""
            top_lines = [ln.strip() for ln in top_fn_raw.split("\n") if ln.strip()]
            bot_lines = [ln.strip() for ln in bot_fn_raw.split("\n") if ln.strip()]
            if e > s:
                no_bracket = is_builtin_pins or (not top_lines)
                bx1, bx2 = x_s - pad_x, x_e + pad_x
                br_y = pin_top + (7.5 if group_style == "horizontal_bar" else 8.6)
                if no_bracket:
                    lbl_base = pin_top + (6.0 if not is_dxf else 7.5)
                    line_step = 8.0 if not is_dxf else 7.6
                    top_ink = (lbl_base + (len(top_lines) - 1) * line_step + 5.2) if top_lines else (pin_top + 2.6)
                else:
                    lbl_base = br_y + (3.2 if not is_dxf else 5.4)
                    line_step = 8.0 if not is_dxf else 7.6
                    top_ink = (lbl_base + (len(top_lines) - 1) * line_step + 5.2) if top_lines else br_y
                max_lw = max((_measure_pdf_text_width_pt(ln, 6.8) for ln in top_lines), default=0.0)
                top_boxes.append((min(bx1, x_mid - max_lw / 2.0) - 1.0, max(bx2, x_mid + max_lw / 2.0) + 1.0, top_ink))
                bot_br_y = -(7.5 if group_style == "horizontal_bar" else 8.6)
                bot_lbl_top = bot_br_y - (8.4 if not is_dxf else 7.2)
                bot_step = 8.0 if not is_dxf else 7.6
                if bot_lines:
                    bot_lw = max((_measure_pdf_text_width_pt(ln, 6.6) for ln in bot_lines), default=0.0)
                    bot_ink = bot_lbl_top - (len(bot_lines) - 1) * bot_step - 2.0
                    bot_boxes.append((min(bx1, x_mid - bot_lw / 2.0) - 1.0, max(bx2, x_mid + bot_lw / 2.0) + 1.0, bot_ink))
                else:
                    bot_boxes.append((x_s - 3.0, x_e + 3.0, -2.6))
                ent.update({
                    "mode": "pin_group",
                    "lines": top_lines,
                    "bot_lines": bot_lines,
                    "bx1": bx1,
                    "bx2": bx2,
                    "br_y": br_y,
                    "lbl_base": lbl_base,
                    "bot_br_y": bot_br_y,
                    "bot_lbl_top": bot_lbl_top,
                    "bot_step": bot_step,
                    "no_bracket": no_bracket,
                    "is_split_link": is_split_link,
                })
            else:
                v_txt = top_fn_raw.replace("\n", " ")
                lbl_base = pin_top + (6.5 if not is_dxf else 8.5)
                v_w = _measure_pdf_text_width_pt(v_txt, 6.8) if v_txt else 0.0
                top_ink = max(pin_top + 2.6, lbl_base + v_w)
                top_boxes.append((x_s - 3.2, x_s + 4.8, top_ink))
                b_txt = bot_fn_raw.replace("\n", " ")
                b_w = _measure_pdf_text_width_pt(b_txt, 6.6) if b_txt else 0.0
                bot_edge = -max(2.6, (6.5 if not is_dxf else 7.5) + b_w + (2.0 if b_txt else 0.0))
                bot_boxes.append((x_s - 3.2, x_s + 4.8, bot_edge))
                ent.update({
                    "mode": "pin_single",
                    "lbl_base": lbl_base,
                    "top_fn": top_fn_raw,
                    "bot_fn": bot_fn_raw,
                    "is_split_link": is_split_link,
                })

        entries.append(ent)

    if not entries:
        return {
            "entries": [],
            "active_pins": set(),
            "replaced_pins": set(),
            "group_headers": [],
            "top_cables": [],
            "cable_details": [],
            "top_boxes": [],
            "bot_boxes": [],
        }

    # Place GroupHeaders cleanly above ONLY the elements they horizontally overlap
    gh_items = []
    for gh_text, gs, ge in compute_contiguous_spans(sorted_df, "GroupHeader"):
        x_mid = (pin_x(gs) + pin_x(ge)) / 2.0
        lines = [ln.strip() for ln in gh_text.split("\n") if ln.strip()]
        if not lines:
            continue
        max_lw = max((_measure_pdf_text_width_pt(ln, 6.8) for ln in lines), default=0.0)
        col_l = min(pin_x(gs) - 3.5, x_mid - max_lw / 2.0) - 1.5
        col_r = max(pin_x(ge) + 3.5, x_mid + max_lw / 2.0) + 1.5
        local_max = max(
            (ty for bl, br, ty in top_boxes if _intervals_overlap(col_l, col_r, bl, br, pad=1.5)),
            default=pin_top + 2.6,
        )
        gh_pad = min(4.0, pin_pitch * 0.16)
        gh_x1 = pin_x(gs) - gh_pad
        gh_x2 = pin_x(ge) + gh_pad
        if group_style == "horizontal_bar":
            gh_br_y = max(pin_top + (18.0 if not is_dxf else 20.0), local_max + 4.5)
            gh_tick_bot = gh_br_y
        else:
            gh_tick_bot = max(pin_top + (14.5 if not is_dxf else 16.5), local_max + 3.5)
            gh_br_y = gh_tick_bot + 3.4
        gh_base_y = gh_br_y + (3.4 if not is_dxf else 5.2)
        line_step = 8.2 if not is_dxf else 8.0
        gh_top_ink = gh_base_y + (len(lines) - 1) * line_step + 5.2
        top_boxes.append((min(col_l, gh_x1 - 1.5), max(col_r, gh_x2 + 1.5), gh_top_ink))
        gh_items.append({
            "gs": gs,
            "ge": ge,
            "x1": gh_x1,
            "x2": gh_x2,
            "tick_bot": gh_tick_bot,
            "br_y": gh_br_y,
            "x_mid": x_mid,
            "lines": lines,
            "base_y": gh_base_y,
            "line_step": line_step,
        })

    canvas_left_bound = MARGIN + ALT_COL_W + 6.0
    canvas_right_bound = PAGE_WIDTH - MARGIN - 6.0

    # Place TopCable brackets & labels cleanly above ONLY the elements they horizontally overlap
    tc_items = []
    pad_top = min(4.2, pin_pitch * 0.18)
    tc_spans = compute_contiguous_spans(sorted_df, "TopCable")
    for idx_t, (tc_text, ts, te) in enumerate(tc_spans):
        x1, x2 = pin_x(ts) - pad_top, pin_x(te) + pad_top
        base_lines = [ln.strip() for ln in tc_text.split("\n") if ln.strip()]
        if not base_lines:
            continue
        cont_tc = (cable_continuity_map or {}).get((row_idx, "TopCable", int(ts), int(te)))
        lb = canvas_left_bound if idx_t == 0 else max(canvas_left_bound, pin_x(tc_spans[idx_t - 1][2]) + pad_top + 4.0)
        rb = canvas_right_bound if idx_t == len(tc_spans) - 1 else min(canvas_right_bound, pin_x(tc_spans[idx_t + 1][1]) - pad_top - 4.0)
        lines, text_x = _layout_cable_label_lines(base_lines, cont_tc, x1, x2, lb, rb, font_size=6.8)
        max_lw = max((_measure_pdf_text_width_pt(ln, 6.8) for ln in lines), default=0.0)
        extra_l = 14.0 if (cont_tc and cont_tc.get("has_prev")) else 0.0
        extra_r = 14.0 if (cont_tc and cont_tc.get("has_next")) else 0.0
        col_l = min(x1 - extra_l, text_x - max_lw / 2.0) - 2.0
        col_r = max(x2 + extra_r, text_x + max_lw / 2.0) + 2.0
        local_max = max(
            (ty for bl, br, ty in top_boxes if _intervals_overlap(col_l, col_r, bl, br, pad=2.0)),
            default=pin_top + 2.6,
        )
        if group_style == "horizontal_bar":
            top_base_y = local_max + 5.5
            tick_bot = top_base_y
        else:
            tick_bot = local_max + 4.2
            top_base_y = tick_bot + 3.4
        txt_base_y = top_base_y + (3.6 if not is_dxf else 5.4)
        line_step = 8.2 if not is_dxf else 8.0
        tc_top_ink = txt_base_y + (len(lines) - 1) * line_step + 5.2
        top_boxes.append((col_l, col_r, tc_top_ink))
        tc_items.append({
            "x1": x1,
            "x2": x2,
            "x_mid": text_x,
            "lines": lines,
            "tick_bot": tick_bot,
            "base_y": top_base_y,
            "txt_base_y": txt_base_y,
            "line_step": line_step,
            "continuity": cont_tc,
        })

    # Place bottom CableDetail brackets & labels cleanly below overlapping pins / symbols
    cd_items = []
    pad_cx = min(4.2, pin_pitch * 0.18)
    cd_spans = compute_contiguous_spans(sorted_df, "CableDetail")
    for idx_c, (cd_text, cs, ce) in enumerate(cd_spans):
        x1, x2 = pin_x(cs) - pad_cx, pin_x(ce) + pad_cx
        base_lines = [ln.strip() for ln in cd_text.split("\n") if ln.strip()]
        if not base_lines:
            continue
        cont_cd = (cable_continuity_map or {}).get((row_idx, "CableDetail", int(cs), int(ce)))
        lb = canvas_left_bound if idx_c == 0 else max(canvas_left_bound, pin_x(cd_spans[idx_c - 1][2]) + pad_cx + 4.0)
        rb = canvas_right_bound if idx_c == len(cd_spans) - 1 else min(canvas_right_bound, pin_x(cd_spans[idx_c + 1][1]) - pad_cx - 4.0)
        lines, text_x = _layout_cable_label_lines(base_lines, cont_cd, x1, x2, lb, rb, font_size=7.2)
        max_lw = max((_measure_pdf_text_width_pt(ln, 7.2) for ln in lines), default=0.0)
        extra_l = 14.0 if (cont_cd and cont_cd.get("has_prev")) else 0.0
        extra_r = 14.0 if (cont_cd and cont_cd.get("has_next")) else 0.0
        col_l = min(x1 - extra_l, text_x - max_lw / 2.0) - 2.0
        col_r = max(x2 + extra_r, text_x + max_lw / 2.0) + 2.0
        local_min = min(
            (by for bl, br, by in bot_boxes if _intervals_overlap(col_l, col_r, bl, br, pad=2.0)),
            default=-2.6,
        )
        if group_style == "horizontal_bar":
            bus_y = local_min - 7.5
            tick_top = bus_y
        else:
            tick_top = local_min - 4.8
            bus_y = tick_top - 3.0
        txt_top_base = bus_y - (8.8 if not is_dxf else 7.6)
        line_step = 8.4 if not is_dxf else 8.0
        lowest_base = txt_top_base - (len(lines) - 1) * line_step
        cd_bot_ink = lowest_base - 1.9
        bot_boxes.append((col_l, col_r, cd_bot_ink))
        cd_items.append({
            "x1": x1,
            "x2": x2,
            "x_mid": text_x,
            "lines": lines,
            "tick_top": tick_top,
            "bus_y": bus_y,
            "txt_top_base": txt_top_base,
            "line_step": line_step,
            "continuity": cont_cd,
        })

    return {
        "entries": entries,
        "active_pins": active_pins,
        "replaced_pins": replaced_pins,
        "group_headers": gh_items,
        "top_cables": tc_items,
        "cable_details": cd_items,
        "top_boxes": top_boxes,
        "bot_boxes": bot_boxes,
    }


def _compute_pairwise_row_pitch_pt(
    prev_layout: Dict,
    next_layout: Optional[Dict],
    min_air_gap: float = 9.0,
    min_pitch: float = 72.0,
) -> float:
    """Compute exact minimum center-to-center pitch between two adjacent rows via X-interval collision."""
    if next_layout is None:
        return min_pitch
    req = min_pitch
    prev_bots = prev_layout.get("bot_boxes") or []
    next_tops = next_layout.get("top_boxes") or []
    for bl, br, by in prev_bots:
        for tl, tr, ty in next_tops:
            if _intervals_overlap(bl, br, tl, tr, pad=3.0):
                needed = (-by) + ty + min_air_gap
                if needed > req:
                    req = needed
    return req


def _layout_max_top_pt(layout: Dict) -> float:
    return max((ty for _, _, ty in (layout.get("top_boxes") or [])), default=48.0)


def _layout_max_bot_pt(layout: Dict) -> float:
    return max((-by for _, _, by in (layout.get("bot_boxes") or [])), default=20.0)


def draw_ctr_row(
    c: canvas.Canvas,
    row_id: str,
    group_df: pd.DataFrame,
    row_y: float,
    strip_x: float,
    pin_pitch: float,
    symbol_library: Dict[str, Image.Image],
    symbol_placement: str = "replace",
    group_style: str = "detached_bracket",
    auto_match_keys: Optional[List[str]] = None,
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_id: int = 0,
    precomputed_layout: Optional[Dict] = None,
):
    """Draw one horizontal CTR row using the unified skyline layout engine (zero overlaps)."""
    pin_h = 24.0
    if not _is_blank_row_id(row_id):
        c.setFillColor(colors.black)
        c.setFont("Times-Bold", 11.5)
        c.drawCentredString(strip_x - 38, row_y + pin_h / 2 - 4, str(row_id))

    layout = precomputed_layout if precomputed_layout is not None else _compute_ctr_row_layout(
        row_id=row_id,
        group_df=group_df,
        strip_x=strip_x,
        pin_pitch=pin_pitch,
        symbol_library=symbol_library,
        symbol_placement=symbol_placement,
        group_style=group_style,
        auto_match_keys=auto_match_keys,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_id=sheet_id,
        is_dxf=False,
    )
    if not layout["entries"]:
        return

    def pin_x(n: int) -> float:
        return strip_x + (n - 1) * pin_pitch

    split_pin_nums = {
        p for ent in layout["entries"] if ent.get("is_split_link") for p in range(ent["s"], ent["e"] + 1)
    }
    for n in sorted(layout["active_pins"]):
        if n not in layout["replaced_pins"]:
            if n in split_pin_nums:
                draw_split_link_pin(c, pin_x(n), row_y, n, pin_h=pin_h)
            else:
                draw_ara_pin(c, pin_x(n), row_y, n, pin_h=pin_h)

    for ent in layout["entries"]:
        mode = ent["mode"]
        s, e = ent["s"], ent["e"]
        x_s, x_e, x_mid = ent["x_s"], ent["x_e"], ent["x_mid"]
        lines = ent["lines"]

        if mode == "sym_replace":
            img_reader = ImageReader(ent["sym_img"])
            sym_w, sym_h = ent["sym_w"], ent["sym_h"]
            sym_cx = ent["sym_cx"]
            sym_bottom = row_y + ent["sym_bottom"]
            c.drawImage(
                img_reader,
                sym_cx - sym_w / 2.0,
                sym_bottom,
                width=sym_w,
                height=sym_h,
                mask="auto",
            )
            c.setFillColor(colors.black)
            if show_symbol_pin_nums:
                c.setFont("Helvetica-Bold", 5.8)
                term_tag = f"{s:02d}" if s == e else f"{s:02d}–{e:02d}"
                tag_y = min(row_y - 5.2, sym_bottom - 5.2)
                c.drawCentredString(sym_cx, tag_y, term_tag)
            c.setFont("Helvetica", 6.8)
            label_base_y = row_y + ent["lbl_base"]
            for idx_l, ln in enumerate(reversed(lines)):
                c.drawCentredString(sym_cx, label_base_y + idx_l * 8.2, ln)

        elif mode == "sym_above":
            img_reader = ImageReader(ent["sym_img"])
            sym_w, sym_h = ent["sym_w"], ent["sym_h"]
            sym_cx = ent["sym_cx"]
            sym_y = row_y + ent["sym_y"]
            c.drawImage(
                img_reader,
                sym_cx - sym_w / 2.0,
                sym_y,
                width=sym_w,
                height=sym_h,
                mask="auto",
            )
            if ent["is_looped"] and e > s:
                c.setStrokeColor(colors.black)
                c.setLineWidth(1.35)
                c.line(x_s + 2.4, row_y + 0.5, x_e - 2.4, row_y + 0.5)
            c.setFillColor(colors.black)
            if e > s:
                c.setFont("Helvetica", 6.8)
                for idx_l, ln in enumerate(reversed(lines)):
                    c.drawCentredString(sym_cx, row_y + ent["lbl_base"] + idx_l * 8.2, ln)
            else:
                c.saveState()
                c.translate(x_s + 2.4 + ent["dx"], row_y + ent["lbl_base"])
                c.rotate(90)
                c.setFont("Helvetica", 6.8)
                c.drawString(0, 0, ent["func_text"].replace("\n", " "))
                c.restoreState()

        elif mode == "pin_group":
            bx1, bx2 = ent["bx1"], ent["bx2"]
            br_y = row_y + ent["br_y"]
            c.setStrokeColor(colors.black)
            if not ent.get("no_bracket", False):
                c.setLineWidth(0.70)
                if group_style == "horizontal_bar":
                    c.line(bx1, br_y, bx2, br_y)
                else:
                    tick_bottom = row_y + pin_h + 5.8
                    c.line(bx1, tick_bottom, bx1, br_y)
                    c.line(bx1, br_y, bx2, br_y)
                    c.line(bx2, br_y, bx2, tick_bottom)
            if ent["is_looped"]:
                c.setLineWidth(1.35)
                c.line(x_s + 2.4, row_y + 0.5, x_e - 2.4, row_y + 0.5)
            c.setFillColor(colors.black)
            c.setFont("Helvetica", 6.8)
            for idx_l, ln in enumerate(reversed(lines)):
                c.drawCentredString(x_mid, row_y + ent["lbl_base"] + idx_l * 8.0, ln)
            bot_lines = ent.get("bot_lines") or []
            if bot_lines:
                b_br_y = row_y + ent["bot_br_y"]
                c.setStrokeColor(colors.black)
                c.setLineWidth(0.70)
                if group_style == "horizontal_bar":
                    c.line(bx1, b_br_y, bx2, b_br_y)
                else:
                    tick_top_b = row_y - 5.2
                    c.line(bx1, tick_top_b, bx1, b_br_y)
                    c.line(bx1, b_br_y, bx2, b_br_y)
                    c.line(bx2, b_br_y, bx2, tick_top_b)
                c.setFillColor(colors.black)
                c.setFont("Helvetica", 6.6)
                for idx_b, bln in enumerate(bot_lines):
                    c.drawCentredString(x_mid, row_y + ent["bot_lbl_top"] - idx_b * ent["bot_step"], bln)

        else:  # pin_single
            t_lbl = ent.get("top_fn", ent["func_text"]).replace("\n", " ").strip()
            b_lbl = ent.get("bot_fn", "").replace("\n", " ").strip()
            if t_lbl:
                c.saveState()
                c.translate(x_s + 2.4, row_y + ent["lbl_base"])
                c.rotate(90)
                c.setFillColor(colors.black)
                c.setFont("Helvetica", 6.8)
                c.drawString(0, 0, t_lbl)
                c.restoreState()
            if b_lbl:
                c.saveState()
                c.translate(x_s + 2.4, row_y - 6.5)
                c.rotate(90)
                c.setFillColor(colors.black)
                c.setFont("Helvetica", 6.6)
                c.drawRightString(0, 0, b_lbl)
                c.restoreState()

    c.setStrokeColor(colors.black)
    c.setFillColor(colors.black)
    c.setFont("Helvetica", 6.8)
    for gh in layout["group_headers"]:
        gx1, gx2 = gh["x1"], gh["x2"]
        gbr_y = row_y + gh["br_y"]
        c.setLineWidth(0.70)
        if group_style == "horizontal_bar":
            c.line(gx1, gbr_y, gx2, gbr_y)
        else:
            gtick_bot = row_y + gh["tick_bot"]
            c.line(gx1, gtick_bot, gx1, gbr_y)
            c.line(gx1, gbr_y, gx2, gbr_y)
            c.line(gx2, gbr_y, gx2, gtick_bot)
        for idx_l, ln in enumerate(reversed(gh["lines"])):
            c.drawCentredString(gh["x_mid"], row_y + gh["base_y"] + idx_l * gh["line_step"], ln)

    for tc in layout["top_cables"]:
        x1, x2 = tc["x1"], tc["x2"]
        top_base_y = row_y + tc["base_y"]
        cont_tc = tc.get("continuity")
        c.setStrokeColor(colors.black)
        c.setLineWidth(0.75)
        if group_style == "horizontal_bar":
            c.line(x1, top_base_y, x2, top_base_y)
        else:
            tick_bot = row_y + tc["tick_bot"]
            if not (cont_tc and cont_tc.get("has_prev")):
                c.line(x1, tick_bot, x1, top_base_y)
            c.line(x1, top_base_y, x2, top_base_y)
            if not (cont_tc and cont_tc.get("has_next")):
                c.line(x2, top_base_y, x2, tick_bot)
        if cont_tc:
            if cont_tc.get("has_prev"):
                _draw_cable_continuity_marker_pdf(c, x1, top_base_y, "left", int(cont_tc.get("star_count", 1)))
            if cont_tc.get("has_next"):
                _draw_cable_continuity_marker_pdf(c, x2, top_base_y, "right", int(cont_tc.get("star_count", 1)))
        c.setFillColor(colors.black)
        c.setFont("Helvetica", 6.8)
        for idx_l, ln in enumerate(reversed(tc["lines"])):
            c.drawCentredString(tc["x_mid"], row_y + tc["txt_base_y"] + idx_l * tc["line_step"], ln)

    for cd in layout["cable_details"]:
        x1, x2 = cd["x1"], cd["x2"]
        bus_y = row_y + cd["bus_y"]
        cont_cd = cd.get("continuity")
        c.setStrokeColor(colors.black)
        c.setLineWidth(0.75)
        if group_style == "horizontal_bar":
            c.line(x1, bus_y, x2, bus_y)
        else:
            tick_top = row_y + cd["tick_top"]
            if not (cont_cd and cont_cd.get("has_prev")):
                c.line(x1, tick_top, x1, bus_y)
            c.line(x1, bus_y, x2, bus_y)
            if not (cont_cd and cont_cd.get("has_next")):
                c.line(x2, bus_y, x2, tick_top)
        if cont_cd:
            if cont_cd.get("has_prev"):
                _draw_cable_continuity_marker_pdf(c, x1, bus_y, "left", int(cont_cd.get("star_count", 1)))
            if cont_cd.get("has_next"):
                _draw_cable_continuity_marker_pdf(c, x2, bus_y, "right", int(cont_cd.get("star_count", 1)))
        c.setFillColor(colors.black)
        c.setFont("Helvetica", 7.2)
        for idx_l, ln in enumerate(cd["lines"]):
            c.drawCentredString(cd["x_mid"], row_y + cd["txt_top_base"] - idx_l * cd["line_step"], ln)


def generate_ctr_pdf(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    symbol_library: Dict[str, Image.Image],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    group_style: str = "detached_bracket",
    auto_match_keys: Optional[List[str]] = None,
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_ids: Optional[List[int]] = None,
    vc_stamps: Optional[List[Optional[Dict]]] = None,
    cable_continuity_mode: str = "star_ref",
    add_dsc_fields: bool = False,
) -> bytes:
    """Render one or more CTR sheets into an A3 Landscape PDF with exact X-span dynamic row spacing."""
    buffer = io.BytesIO()
    page_signed_slots: List[set] = []
    c = canvas.Canvas(buffer, pagesize=landscape(A3))
    if vc_stamps:
        tags = [str(stmp.get("verify_tag", "")) for stmp in vc_stamps if stmp and stmp.get("verify_tag")]
        if tags:
            c.setTitle(f"CTR Studio A3 Drawings ({len(sheets)} sheet(s))")
            c.setSubject(tags[0])
            c.setKeywords(" ; ".join(tags))

    draw_left = MARGIN + ALT_COL_W
    strip_x = draw_left + 72.0
    right_limit = PAGE_WIDTH - MARGIN - 22.0
    page_top_limit = PAGE_HEIGHT - MARGIN - 16.0
    footer_top_limit = MARGIN + FOOTER_H + 16.0
    blank_row_pitch = 78.0

    for sheet_idx, (meta, raw_df) in enumerate(sheets):
        if sheet_idx > 0:
            c.showPage()

        df = sanitize_for_render(raw_df)
        meta_pins = int(meta.get("PINS_PER_ROW", 36) or 36)
        max_entered_pin = int(df["End"].max()) if (not df.empty and df["End"].notna().any()) else meta_pins
        grid_cols = max(meta_pins, max_entered_pin)
        pin_pitch = min(26.8, (right_limit - strip_x) / max(1, grid_cols - 1))
        cur_sheet_id = sheet_ids[sheet_idx] if (sheet_ids and sheet_idx < len(sheet_ids)) else sheet_idx
        cur_vc_stamp = vc_stamps[sheet_idx] if (vc_stamps and sheet_idx < len(vc_stamps)) else None

        cur_signed_slots = {
            k for k, v in ((cur_vc_stamp or {}).get("signatures") or {}).items()
            if isinstance(v, dict) and v and (str(v.get("mode", "")).lower() != "hard_copy" or bool(v.get("sig_b64")))
        }
        draw_mrdl_frame(c, meta, alterations=alterations, vc_stamp=cur_vc_stamp)
        page_signed_slots.append(set(cur_signed_slots))

        row_groups = list(df.groupby("RowID", sort=False))
        cont_map = _compute_sheet_cable_continuity(row_groups, continuity_mode=cable_continuity_mode)
        row_layouts = [
            None if (_is_blank_row_id(str(rid)) and (gdf["Start"] <= 0).all())
            else _compute_ctr_row_layout(
                row_id=str(rid),
                group_df=gdf,
                strip_x=strip_x,
                pin_pitch=pin_pitch,
                symbol_library=symbol_library,
                symbol_placement=symbol_placement,
                group_style=group_style,
                auto_match_keys=auto_match_keys,
                symbol_scale=symbol_scale,
                show_symbol_pin_nums=show_symbol_pin_nums,
                symbol_adjustments=symbol_adjustments,
                sheet_id=cur_sheet_id,
                is_dxf=False,
                row_idx=r_i,
                cable_continuity_map=cont_map,
            )
            for r_i, (rid, gdf) in enumerate(row_groups)
        ]

        current_y = None
        for r_i, (row_id, group_df) in enumerate(row_groups):
            cur_layout = row_layouts[r_i]
            if cur_layout is None:
                for _ in range(len(group_df)):
                    if current_y is None:
                        current_y = PAGE_HEIGHT - MARGIN - 112.0 - blank_row_pitch
                    else:
                        current_y -= blank_row_pitch
                    if current_y < footer_top_limit + 22.0:
                        c.showPage()
                        draw_mrdl_frame(c, meta, alterations=alterations, vc_stamp=cur_vc_stamp)
                        page_signed_slots.append(set(cur_signed_slots))
                        current_y = None
                continue

            if not cur_layout["entries"]:
                continue

            if current_y is None:
                first_top = _layout_max_top_pt(cur_layout)
                current_y = min(PAGE_HEIGHT - MARGIN - 112.0, page_top_limit - first_top)
            else:
                prev_layout = row_layouts[r_i - 1]
                if prev_layout is None:
                    current_y -= blank_row_pitch
                else:
                    current_y -= _compute_pairwise_row_pitch_pt(prev_layout, cur_layout, min_air_gap=9.0, min_pitch=72.0)

            cur_bot_need = _layout_max_bot_pt(cur_layout)
            if current_y - cur_bot_need < footer_top_limit:
                c.showPage()
                draw_mrdl_frame(c, meta, alterations=alterations, vc_stamp=cur_vc_stamp)
                page_signed_slots.append(set(cur_signed_slots))
                first_top = _layout_max_top_pt(cur_layout)
                current_y = min(PAGE_HEIGHT - MARGIN - 112.0, page_top_limit - first_top)

            draw_ctr_row(
                c=c,
                row_id=str(row_id),
                group_df=group_df,
                row_y=current_y,
                strip_x=strip_x,
                pin_pitch=pin_pitch,
                symbol_library=symbol_library,
                symbol_placement=symbol_placement,
                group_style=group_style,
                auto_match_keys=auto_match_keys,
                symbol_scale=symbol_scale,
                show_symbol_pin_nums=show_symbol_pin_nums,
                symbol_adjustments=symbol_adjustments,
                sheet_id=cur_sheet_id,
                precomputed_layout=cur_layout,
            )

    c.save()
    pdf_out = buffer.getvalue()
    if add_dsc_fields:
        pdf_out = _embed_dsc_signature_fields(pdf_out, page_signed_slots=page_signed_slots)
    return pdf_out


def render_pdf_preview_images(pdf_bytes: bytes, scale: float = 1.35) -> List[Image.Image]:
    """Render each page of an in-memory PDF byte stream to a PIL Image for live preview."""
    if not HAS_PYPDFIUM2 or not pdf_bytes:
        return []

    images: List[Image.Image] = []
    pdf_doc = pdfium.PdfDocument(pdf_bytes)
    try:
        for page_idx in range(len(pdf_doc)):
            page = pdf_doc[page_idx]
            bitmap = page.render(scale=scale)
            try:
                images.append(bitmap.to_pil().copy())
            finally:
                if hasattr(bitmap, "close"):
                    bitmap.close()
                if hasattr(page, "close"):
                    page.close()
    finally:
        if hasattr(pdf_doc, "close"):
            pdf_doc.close()
    return images


def render_pdf_preview_bytes(pdf_bytes: bytes, scale: float = 1.35) -> List[bytes]:
    """Render PDF pages to compact pre-encoded WebP (or PNG fallback) bytes so st.image never re-encodes on reruns."""
    pil_imgs = render_pdf_preview_images(pdf_bytes, scale=scale)
    out: List[bytes] = []
    for im in pil_imgs:
        buf = io.BytesIO()
        try:
            im.save(buf, format="WEBP", quality=92, method=4)
        except Exception:
            buf = io.BytesIO()
            im.save(buf, format="PNG", optimize=False)
        out.append(buf.getvalue())
    return out


# ---------------------------------------------------------------------------
# AutoCAD / LibreCAD Vector Engine (.DXF + Optional .DWG via ODAFC / LibreDWG)
# ---------------------------------------------------------------------------
# Monochrome CAD palette: ACI 7 (White on dark CAD screen, Black on paper) — matches TERMINALS
CAD_MONOCHROME_ACI = 7

CAD_LAYER_COLORS: Dict[str, int] = {
    "BORDER": CAD_MONOCHROME_ACI,
    "TITLE_BLOCK": CAD_MONOCHROME_ACI,
    "ALTERATION": CAD_MONOCHROME_ACI,
    "TERMINALS": CAD_MONOCHROME_ACI,
    "PIN_NUMBERS": CAD_MONOCHROME_ACI,
    "BRACKETS": CAD_MONOCHROME_ACI,
    "LOOP_JUMPERS": CAD_MONOCHROME_ACI,
    "TEXT_FUNCTION": CAD_MONOCHROME_ACI,
    "TEXT_CABLE": CAD_MONOCHROME_ACI,
    "SYMBOLS": CAD_MONOCHROME_ACI,
}


def _estimate_cad_text_width_mm(text: str, height_mm: float, width_factor: float = 1.0) -> float:
    """Estimate rendered single-line text width in AutoCAD/DWG FastView SHX font (mm)."""
    if not text:
        return 0.0
    units = 0.0
    for ch in text:
        if ch in ".,:;!'|":
            units += 0.82
        elif ch in " ":
            units += 0.88
        elif ch in "ilI1-/()[]\"`":
            units += 0.88
        elif ch in "MW@#%&":
            units += 1.02
        elif ch.isdigit():
            units += 0.92
        elif ch.isupper():
            units += 0.94
        else:
            units += 0.88
    if len(text) >= 1:
        units = max(0.55, units - 0.22)
    return units * height_mm * width_factor


def _fit_cad_text_height_mm(
    text: str,
    nominal_h_pt: float,
    max_width_pt: Optional[float] = None,
    min_h_mm: float = 1.05,
) -> float:
    """Convert point font size to CAD mm and auto-shrink if text exceeds max_width_pt."""
    h_mm = max(min_h_mm, nominal_h_pt * PT_TO_MM * 0.76)
    if max_width_pt is not None and max_width_pt > 0 and text:
        max_w_mm = max_width_pt * PT_TO_MM
        est_w_mm = _estimate_cad_text_width_mm(text, h_mm)
        if est_w_mm > max_w_mm and est_w_mm > 0:
            h_mm = max(min_h_mm, h_mm * (max_w_mm / est_w_mm))
    return h_mm


def _dxf_add_text(
    msp,
    text: str,
    x_pt: float,
    y_pt: float,
    h_pt: float,
    layer: str,
    align=None,
    rotation: float = 0.0,
    x_off_mm: float = 0.0,
    max_width_pt: Optional[float] = None,
):
    """Place a single-line CAD TEXT entity in A3 millimeters with optional width auto-fit."""
    clean = str(text or "").strip()
    if not clean:
        return
    if align is None:
        align = TextEntityAlignment.LEFT
    x_mm = x_off_mm + x_pt * PT_TO_MM
    y_mm = y_pt * PT_TO_MM
    h_mm = _fit_cad_text_height_mm(clean, h_pt, max_width_pt=max_width_pt)
    ent = msp.add_text(
        clean,
        height=h_mm,
        dxfattribs={
            "layer": layer,
            "color": CAD_MONOCHROME_ACI,
            "rotation": rotation,
            "style": "CTR_FONT",
        },
    )
    ent.set_placement((x_mm, y_mm), align=align)


def _dxf_line(msp, x1_pt: float, y1_pt: float, x2_pt: float, y2_pt: float, layer: str, x_off_mm: float = 0.0):
    msp.add_line(
        (x_off_mm + x1_pt * PT_TO_MM, y1_pt * PT_TO_MM),
        (x_off_mm + x2_pt * PT_TO_MM, y2_pt * PT_TO_MM),
        dxfattribs={"layer": layer, "color": CAD_MONOCHROME_ACI},
    )


def _dxf_rect(msp, x_pt: float, y_pt: float, w_pt: float, h_pt: float, layer: str, x_off_mm: float = 0.0):
    x1 = x_off_mm + x_pt * PT_TO_MM
    y1 = y_pt * PT_TO_MM
    x2 = x1 + w_pt * PT_TO_MM
    y2 = y1 + h_pt * PT_TO_MM
    msp.add_lwpolyline(
        [(x1, y1), (x2, y1), (x2, y2), (x1, y2)],
        close=True,
        dxfattribs={"layer": layer, "color": CAD_MONOCHROME_ACI},
    )


def _draw_mrdl_frame_dxf(
    msp,
    meta: Dict[str, str],
    alterations: Optional[List[Dict[str, str]]] = None,
    x_off_mm: float = 0.0,
    vc_stamp: Optional[Dict] = None,
):
    alterations = alterations or []
    inner_x = MARGIN
    inner_y = MARGIN
    inner_w = PAGE_WIDTH - 2 * MARGIN
    inner_h = PAGE_HEIGHT - 2 * MARGIN
    footer_top = inner_y + FOOTER_H
    draw_left = inner_x + ALT_COL_W

    _dxf_rect(msp, inner_x, inner_y, inner_w, inner_h, "BORDER", x_off_mm)

    _dxf_line(msp, draw_left, footer_top, draw_left, PAGE_HEIGHT - MARGIN, "ALTERATION", x_off_mm)
    _dxf_add_text(
        msp, "ALTERATION", inner_x + ALT_COL_W / 2, PAGE_HEIGHT - MARGIN - 22,
        8.0, "ALTERATION", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
        max_width_pt=ALT_COL_W - 10.0,
    )

    has_vc_box_dxf = bool(vc_stamp and vc_stamp.get("show_stamp", True))
    alt_floor_dxf = footer_top + (54.0 if has_vc_box_dxf else 14.0)
    alt_max_w = ALT_COL_W - 8.0
    alt_y = PAGE_HEIGHT - MARGIN - 44
    skipped_dxf, vis_blocks_dxf = _prepare_alteration_blocks(alterations, alt_y, alt_floor_dxf, max_chars=18)
    if skipped_dxf > 0:
        _dxf_add_text(
            msp, f"... {skipped_dxf} earlier rev(s)", inner_x + ALT_COL_W / 2.0, alt_y + 2, 5.2, "ALTERATION",
            TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=alt_max_w,
        )
        alt_y -= 11.0
    for blk in vis_blocks_dxf:
        if alt_y < alt_floor_dxf:
            break
        if blk["header"]:
            _dxf_add_text(
                msp, blk["header"], inner_x + 4, alt_y, 6.2, "ALTERATION",
                TextEntityAlignment.LEFT, 0.0, x_off_mm, max_width_pt=alt_max_w,
            )
            alt_y -= 9.0
        for ln in blk["lines"]:
            if alt_y > alt_floor_dxf - 4:
                _dxf_add_text(
                    msp, ln, inner_x + 4, alt_y, 6.0, "ALTERATION",
                    TextEntityAlignment.LEFT, 0.0, x_off_mm, max_width_pt=alt_max_w,
                )
                alt_y -= 8.5
        if blk["sign"] and alt_y > alt_floor_dxf - 4:
            _dxf_add_text(
                msp, f"Sign: {blk['sign']}", inner_x + 4, alt_y, 5.8, "ALTERATION",
                TextEntityAlignment.LEFT, 0.0, x_off_mm, max_width_pt=alt_max_w,
            )
            alt_y -= 9.0
        _dxf_line(msp, inner_x + 3, alt_y + 3, draw_left - 3, alt_y + 3, "ALTERATION", x_off_mm)
        alt_y -= 7.0

    if vc_stamp and vc_stamp.get("show_stamp", True):
        box_top = footer_top + 48.0
        cx_alt = inner_x + ALT_COL_W / 2.0
        _dxf_line(msp, inner_x, box_top, draw_left, box_top, "ALTERATION", x_off_mm)
        _dxf_add_text(
            msp, "VERSION / HASH", cx_alt, box_top - 8.0, 5.2, "ALTERATION",
            TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=ALT_COL_W - 8.0,
        )
        _dxf_add_text(
            msp, f"{vc_stamp.get('rev', 'DRAFT')} | {vc_stamp.get('short_hash', '')}",
            cx_alt, footer_top + 26.0, 5.6, "ALTERATION",
            TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=ALT_COL_W - 8.0,
        )
        st_u = str(vc_stamp.get("status", "DRAFT")).upper()
        st_lbl = (
            f"APPROVED {str(vc_stamp.get('approved_at', ''))[:10]}".strip() if st_u == "APPROVED"
            else ("SUPERSEDED" if st_u == "SUPERSEDED"
            else ("CONTROLLED COPY" if st_u in ("PENDING_ASTE", "PENDING_APPROVAL")
            else ("RETURNED TO SSE" if st_u == "RETURNED" else "UNAPPROVED DRAFT")))
        )
        _dxf_add_text(
            msp, st_lbl, cx_alt, footer_top + 13.0, 5.0, "ALTERATION",
            TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=ALT_COL_W - 8.0,
        )

    draw_w_pt = PAGE_WIDTH - MARGIN - draw_left
    draw_center_x = draw_left + draw_w_pt / 2
    _dxf_add_text(
        msp, str(meta.get("HEADING", "")), draw_center_x, PAGE_HEIGHT - MARGIN - 25,
        13.0, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
        max_width_pt=draw_w_pt - 40.0,
    )

    # SIP / PCSTE Reference line: right-aligned with clean margin strictly inside right border
    sip_ref = str(meta.get("SIP_REF", "")).strip()
    if sip_ref:
        _dxf_add_text(
            msp, sip_ref, PAGE_WIDTH - MARGIN - 14.0, footer_top + 5.5,
            6.2, "TITLE_BLOCK", TextEntityAlignment.RIGHT, 0.0, x_off_mm,
            max_width_pt=draw_w_pt - 36.0,
        )

    _dxf_line(msp, inner_x, footer_top, PAGE_WIDTH - MARGIN, footer_top, "TITLE_BLOCK", x_off_mm)

    ratios = [0.165, 0.105, 0.050, 0.185, 0.150, 0.125, 0.140, 0.080]
    xs = [inner_x]
    for r in ratios:
        xs.append(xs[-1] + inner_w * r)
    xs[-1] = PAGE_WIDTH - MARGIN

    for x in xs[1:-1]:
        _dxf_line(msp, x, inner_y, x, footer_top, "TITLE_BLOCK", x_off_mm)

    hdr_y = footer_top - 16
    desig_y = inner_y + 15

    # Box 0: PREPARED BY
    w0 = xs[1] - xs[0]
    _dxf_line(msp, xs[0], hdr_y, xs[1], hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, "PREPARED BY", (xs[0] + xs[1]) / 2, hdr_y + 8, 7.6, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w0 - 8)
    _dxf_add_text(msp, str(meta.get("PREPARED_BY", "")), (xs[0] + xs[1]) / 2, inner_y + (FOOTER_H - 16) / 2, 8.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w0 - 10)

    # Box 1: DRAWN BY
    w1 = xs[2] - xs[1]
    _dxf_line(msp, xs[1], hdr_y, xs[2], hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, xs[1], desig_y, xs[2], desig_y, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, "DRAWN BY", (xs[1] + xs[2]) / 2, hdr_y + 8, 7.6, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w1 - 8)
    drawn_by = str(meta.get("DRAWN_BY", "")).strip()
    if drawn_by:
        _dxf_add_text(msp, drawn_by[:22], (xs[1] + xs[2]) / 2, inner_y + 7.5, 6.8, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w1 - 8)

    # Box 2: Railway / Division
    w2 = xs[3] - xs[2]
    _dxf_add_text(msp, str(meta.get("RAILWAY", "E.Co.R.")), (xs[2] + xs[3]) / 2, inner_y + FOOTER_H * 0.60, 9.5, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w2 - 6)
    _dxf_add_text(msp, str(meta.get("DIVISION", "DIV-KUR")), (xs[2] + xs[3]) / 2, inner_y + 8.5, 7.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w2 - 6)

    # Box 3: CHECKED
    w3 = xs[4] - xs[3]
    mid_chk = xs[3] + w3 * 0.44
    _dxf_line(msp, xs[3], hdr_y, xs[4], hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, xs[3], desig_y, xs[4], desig_y, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, mid_chk, inner_y, mid_chk, hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, "CHECKED", (xs[3] + xs[4]) / 2, hdr_y + 8, 7.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w3 - 8)
    _dxf_add_text(msp, str(meta.get("CHECKED_1", ""))[:18], (xs[3] + mid_chk) / 2, inner_y + 7.5, 6.4, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=(mid_chk - xs[3]) - 6)
    _dxf_add_text(msp, str(meta.get("CHECKED_2", ""))[:20], (mid_chk + xs[4]) / 2, inner_y + 7.5, 6.4, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=(xs[4] - mid_chk) - 6)

    # Box 4: APPROVED
    w4 = xs[5] - xs[4]
    _dxf_line(msp, xs[4], hdr_y, xs[5], hdr_y, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, xs[4], desig_y, xs[5], desig_y, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, "APPROVED", (xs[4] + xs[5]) / 2, hdr_y + 8, 7.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w4 - 8)
    _dxf_add_text(msp, str(meta.get("APPROVED_BY", ""))[:24], (xs[4] + xs[5]) / 2, inner_y + 7.5, 6.4, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w4 - 8)

    # Box 5: LOCATION & TITLE
    w5 = xs[6] - xs[5]
    cx5 = (xs[5] + xs[6]) / 2
    loc_line = str(meta.get("LOCATION", "")).strip()
    title_raw = str(meta.get("TITLE", "CABLE LAYOUT & TERMINATION DETAILS")).strip()
    if "&" in title_raw:
        t1, t2 = title_raw.split("&", 1)
        title_lines = [loc_line, f"{t1.strip()} &", t2.strip()]
    else:
        title_lines = [loc_line, title_raw]
    start_ty = footer_top - 19
    for idx_l, tline in enumerate(title_lines[:3]):
        _dxf_add_text(msp, tline[:28], cx5, start_ty - idx_l * 14, 7.6, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w5 - 10)

    # Box 6: STATION
    w6 = xs[7] - xs[6]
    _dxf_add_text(msp, str(meta.get("STATION", "")), (xs[6] + xs[7]) / 2, inner_y + FOOTER_H / 2, 11.0, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=w6 - 10)

    # Box 7: SH NO / DRG NO / DRG SUB
    w7 = xs[8] - xs[7]
    _dxf_line(msp, xs[7], footer_top - 14, xs[8], footer_top - 14, "TITLE_BLOCK", x_off_mm)
    _dxf_line(msp, xs[7], inner_y + 24, xs[8], inner_y + 24, "TITLE_BLOCK", x_off_mm)
    _dxf_add_text(msp, f"SH NO : {meta.get('SHEET', '')}", xs[7] + 4, footer_top - 7, 6.6, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm, max_width_pt=w7 - 8)

    drg_no = str(meta.get("DRG_NO", "")).strip()
    if len(drg_no) > 13 and "." in drg_no:
        split_at = drg_no.rfind(".", 0, 14) + 1
        _dxf_add_text(msp, drg_no[:split_at], xs[7] + 4, footer_top - 24, 7.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm, max_width_pt=w7 - 8)
        _dxf_add_text(msp, drg_no[split_at:], xs[7] + 4, footer_top - 36, 7.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm, max_width_pt=w7 - 8)
    else:
        _dxf_add_text(msp, drg_no, xs[7] + 4, footer_top - 30, 7.2, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm, max_width_pt=w7 - 8)
    _dxf_add_text(msp, str(meta.get("DRG_SUB", "OD")), xs[7] + 6, inner_y + 12, 7.6, "TITLE_BLOCK", TextEntityAlignment.MIDDLE_LEFT, 0.0, x_off_mm, max_width_pt=w7 - 12)


def _draw_ara_pin_dxf(
    msp,
    cx_pt: float,
    cy_bottom_pt: float,
    pin_num: int,
    pin_h_pt: float = 24.0,
    x_off_mm: float = 0.0,
    pin_pitch: float = 26.8,
):
    half_w = 2.6
    r_screw = 1.9
    cy_top = cy_bottom_pt + pin_h_pt

    cx_mm = x_off_mm + cx_pt * PT_TO_MM
    y_bot_mm = cy_bottom_pt * PT_TO_MM
    y_top_mm = cy_top * PT_TO_MM
    hw_mm = half_w * PT_TO_MM
    attr = {"layer": "TERMINALS", "color": CAD_MONOCHROME_ACI}

    msp.add_line((cx_mm - hw_mm, y_bot_mm), (cx_mm - hw_mm, y_top_mm), dxfattribs=attr)
    msp.add_line((cx_mm + hw_mm, y_bot_mm), (cx_mm + hw_mm, y_top_mm), dxfattribs=attr)
    msp.add_arc((cx_mm, y_top_mm), radius=hw_mm, start_angle=0, end_angle=180, dxfattribs=attr)
    msp.add_arc((cx_mm, y_bot_mm), radius=hw_mm, start_angle=180, end_angle=360, dxfattribs=attr)

    msp.add_circle((cx_mm, y_top_mm), radius=r_screw * PT_TO_MM, dxfattribs=attr)
    msp.add_circle((cx_mm, y_bot_mm), radius=r_screw * PT_TO_MM, dxfattribs=attr)
    msp.add_circle((cx_mm, y_top_mm), radius=0.65 * PT_TO_MM, dxfattribs=attr)
    msp.add_circle((cx_mm, y_bot_mm), radius=0.65 * PT_TO_MM, dxfattribs=attr)

    # Shift rotated pin number clearly left of the terminal capsule so it never touches the rail
    num_offset = min(7.6, max(5.8, pin_pitch * 0.28))
    _dxf_add_text(
        msp, f"{pin_num:02d}", cx_pt - num_offset, cy_bottom_pt + pin_h_pt / 2,
        5.4, "PIN_NUMBERS", TextEntityAlignment.MIDDLE_CENTER, 90.0, x_off_mm,
        max_width_pt=pin_h_pt - 4.0,
    )




def _draw_split_link_pin_dxf(
    msp,
    cx_pt: float,
    cy_bottom_pt: float,
    pin_num: int,
    pin_h_pt: float = 24.0,
    x_off_mm: float = 0.0,
    pin_pitch: float = 26.8,
):
    """Draw disconnected terminal link in DXF/DWG: single circular lug on top side and bottom side."""
    half_w = 2.6
    r_screw = 1.9
    cy_top = cy_bottom_pt + pin_h_pt

    cx_mm = x_off_mm + cx_pt * PT_TO_MM
    y_bot_mm = cy_bottom_pt * PT_TO_MM
    y_top_mm = cy_top * PT_TO_MM
    hw_mm = half_w * PT_TO_MM
    attr = {"layer": "TERMINALS", "color": CAD_MONOCHROME_ACI}

    # Upper & lower disconnected circular lugs (1 circle on top side, 1 circle on bottom side)
    msp.add_circle((cx_mm, y_top_mm), radius=hw_mm, dxfattribs=attr)
    msp.add_circle((cx_mm, y_bot_mm), radius=hw_mm, dxfattribs=attr)

    for y_c_mm in (y_top_mm, y_bot_mm):
        msp.add_circle((cx_mm, y_c_mm), radius=r_screw * PT_TO_MM, dxfattribs=attr)
        msp.add_circle((cx_mm, y_c_mm), radius=0.65 * PT_TO_MM, dxfattribs=attr)

    # Center terminal number directly along the link centerline (x = cx_pt) in the open gap
    _dxf_add_text(
        msp, f"{pin_num:02d}", cx_pt, cy_bottom_pt + pin_h_pt / 2,
        5.4, "PIN_NUMBERS", TextEntityAlignment.MIDDLE_CENTER, 90.0, x_off_mm,
        max_width_pt=pin_h_pt - 4.0,
    )


def _draw_symbol_vector_dxf(
    msp,
    sym_label: str,
    x_mid_pt: float,
    y_bot_pt: float,
    box_w_pt: float,
    box_h_pt: float,
    x_off_mm: float = 0.0,
):
    x0 = x_mid_pt - box_w_pt / 2
    _dxf_rect(msp, x0, y_bot_pt, box_w_pt, box_h_pt, "SYMBOLS", x_off_mm)
    _dxf_rect(msp, x0 + 1.5, y_bot_pt + 1.5, max(2.0, box_w_pt - 3.0), max(2.0, box_h_pt - 3.0), "SYMBOLS", x_off_mm)
    _dxf_add_text(
        msp, sym_label[:14], x_mid_pt, y_bot_pt + box_h_pt / 2,
        5.8, "SYMBOLS", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
        max_width_pt=max(6.0, box_w_pt - 6.0),
    )


def _draw_ctr_row_dxf(
    msp,
    row_id: str,
    group_df: pd.DataFrame,
    row_y: float,
    strip_x: float,
    pin_pitch: float,
    available_symbol_keys: List[str],
    symbol_placement: str = "replace",
    x_off_mm: float = 0.0,
    group_style: str = "detached_bracket",
    auto_match_keys: Optional[List[str]] = None,
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_id: int = 0,
    precomputed_layout: Optional[Dict] = None,
):
    pin_h = 24.0
    if not _is_blank_row_id(row_id):
        _dxf_add_text(
            msp, str(row_id), strip_x - 38, row_y + pin_h / 2,
            10.5, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm,
            max_width_pt=28.0,
        )

    layout = precomputed_layout if precomputed_layout is not None else _compute_ctr_row_layout(
        row_id=row_id,
        group_df=group_df,
        strip_x=strip_x,
        pin_pitch=pin_pitch,
        available_symbol_keys=available_symbol_keys,
        symbol_placement=symbol_placement,
        group_style=group_style,
        auto_match_keys=auto_match_keys,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_id=sheet_id,
        is_dxf=True,
    )
    if not layout["entries"]:
        return

    def pin_x(n: int) -> float:
        return strip_x + (n - 1) * pin_pitch

    split_pin_nums = {
        p for ent in layout["entries"] if ent.get("is_split_link") for p in range(ent["s"], ent["e"] + 1)
    }
    for n in sorted(layout["active_pins"]):
        if n not in layout["replaced_pins"]:
            if n in split_pin_nums:
                _draw_split_link_pin_dxf(msp, pin_x(n), row_y, n, pin_h, x_off_mm, pin_pitch=pin_pitch)
            else:
                _draw_ara_pin_dxf(msp, pin_x(n), row_y, n, pin_h, x_off_mm, pin_pitch=pin_pitch)

    for ent in layout["entries"]:
        mode = ent["mode"]
        s, e = ent["s"], ent["e"]
        x_s, x_e, x_mid = ent["x_s"], ent["x_e"], ent["x_mid"]
        slot_w = max(pin_pitch - 3.0, (e - s + 1) * pin_pitch - 4.0)
        lines = ent["lines"]

        if mode == "sym_replace":
            box_w, box_h = ent["sym_w"], ent["sym_h"]
            sym_cx = ent["sym_cx"]
            sym_bot = row_y + ent["sym_bottom"]
            _draw_symbol_vector_dxf(msp, ent["sym_key"], sym_cx, sym_bot, box_w, box_h, x_off_mm)
            if show_symbol_pin_nums:
                term_tag = f"{s:02d}" if s == e else f"{s:02d}-{e:02d}"
                tag_y = min(row_y - 5.2, sym_bot - 5.2)
                _dxf_add_text(
                    msp, term_tag, sym_cx, tag_y, 4.8, "PIN_NUMBERS",
                    TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=max(slot_w, box_w),
                )
            for idx_l, ln in enumerate(reversed(lines)):
                _dxf_add_text(
                    msp, ln, sym_cx, row_y + ent["lbl_base"] + idx_l * 7.6, 5.8, "TEXT_FUNCTION",
                    TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=max(slot_w, box_w),
                )

        elif mode == "sym_above":
            sym_cx = ent["sym_cx"]
            sym_y = row_y + ent["sym_y"]
            sym_w, sym_h = ent["sym_w"], ent["sym_h"]
            _draw_symbol_vector_dxf(msp, ent["sym_key"], sym_cx, sym_y, sym_w, sym_h, x_off_mm)
            if ent["is_looped"] and e > s:
                _dxf_line(msp, x_s + 2.4, row_y + 0.5, x_e - 2.4, row_y + 0.5, "LOOP_JUMPERS", x_off_mm)
            if e > s:
                for idx_l, ln in enumerate(reversed(lines)):
                    _dxf_add_text(
                        msp, ln, sym_cx, row_y + ent["lbl_base"] + idx_l * 7.6, 5.8, "TEXT_FUNCTION",
                        TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=max(slot_w, sym_w),
                    )
            else:
                _dxf_add_text(
                    msp, ent["func_text"].replace("\n", " "), x_s + ent["dx"], row_y + ent["lbl_base"],
                    5.8, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_LEFT, 90.0, x_off_mm, max_width_pt=24.0,
                )

        elif mode == "pin_group":
            bx1, bx2 = ent["bx1"], ent["bx2"]
            br_y = row_y + ent["br_y"]
            if not ent.get("no_bracket", False):
                if group_style == "horizontal_bar":
                    _dxf_line(msp, bx1, br_y, bx2, br_y, "BRACKETS", x_off_mm)
                else:
                    tick_bottom = row_y + pin_h + 5.8
                    _dxf_line(msp, bx1, tick_bottom, bx1, br_y, "BRACKETS", x_off_mm)
                    _dxf_line(msp, bx1, br_y, bx2, br_y, "BRACKETS", x_off_mm)
                    _dxf_line(msp, bx2, br_y, bx2, tick_bottom, "BRACKETS", x_off_mm)
            if ent["is_looped"]:
                _dxf_line(msp, x_s + 2.4, row_y + 0.5, x_e - 2.4, row_y + 0.5, "LOOP_JUMPERS", x_off_mm)
            for idx_l, ln in enumerate(reversed(lines)):
                _dxf_add_text(
                    msp, ln, x_mid, row_y + ent["lbl_base"] + idx_l * 7.6, 5.8, "TEXT_FUNCTION",
                    TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=slot_w,
                )
            bot_lines = ent.get("bot_lines") or []
            if bot_lines:
                b_br_y = row_y + ent["bot_br_y"]
                if group_style == "horizontal_bar":
                    _dxf_line(msp, bx1, b_br_y, bx2, b_br_y, "BRACKETS", x_off_mm)
                else:
                    tick_top_b = row_y - 5.2
                    _dxf_line(msp, bx1, tick_top_b, bx1, b_br_y, "BRACKETS", x_off_mm)
                    _dxf_line(msp, bx1, b_br_y, bx2, b_br_y, "BRACKETS", x_off_mm)
                    _dxf_line(msp, bx2, b_br_y, bx2, tick_top_b, "BRACKETS", x_off_mm)
                for idx_b, bln in enumerate(bot_lines):
                    _dxf_add_text(
                        msp, bln, x_mid, row_y + ent["bot_lbl_top"] - idx_b * ent["bot_step"], 5.6, "TEXT_FUNCTION",
                        TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=slot_w,
                    )

        else:  # pin_single
            t_lbl = ent.get("top_fn", ent["func_text"]).replace("\n", " ").strip()
            b_lbl = ent.get("bot_fn", "").replace("\n", " ").strip()
            if t_lbl:
                _dxf_add_text(
                    msp, t_lbl, x_s, row_y + ent["lbl_base"],
                    5.8, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_LEFT, 90.0, x_off_mm,
                    max_width_pt=28.0,
                )
            if b_lbl:
                _dxf_add_text(
                    msp, b_lbl, x_s, row_y - 7.5,
                    5.6, "TEXT_FUNCTION", TextEntityAlignment.MIDDLE_RIGHT, 90.0, x_off_mm,
                    max_width_pt=28.0,
                )

    for gh in layout["group_headers"]:
        gx1, gx2 = gh["x1"], gh["x2"]
        gbr_y = row_y + gh["br_y"]
        if group_style == "horizontal_bar":
            _dxf_line(msp, gx1, gbr_y, gx2, gbr_y, "BRACKETS", x_off_mm)
        else:
            gtick_bot = row_y + gh["tick_bot"]
            _dxf_line(msp, gx1, gtick_bot, gx1, gbr_y, "BRACKETS", x_off_mm)
            _dxf_line(msp, gx1, gbr_y, gx2, gbr_y, "BRACKETS", x_off_mm)
            _dxf_line(msp, gx2, gbr_y, gx2, gtick_bot, "BRACKETS", x_off_mm)
        gh_max_w = max(pin_pitch * 2.0, (gh["ge"] - gh["gs"] + 1) * pin_pitch - 4.0)
        for idx_l, ln in enumerate(reversed(gh["lines"])):
            _dxf_add_text(
                msp, ln, gh["x_mid"], row_y + gh["base_y"] + idx_l * gh["line_step"], 5.8, "TEXT_FUNCTION",
                TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=gh_max_w,
            )

    for tc in layout["top_cables"]:
        x1, x2 = tc["x1"], tc["x2"]
        top_base_y = row_y + tc["base_y"]
        cont_tc = tc.get("continuity")
        if group_style == "horizontal_bar":
            _dxf_line(msp, x1, top_base_y, x2, top_base_y, "BRACKETS", x_off_mm)
        else:
            tick_bot = row_y + tc["tick_bot"]
            if not (cont_tc and cont_tc.get("has_prev")):
                _dxf_line(msp, x1, tick_bot, x1, top_base_y, "BRACKETS", x_off_mm)
            _dxf_line(msp, x1, top_base_y, x2, top_base_y, "BRACKETS", x_off_mm)
            if not (cont_tc and cont_tc.get("has_next")):
                _dxf_line(msp, x2, top_base_y, x2, tick_bot, "BRACKETS", x_off_mm)
        if cont_tc:
            if cont_tc.get("has_prev"):
                _draw_cable_continuity_marker_dxf(msp, x1, top_base_y, "left", int(cont_tc.get("star_count", 1)), x_off_mm)
            if cont_tc.get("has_next"):
                _draw_cable_continuity_marker_dxf(msp, x2, top_base_y, "right", int(cont_tc.get("star_count", 1)), x_off_mm)
        span_avail_w = max((x2 - x1) - 6.0, 90.0)
        for idx_l, ln in enumerate(reversed(tc["lines"])):
            _dxf_add_text(
                msp, ln, tc["x_mid"], row_y + tc["txt_base_y"] + idx_l * tc["line_step"], 5.8, "TEXT_CABLE",
                TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=span_avail_w,
            )

    for cd in layout["cable_details"]:
        x1, x2 = cd["x1"], cd["x2"]
        bus_y = row_y + cd["bus_y"]
        cont_cd = cd.get("continuity")
        if group_style == "horizontal_bar":
            _dxf_line(msp, x1, bus_y, x2, bus_y, "BRACKETS", x_off_mm)
        else:
            tick_top = row_y + cd["tick_top"]
            if not (cont_cd and cont_cd.get("has_prev")):
                _dxf_line(msp, x1, tick_top, x1, bus_y, "BRACKETS", x_off_mm)
            _dxf_line(msp, x1, bus_y, x2, bus_y, "BRACKETS", x_off_mm)
            if not (cont_cd and cont_cd.get("has_next")):
                _dxf_line(msp, x2, bus_y, x2, tick_top, "BRACKETS", x_off_mm)
        if cont_cd:
            if cont_cd.get("has_prev"):
                _draw_cable_continuity_marker_dxf(msp, x1, bus_y, "left", int(cont_cd.get("star_count", 1)), x_off_mm)
            if cont_cd.get("has_next"):
                _draw_cable_continuity_marker_dxf(msp, x2, bus_y, "right", int(cont_cd.get("star_count", 1)), x_off_mm)
        span_avail_w = max((x2 - x1) - 6.0, 90.0)
        for idx_l, ln in enumerate(cd["lines"]):
            _dxf_add_text(
                msp, ln, cd["x_mid"], row_y + cd["txt_top_base"] - idx_l * cd["line_step"], 6.2, "TEXT_CABLE",
                TextEntityAlignment.MIDDLE_CENTER, 0.0, x_off_mm, max_width_pt=span_avail_w,
            )


def build_ctr_dxf_document(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    available_symbol_keys: List[str],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    dxf_version: str = "R2010",
    group_style: str = "detached_bracket",
    auto_match_keys: Optional[List[str]] = None,
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_ids: Optional[List[int]] = None,
    vc_stamps: Optional[List[Optional[Dict]]] = None,
    cable_continuity_mode: str = "star_ref",
):
    if not _ensure_ezdxf_loaded():
        raise RuntimeError("ezdxf is not installed. Add `ezdxf>=1.3.0` to requirements.txt.")

    doc = ezdxf.new(dxfversion=dxf_version, setup=True)
    doc.header["$INSUNITS"] = 4  # Millimeters
    doc.header["$MEASUREMENT"] = 1  # Metric

    if "CTR_FONT" not in doc.styles:
        doc.styles.add("CTR_FONT", font="arial.ttf")

    for lname, aci_color in CAD_LAYER_COLORS.items():
        if lname not in doc.layers:
            doc.layers.add(lname, color=aci_color)

    msp = doc.modelspace()
    draw_left = MARGIN + ALT_COL_W
    strip_x = draw_left + 72.0
    right_limit = PAGE_WIDTH - MARGIN - 22.0
    page_top_limit = PAGE_HEIGHT - MARGIN - 16.0
    footer_top_limit = MARGIN + FOOTER_H + 16.0
    blank_row_pitch = 78.0
    sheet_spacing_mm = 450.0

    page_index = 0
    for sheet_idx, (meta, raw_df) in enumerate(sheets):
        df = sanitize_for_render(raw_df)
        meta_pins = int(meta.get("PINS_PER_ROW", 36) or 36)
        max_entered_pin = int(df["End"].max()) if (not df.empty and df["End"].notna().any()) else meta_pins
        grid_cols = max(meta_pins, max_entered_pin)
        pin_pitch = min(26.8, (right_limit - strip_x) / max(1, grid_cols - 1))
        cur_sheet_id = sheet_ids[sheet_idx] if (sheet_ids and sheet_idx < len(sheet_ids)) else sheet_idx

        cur_vc_stamp = vc_stamps[sheet_idx] if (vc_stamps and sheet_idx < len(vc_stamps)) else None
        x_off_mm = page_index * sheet_spacing_mm
        _draw_mrdl_frame_dxf(msp, meta, alterations=alterations, x_off_mm=x_off_mm, vc_stamp=cur_vc_stamp)

        row_groups_dxf = list(df.groupby("RowID", sort=False))
        cont_map_dxf = _compute_sheet_cable_continuity(row_groups_dxf, continuity_mode=cable_continuity_mode)
        row_layouts_dxf = [
            None if (_is_blank_row_id(str(rid)) and (gdf["Start"] <= 0).all())
            else _compute_ctr_row_layout(
                row_id=str(rid),
                group_df=gdf,
                strip_x=strip_x,
                pin_pitch=pin_pitch,
                available_symbol_keys=available_symbol_keys,
                symbol_placement=symbol_placement,
                group_style=group_style,
                auto_match_keys=auto_match_keys,
                symbol_scale=symbol_scale,
                show_symbol_pin_nums=show_symbol_pin_nums,
                symbol_adjustments=symbol_adjustments,
                sheet_id=cur_sheet_id,
                is_dxf=True,
                row_idx=r_i,
                cable_continuity_map=cont_map_dxf,
            )
            for r_i, (rid, gdf) in enumerate(row_groups_dxf)
        ]

        current_y = None
        for r_i, (row_id, group_df) in enumerate(row_groups_dxf):
            cur_layout = row_layouts_dxf[r_i]
            if cur_layout is None:
                for _ in range(len(group_df)):
                    if current_y is None:
                        current_y = PAGE_HEIGHT - MARGIN - 112.0 - blank_row_pitch
                    else:
                        current_y -= blank_row_pitch
                    if current_y < footer_top_limit + 22.0:
                        page_index += 1
                        x_off_mm = page_index * sheet_spacing_mm
                        _draw_mrdl_frame_dxf(msp, meta, alterations=alterations, x_off_mm=x_off_mm, vc_stamp=cur_vc_stamp)
                        current_y = None
                continue

            if not cur_layout["entries"]:
                continue

            if current_y is None:
                first_top = _layout_max_top_pt(cur_layout)
                current_y = min(PAGE_HEIGHT - MARGIN - 112.0, page_top_limit - first_top)
            else:
                prev_layout = row_layouts_dxf[r_i - 1]
                if prev_layout is None:
                    current_y -= blank_row_pitch
                else:
                    current_y -= _compute_pairwise_row_pitch_pt(prev_layout, cur_layout, min_air_gap=9.0, min_pitch=72.0)

            cur_bot_need = _layout_max_bot_pt(cur_layout)
            if current_y - cur_bot_need < footer_top_limit:
                page_index += 1
                x_off_mm = page_index * sheet_spacing_mm
                _draw_mrdl_frame_dxf(msp, meta, alterations=alterations, x_off_mm=x_off_mm, vc_stamp=cur_vc_stamp)
                first_top = _layout_max_top_pt(cur_layout)
                current_y = min(PAGE_HEIGHT - MARGIN - 112.0, page_top_limit - first_top)

            _draw_ctr_row_dxf(
                msp=msp,
                row_id=str(row_id),
                group_df=group_df,
                row_y=current_y,
                strip_x=strip_x,
                pin_pitch=pin_pitch,
                available_symbol_keys=available_symbol_keys,
                symbol_placement=symbol_placement,
                x_off_mm=x_off_mm,
                group_style=group_style,
                auto_match_keys=auto_match_keys,
                symbol_scale=symbol_scale,
                show_symbol_pin_nums=show_symbol_pin_nums,
                symbol_adjustments=symbol_adjustments,
                sheet_id=cur_sheet_id,
                precomputed_layout=cur_layout,
            )

        page_index += 1

    return doc


def generate_ctr_dxf_bytes(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    available_symbol_keys: List[str],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    dxf_version: str = "R2010",
    group_style: str = "detached_bracket",
    auto_match_keys: Optional[List[str]] = None,
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_ids: Optional[List[int]] = None,
    vc_stamps: Optional[List[Optional[Dict]]] = None,
    cable_continuity_mode: str = "star_ref",
) -> bytes:
    doc = build_ctr_dxf_document(
        sheets=sheets,
        available_symbol_keys=available_symbol_keys,
        alterations=alterations,
        symbol_placement=symbol_placement,
        dxf_version=dxf_version,
        group_style=group_style,
        auto_match_keys=auto_match_keys,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_ids=sheet_ids,
        vc_stamps=vc_stamps,
        cable_continuity_mode=cable_continuity_mode,
    )
    stream = io.StringIO()
    doc.write(stream)
    return stream.getvalue().encode("utf-8")


def _safe_callable_kwargs(fn, candidate_kwargs: Dict[str, object]) -> Dict[str, object]:
    """Filter keyword arguments to those accepted by fn (supports version differences cleanly)."""
    try:
        sig = inspect.signature(fn)
        params = sig.parameters
        if any(p.kind == inspect.Parameter.VAR_KEYWORD for p in params.values()):
            return dict(candidate_kwargs)
        return {k: v for k, v in candidate_kwargs.items() if k in params}
    except (TypeError, ValueError):
        return dict(candidate_kwargs)


def _ezdwg_add_line_safe(msp, p1: Tuple[float, float], p2: Tuple[float, float], layer: str, color_idx: int):
    kw = _safe_callable_kwargs(msp.add_line, {"layer": layer, "color_index": color_idx})
    try:
        msp.add_line(p1, p2, **kw)
    except TypeError:
        msp.add_line(p1, p2)


def _ezdwg_add_arc_safe(
    msp,
    center: Tuple[float, float],
    radius: float,
    start_angle: float,
    end_angle: float,
    layer: str,
    color_idx: int,
):
    """Add an arc to ezdwg modelspace, adapting to end_angle vs sweep_angle or polyline fallback."""
    sweep = (end_angle - start_angle) % 360.0
    if sweep == 0.0:
        sweep = 360.0

    if hasattr(msp, "add_arc"):
        try:
            sig = inspect.signature(msp.add_arc)
            pnames = set(sig.parameters.keys())
            base_kw = _safe_callable_kwargs(msp.add_arc, {"layer": layer, "color_index": color_idx})
            if "end_angle" in pnames:
                msp.add_arc(center, radius, start_angle=start_angle, end_angle=end_angle, **base_kw)
                return
            if "sweep_angle" in pnames:
                msp.add_arc(center, radius, start_angle=start_angle, sweep_angle=sweep, **base_kw)
                return
            try:
                msp.add_arc(center, radius, start_angle, end_angle, **base_kw)
                return
            except TypeError:
                msp.add_arc(center, radius, start_angle, end_angle)
                return
        except Exception:
            pass

    steps = 12
    cx, cy = center
    prev = None
    for i in range(steps + 1):
        ang = math.radians(start_angle + sweep * (i / steps))
        pt = (cx + radius * math.cos(ang), cy + radius * math.sin(ang))
        if prev is not None:
            _ezdwg_add_line_safe(msp, prev, pt, layer, color_idx)
        prev = pt


def _export_dxf_doc_via_ezdwg(doc, dwg_path: str, dwg_version: str = "R2000") -> str:
    """Translate our ezdxf CTR document into a monochrome binary AutoCAD .DWG via native ezdwg."""
    if not _ensure_ezdwg_loaded():
        raise RuntimeError("ezdwg is not installed.")
    ver_map = {
        "R2000": "AC1015",
        "AC1015": "AC1015",
        "R2018": "AC1032",
        "AC1032": "AC1032",
    }
    target_code = ver_map.get(str(dwg_version).upper(), "AC1015")

    try:
        dwg = ezdwg.new(target_code)
    except Exception:
        dwg = ezdwg.new()
        target_code = "AC1015"

    # Register all CAD layers using single monochrome ACI 7 (White/Black — identical to TERMINALS)
    if hasattr(dwg, "layers"):
        for lname in CAD_LAYER_COLORS:
            try:
                dwg.layers[lname] = {"color_index": CAD_MONOCHROME_ACI}
            except Exception:
                try:
                    if hasattr(dwg.layers, "add"):
                        dwg.layers.add(lname, color=CAD_MONOCHROME_ACI)
                except Exception:
                    pass

    msp_out = dwg.modelspace()
    msp_in = doc.modelspace()

    # Inspect add_text once to detect whether ezdwg natively accepts alignment parameters
    try:
        add_text_params = set(inspect.signature(msp_out.add_text).parameters.keys())
    except (TypeError, ValueError):
        add_text_params = set()
    has_native_align = {"halign", "valign"}.issubset(add_text_params)

    for ent in msp_in:
        etype = ent.dxftype()
        layer = str(getattr(ent.dxf, "layer", "0") or "0")
        color_idx = CAD_MONOCHROME_ACI

        if etype == "LINE":
            p1 = (float(ent.dxf.start.x), float(ent.dxf.start.y))
            p2 = (float(ent.dxf.end.x), float(ent.dxf.end.y))
            _ezdwg_add_line_safe(msp_out, p1, p2, layer, color_idx)

        elif etype == "CIRCLE":
            center = (float(ent.dxf.center.x), float(ent.dxf.center.y))
            radius = float(ent.dxf.radius)
            kw = _safe_callable_kwargs(msp_out.add_circle, {"layer": layer, "color_index": color_idx})
            try:
                msp_out.add_circle(center, radius=radius, **kw)
            except TypeError:
                try:
                    msp_out.add_circle(center, radius, **kw)
                except TypeError:
                    msp_out.add_circle(center, radius)

        elif etype == "ARC":
            center = (float(ent.dxf.center.x), float(ent.dxf.center.y))
            radius = float(ent.dxf.radius)
            sa = float(ent.dxf.start_angle)
            ea = float(ent.dxf.end_angle)
            _ezdwg_add_arc_safe(msp_out, center, radius, sa, ea, layer, color_idx)

        elif etype == "LWPOLYLINE":
            pts = [(float(p[0]), float(p[1])) for p in ent.get_points("xy")]
            if len(pts) < 2:
                continue
            is_closed = bool(ent.closed)
            wrote_poly = False
            if hasattr(msp_out, "add_lwpolyline"):
                try:
                    kw = _safe_callable_kwargs(
                        msp_out.add_lwpolyline,
                        {"closed": is_closed, "close": is_closed, "layer": layer, "color_index": color_idx},
                    )
                    msp_out.add_lwpolyline(pts, **kw)
                    wrote_poly = True
                except Exception:
                    wrote_poly = False
            if not wrote_poly:
                for i in range(len(pts) - 1):
                    _ezdwg_add_line_safe(msp_out, pts[i], pts[i + 1], layer, color_idx)
                if is_closed and len(pts) > 2:
                    _ezdwg_add_line_safe(msp_out, pts[-1], pts[0], layer, color_idx)

        elif etype == "TEXT":
            text_val = str(getattr(ent.dxf, "text", "") or "").strip()
            if not text_val:
                continue
            h = float(getattr(ent.dxf, "height", 2.5) or 2.5)
            rot = float(getattr(ent.dxf, "rotation", 0.0) or 0.0)
            halign = int(getattr(ent.dxf, "halign", 0) or 0)
            valign = int(getattr(ent.dxf, "valign", 0) or 0)

            if (halign != 0 or valign != 0) and ent.dxf.hasattr("align_point"):
                ax, ay = float(ent.dxf.align_point.x), float(ent.dxf.align_point.y)
            else:
                ax, ay = float(ent.dxf.insert.x), float(ent.dxf.insert.y)

            if has_native_align and (halign != 0 or valign != 0):
                # Use native AutoCAD text alignment when exposed by ezdwg
                candidate = {
                    "height": h,
                    "rotation": rot,
                    "layer": layer,
                    "color_index": color_idx,
                    "halign": halign,
                    "valign": valign,
                    "align_point": (ax, ay),
                }
                kw = _safe_callable_kwargs(msp_out.add_text, candidate)
                try:
                    msp_out.add_text(text_val, (ax, ay), **kw)
                    continue
                except Exception:
                    pass

            # Calibrated SHX/Standard font left-baseline conversion for exact centering & right-alignment
            est_w = _estimate_cad_text_width_mm(text_val, h)
            if halign in (1, 4):
                dx = -est_w / 2.0
            elif halign == 2:
                # 6% safety buffer keeps right-aligned lines strictly inside the right border in all SHX fonts
                dx = -est_w * 1.06
            else:
                dx = 0.0

            if valign == 2:
                dy = -h * 0.50
            elif valign == 3:
                dy = -h
            else:
                dy = 0.0

            rad = math.radians(rot)
            ix = ax + dx * math.cos(rad) - dy * math.sin(rad)
            iy = ay + dx * math.sin(rad) + dy * math.cos(rad)

            kw = _safe_callable_kwargs(
                msp_out.add_text,
                {"height": h, "rotation": rot, "layer": layer, "color_index": color_idx},
            )
            try:
                msp_out.add_text(text_val, (ix, iy), **kw)
            except TypeError:
                try:
                    msp_out.add_text(text_val, (ix, iy), height=h, rotation=rot)
                except TypeError:
                    msp_out.add_text(text_val, (ix, iy), height=h)

    if hasattr(dwg, "save"):
        dwg.save(dwg_path)
    elif hasattr(dwg, "saveas"):
        dwg.saveas(dwg_path)
    else:
        raise RuntimeError("ezdwg document object has neither save() nor saveas().")

    return target_code


@st.cache_resource(show_spinner=False)
def _detect_dwg_backend_cached(custom_clean: str) -> Tuple[Optional[str], str]:
    if not HAS_EZDXF:
        return None, "Python package `ezdxf` is not installed."

    if custom_clean and os.path.isfile(custom_clean):
        if _ensure_ezdxf_loaded():
            if os.name == "nt":
                odafc.win_exec_path = custom_clean
            else:
                odafc.unix_exec_path = custom_clean
        return "odafc", f"ODA File Converter ({custom_clean})"

    env_path = os.environ.get("ODAFC_PATH", "").strip().strip('"')
    if env_path and os.path.isfile(env_path):
        if _ensure_ezdxf_loaded():
            if os.name == "nt":
                odafc.win_exec_path = env_path
            else:
                odafc.unix_exec_path = env_path
        return "odafc", f"ODA File Converter ({env_path})"

    # Check common ODA binary in PATH before importing ezdxf.addons.odafc
    if shutil.which("ODAFileConverter"):
        if _ensure_ezdxf_loaded():
            try:
                if odafc.is_installed():
                    return "odafc", "ODA File Converter (auto-detected)"
            except Exception:
                pass

    dxf2dwg_bin = shutil.which("dxf2dwg")
    if dxf2dwg_bin:
        return "libredwg", f"LibreDWG dxf2dwg ({dxf2dwg_bin})"

    if HAS_EZDWG:
        return "ezdwg", "Native Python/Rust DWG Writer (`ezdwg` — cloud-ready)"

    return None, "No DWG writer found. Add `ezdwg` to requirements.txt (or install ODA File Converter locally)."


def detect_dwg_backend(custom_odafc_path: str = "") -> Tuple[Optional[str], str]:
    """Detect available binary .DWG writer (cached across sessions; avoids importing heavy CAD libs at boot)."""
    return _detect_dwg_backend_cached((custom_odafc_path or "").strip().strip('"'))


def generate_ctr_dwg_bytes(
    sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    available_symbol_keys: List[str],
    alterations: Optional[List[Dict[str, str]]] = None,
    symbol_placement: str = "replace",
    dwg_version: str = "R2000",
    custom_odafc_path: str = "",
    group_style: str = "detached_bracket",
    auto_match_keys: Optional[List[str]] = None,
    symbol_scale: float = 1.35,
    show_symbol_pin_nums: bool = False,
    symbol_adjustments: Optional[Dict[Tuple[int, str, int, int], Dict[str, float]]] = None,
    sheet_ids: Optional[List[int]] = None,
    vc_stamps: Optional[List[Optional[Dict]]] = None,
    pre_detected_backend: Optional[Tuple[Optional[str], str]] = None,
    cable_continuity_mode: str = "star_ref",
) -> Tuple[Optional[bytes], str]:
    backend, info = pre_detected_backend if pre_detected_backend is not None else detect_dwg_backend(custom_odafc_path)
    if backend is None:
        return None, info

    doc = build_ctr_dxf_document(
        sheets=sheets,
        available_symbol_keys=available_symbol_keys,
        alterations=alterations,
        symbol_placement=symbol_placement,
        dxf_version="R2010",
        group_style=group_style,
        auto_match_keys=auto_match_keys,
        symbol_scale=symbol_scale,
        show_symbol_pin_nums=show_symbol_pin_nums,
        symbol_adjustments=symbol_adjustments,
        sheet_ids=sheet_ids,
        vc_stamps=vc_stamps,
        cable_continuity_mode=cable_continuity_mode,
    )

    with tempfile.TemporaryDirectory() as tmpdir:
        dwg_path = os.path.join(tmpdir, "CTR_Drawings_A3.dwg")
        if backend == "odafc":
            try:
                odafc.export_dwg(doc, dwg_path, version=dwg_version, replace=True)
                with open(dwg_path, "rb") as f:
                    return f.read(), f"Exported binary DWG ({dwg_version}) via {info}."
            except Exception as exc:
                return None, f"ODA File Converter error: {exc}"

        if backend == "libredwg":
            dxf_path = os.path.join(tmpdir, "CTR_Drawings_A3.dxf")
            doc.saveas(dxf_path)
            try:
                res = subprocess.run(
                    ["dxf2dwg", "-o", dwg_path, dxf_path],
                    capture_output=True,
                    text=True,
                    check=False,
                    timeout=60,
                )
                if os.path.isfile(dwg_path) and os.path.getsize(dwg_path) > 0:
                    with open(dwg_path, "rb") as f:
                        return f.read(), f"Exported binary DWG via {info}."
                return None, f"dxf2dwg failed: {res.stderr or res.stdout}"
            except Exception as exc:
                return None, f"LibreDWG dxf2dwg error: {exc}"

        if backend == "ezdwg":
            try:
                used_ver = _export_dxf_doc_via_ezdwg(doc, dwg_path, dwg_version=dwg_version)
                if os.path.isfile(dwg_path) and os.path.getsize(dwg_path) > 0:
                    with open(dwg_path, "rb") as f:
                        return f.read(), f"Exported native binary DWG ({used_ver}) via ezdwg."
                return None, "ezdwg finished without writing output bytes."
            except Exception as exc:
                return None, f"ezdwg export error: {exc}"

    return None, "Unable to export DWG."


# ---------------------------------------------------------------------------
# Excel-Style Drag-to-Resize Lines (Pure Client-Side CSS/JS — Zero Reruns)
# ---------------------------------------------------------------------------
def inject_excel_drag_resizers() -> None:
    """Enable Excel-style drag-to-resize on split column gaps & bordered panel bottom edges.

    - Hover between any two side-by-side workspace panes (Left Rail | Stage, Canvas | Editor, etc.)
      and drag left/right (↔) to expand or shrink widths.
    - Hover along the bottom border of any bordered panel container and drag up/down (↕) to resize height.
    - Double-click any highlighted divider line (or click 'Reset Sizes') to restore defaults.
    """
    components.html(
        """
        <script>
        (function() {
            const doc = window.parent.document;
            const win = window.parent;
            if (doc._ctrExcelResizersReady) return;
            doc._ctrExcelResizersReady = true;

            const COL_SEL = '[data-testid="stColumn"], [data-testid="column"]';
            const BOX_SEL = '[data-testid="stVerticalBlockBorderWrapper"]';
            const HBLOCK_SEL = '[data-testid="stHorizontalBlock"]';
            const MIN_PANE_H = 110;
            const MIN_COL_PX = 140;
            const MIN_BOX_H = 95;
            const EDGE_TOL = 7;

            // Create a single floating Excel-style visual resize guide line (zero DOM mutation on Streamlit nodes)
            const guide = doc.createElement('div');
            guide.id = 'ctr-resize-guide';
            guide.style.cssText = [
                'position:fixed',
                'z-index:99999',
                'pointer-events:none',
                'display:none',
                'background:#0F3D4C',
                'border-radius:2px',
                'box-shadow:0 0 0 1px rgba(255,255,255,0.65)'
            ].join(';');
            doc.body.appendChild(guide);

            function getCols(block) {
                return Array.from(block.children).filter(el => el.matches(COL_SEL));
            }

            function getBlockKey(block) {
                // Key by column count + rough DOM index so split panels keep independent saved sizes
                const allBlocks = Array.from(doc.querySelectorAll(HBLOCK_SEL));
                return 'ctr_rz_col_' + allBlocks.indexOf(block) + '_' + getCols(block).length;
            }

            function getBoxKey(box) {
                const allBoxes = Array.from(doc.querySelectorAll(BOX_SEL));
                return 'ctr_rz_box_' + allBoxes.indexOf(box);
            }

            function showVGuide(x, top, height) {
                guide.style.display = 'block';
                guide.style.left = (x - 1.5) + 'px';
                guide.style.top = top + 'px';
                guide.style.width = '3px';
                guide.style.height = height + 'px';
            }

            function showHGuide(left, y, width) {
                guide.style.display = 'block';
                guide.style.left = left + 'px';
                guide.style.top = (y - 1.5) + 'px';
                guide.style.width = width + 'px';
                guide.style.height = '3px';
            }

            function hideGuide() {
                guide.style.display = 'none';
            }

            function clearSavedSizes() {
                Object.keys(win.sessionStorage).forEach(k => {
                    if (k.startsWith('ctr_rz_')) win.sessionStorage.removeItem(k);
                });
                doc.querySelectorAll(COL_SEL).forEach(c => {
                    c.style.flex = '';
                    c.style.width = '';
                    c.style.minWidth = '';
                });
                doc.querySelectorAll(BOX_SEL).forEach(b => {
                    b.style.height = '';
                    b.style.maxHeight = '';
                    b.style.overflow = '';
                });
            }

            win._ctrResetDraggedSizes = clearSavedSizes;
            win._ctrClearColOverrides = function() {
                Object.keys(win.sessionStorage).forEach(k => {
                    if (k.startsWith('ctr_rz_col_')) win.sessionStorage.removeItem(k);
                });
                doc.querySelectorAll(COL_SEL).forEach(c => {
                    c.style.flex = '';
                    c.style.width = '';
                    c.style.minWidth = '';
                });
            };
            win._ctrClearBoxOverrides = function() {
                Object.keys(win.sessionStorage).forEach(k => {
                    if (k.startsWith('ctr_rz_box_')) win.sessionStorage.removeItem(k);
                });
                doc.querySelectorAll(BOX_SEL).forEach(b => {
                    b.style.height = '';
                    b.style.maxHeight = '';
                    b.style.overflow = '';
                });
            };

            function restoreSizes() {
                const blocks = doc.querySelectorAll(HBLOCK_SEL);
                blocks.forEach((block) => {
                    const cols = getCols(block);
                    if (cols.length < 2) return;
                    const raw = win.sessionStorage.getItem(getBlockKey(block));
                    if (!raw) return;
                    try {
                        const pcts = JSON.parse(raw);
                        if (Array.isArray(pcts) && pcts.length === cols.length) {
                            cols.forEach((c, i) => {
                                c.style.flex = '0 0 ' + pcts[i] + '%';
                                c.style.width = pcts[i] + '%';
                                c.style.minWidth = MIN_COL_PX + 'px';
                            });
                        }
                    } catch (_) {}
                });

                const boxes = doc.querySelectorAll(BOX_SEL);
                boxes.forEach((box) => {
                    const savedH = win.sessionStorage.getItem(getBoxKey(box));
                    if (savedH) {
                        box.style.height = savedH + 'px';
                        box.style.maxHeight = savedH + 'px';
                        box.style.overflow = 'auto';
                    }
                });
            }

            let hovered = null;
            let drag = null;

            function findHitTarget(e) {
                // Skip dragging while interacting with inputs/textareas/sliders/editors directly inside cells
                const blocks = Array.from(doc.querySelectorAll(HBLOCK_SEL));
                // Check deepest (innermost) horizontal block first so Canvas|Editor takes priority over Rail|Stage
                for (let b = blocks.length - 1; b >= 0; b--) {
                    const block = blocks[b];
                    const cols = getCols(block);
                    if (cols.length < 2) continue;
                    const bRect = block.getBoundingClientRect();
                    if (bRect.height < MIN_PANE_H) continue;
                    if (e.clientY < bRect.top || e.clientY > bRect.bottom) continue;

                    for (let i = 0; i < cols.length - 1; i++) {
                        const r1 = cols[i].getBoundingClientRect();
                        const r2 = cols[i + 1].getBoundingClientRect();
                        if (r1.height < MIN_PANE_H && r2.height < MIN_PANE_H) continue;
                        // Gap zone between adjacent columns (covers Streamlit gap="medium" cleanly)
                        const gapLeft = Math.min(r1.right, r2.left) - EDGE_TOL;
                        const gapRight = Math.max(r1.right, r2.left) + EDGE_TOL;
                        const topY = Math.min(r1.top, r2.top);
                        const botY = Math.max(r1.bottom, r2.bottom);
                        if (e.clientX >= gapLeft && e.clientX <= gapRight && e.clientY >= topY && e.clientY <= botY) {
                            return {
                                type: 'col',
                                block,
                                key: getBlockKey(block),
                                left: cols[i],
                                right: cols[i + 1],
                                midX: (r1.right + r2.left) / 2,
                                topY,
                                height: botY - topY,
                            };
                        }
                    }
                }

                // Check horizontal bottom edge of substantial bordered menu containers
                const boxes = Array.from(doc.querySelectorAll(BOX_SEL));
                for (let j = boxes.length - 1; j >= 0; j--) {
                    const box = boxes[j];
                    const r = box.getBoundingClientRect();
                    if (r.height < 60 || r.width < 120) continue;
                    if (
                        e.clientX >= r.left + 6 &&
                        e.clientX <= r.right - 6 &&
                        Math.abs(e.clientY - r.bottom) <= EDGE_TOL
                    ) {
                        return {
                            type: 'box',
                            el: box,
                            key: getBoxKey(box),
                            left: r.left,
                            y: r.bottom,
                            width: r.width,
                        };
                    }
                }
                return null;
            }

            doc.addEventListener('mousemove', (e) => {
                if (drag) {
                    if (drag.type === 'col') {
                        const dx = e.clientX - drag.startX;
                        const newLeftPx = Math.max(MIN_COL_PX, Math.min(drag.pairPx - MIN_COL_PX, drag.leftStartPx + dx));
                        const newRightPx = drag.pairPx - newLeftPx;
                        const cols = getCols(drag.block);
                        // Convert all columns to stable percentages summing to <= 100% (preserving gap spacing)
                        const sumW = cols.reduce((acc, c) => acc + c.getBoundingClientRect().width, 0) || drag.blockW;
                        const scaleBase = Math.max(drag.blockW, sumW);

                        drag.left.style.flex = '0 0 ' + ((newLeftPx / scaleBase) * 100) + '%';
                        drag.left.style.width = ((newLeftPx / scaleBase) * 100) + '%';
                        drag.right.style.flex = '0 0 ' + ((newRightPx / scaleBase) * 100) + '%';
                        drag.right.style.width = ((newRightPx / scaleBase) * 100) + '%';
                        drag.left.style.minWidth = MIN_COL_PX + 'px';
                        drag.right.style.minWidth = MIN_COL_PX + 'px';

                        const lr = drag.left.getBoundingClientRect();
                        const rr = drag.right.getBoundingClientRect();
                        showVGuide((lr.right + rr.left) / 2, Math.min(lr.top, rr.top), Math.max(lr.bottom, rr.bottom) - Math.min(lr.top, rr.top));

                        const pcts = cols.map(c => (c.getBoundingClientRect().width / scaleBase) * 100);
                        win.sessionStorage.setItem(drag.key, JSON.stringify(pcts));
                    } else if (drag.type === 'box') {
                        const newH = Math.max(MIN_BOX_H, drag.startH + (e.clientY - drag.startY));
                        drag.el.style.height = newH + 'px';
                        drag.el.style.maxHeight = newH + 'px';
                        drag.el.style.overflow = 'auto';
                        const br = drag.el.getBoundingClientRect();
                        showHGuide(br.left, br.bottom, br.width);
                        win.sessionStorage.setItem(drag.key, String(Math.round(newH)));
                    }
                    e.preventDefault();
                    return;
                }

                hovered = findHitTarget(e);
                if (hovered) {
                    if (hovered.type === 'col') {
                        doc.body.style.cursor = 'col-resize';
                        showVGuide(hovered.midX, hovered.topY, hovered.height);
                    } else {
                        doc.body.style.cursor = 'row-resize';
                        showHGuide(hovered.left, hovered.y, hovered.width);
                    }
                } else {
                    doc.body.style.cursor = '';
                    hideGuide();
                }
            }, true);

            doc.addEventListener('mousedown', (e) => {
                if (e.button !== 0) return;
                const hit = findHitTarget(e);
                if (!hit) return;

                if (hit.type === 'col') {
                    const lW = hit.left.getBoundingClientRect().width;
                    const rW = hit.right.getBoundingClientRect().width;
                    drag = {
                        type: 'col',
                        block: hit.block,
                        key: hit.key,
                        left: hit.left,
                        right: hit.right,
                        startX: e.clientX,
                        blockW: hit.block.getBoundingClientRect().width,
                        leftStartPx: lW,
                        pairPx: lW + rW,
                    };
                } else {
                    drag = {
                        type: 'box',
                        el: hit.el,
                        key: hit.key,
                        startY: e.clientY,
                        startH: hit.el.getBoundingClientRect().height,
                    };
                }
                doc.body.style.userSelect = 'none';
                e.preventDefault();
                e.stopPropagation();
            }, true);

            doc.addEventListener('dblclick', (e) => {
                const hit = findHitTarget(e);
                if (!hit) return;
                if (hit.type === 'col') {
                    win.sessionStorage.removeItem(hit.key);
                    getCols(hit.block).forEach(c => {
                        c.style.flex = '';
                        c.style.width = '';
                        c.style.minWidth = '';
                    });
                } else {
                    win.sessionStorage.removeItem(hit.key);
                    hit.el.style.height = '';
                    hit.el.style.maxHeight = '';
                    hit.el.style.overflow = '';
                }
                hideGuide();
            }, true);

            doc.addEventListener('mouseup', () => {
                if (drag) {
                    drag = null;
                    doc.body.style.userSelect = '';
                    doc.body.style.cursor = '';
                    hideGuide();
                }
            }, true);

            // Smooth mouse grab-and-drag panning inside zoomed A3 preview viewports (>100%)
            let panState = null;
            doc.addEventListener('mousedown', (e) => {
                if (e.button !== 0 || drag) return;
                const vp = e.target && e.target.closest ? e.target.closest('.ctr-zoom-viewport') : null;
                if (!vp) return;
                panState = { vp, x: e.clientX, y: e.clientY, sl: vp.scrollLeft, st: vp.scrollTop };
                vp.style.cursor = 'grabbing';
                doc.body.style.userSelect = 'none';
                e.preventDefault();
            });
            doc.addEventListener('mousemove', (e) => {
                if (!panState) return;
                panState.vp.scrollLeft = panState.sl - (e.clientX - panState.x);
                panState.vp.scrollTop = panState.st - (e.clientY - panState.y);
            });
            doc.addEventListener('mouseup', () => {
                if (panState) {
                    panState.vp.style.cursor = 'grab';
                    panState = null;
                    doc.body.style.userSelect = '';
                }
            });

            let restoreTimer = null;
            const obs = new MutationObserver(() => {
                if (drag) return;
                clearTimeout(restoreTimer);
                restoreTimer = setTimeout(restoreSizes, 60);
            });
            obs.observe(doc.body, { childList: true, subtree: true });
            restoreSizes();
        })();
        </script>
        """,
        height=0,
    )


def _trigger_js_resize_clear(fn_name: str) -> None:
    components.html(f"<script>window.parent.{fn_name} && window.parent.{fn_name}();</script>", height=0)


# ---------------------------------------------------------------------------
# Session State Lifecycle Helpers (Prevents Upload Overwriting Live Edits)
# ---------------------------------------------------------------------------
def _init_session_state():
    defaults = {
        "base_sheets": [],
        "sheets": [],
        "base_alterations": normalize_alterations_df([]),
        "alterations": normalize_alterations_df([]),
        "symbols": {},
        "symbol_placement": "replace",
        "symbol_scale": 1.35,
        "symbol_ink_mode": "dark_crisp",
        "show_symbol_pin_nums": False,
        "symbol_adjustments": {},
        "group_style": "detached_bracket",
        "cable_continuity_mode": "star_ref",
        "layout_mode": "Side-by-Side (Editor | Preview)",
        "show_preview": True,
        "preview_quality": "Standard (Fast)",
        "odafc_path": "",
        "dwg_version": "R2000",
        "last_upload_sig": None,
        "data_version": 0,
        "undo_version": 0,
        "selected_sheet_idx": 0,
        "prev_sheet_idx": 0,
        "prev_workspace_view": "01 · Schematic Workbench",
        "prev_left_panel": True,
        "tuner_expanded": False,
        "vc_show_qr_stamp": True,
        "vc_show_draft_watermark": False,
        "vc_subtab": "1 · Checking & Approval",
        "_vc_inbox_expanded": True,
        "_vc_auth": None,
        "_vc_show_action_workspace": False,
        "_vc_active_tool_drawer": "",
        "_vc_workflow_context_active": False,
        "_undo_stack": {},
        "_global_undo_stack": [],
        "_last_committed_state": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def _load_sheets_into_state(
    parsed_sheets: List[Tuple[Dict[str, str], pd.DataFrame]],
    parsed_alts: List[Dict[str, str]],
    record_undo: bool = False,
):
    """Replace active workspace with newly loaded/uploaded sheets and bump editor keys."""
    if record_undo and st.session_state.get("sheets"):
        _push_global_undo()
    st.session_state["base_sheets"] = [(dict(m), normalize_editor_df(df)) for m, df in parsed_sheets]
    st.session_state["sheets"] = [(dict(m), normalize_editor_df(df)) for m, df in parsed_sheets]
    alt_df = normalize_alterations_df(parsed_alts)
    st.session_state["base_alterations"] = alt_df.copy()
    st.session_state["alterations"] = alt_df.copy()
    st.session_state["symbol_adjustments"] = {}
    st.session_state["tuner_expanded"] = False
    st.session_state["data_version"] += 1
    st.session_state["undo_version"] = int(st.session_state.get("undo_version", 0)) + 1
    st.session_state["selected_sheet_idx"] = 0
    st.session_state["prev_sheet_idx"] = 0
    st.session_state["_undo_stack"] = {}
    st.session_state["_vc_workflow_context_active"] = False
    st.session_state.pop("_vc_hash_memo", None)
    st.session_state.pop("_vc_verified_pdf_memo", None)
    if not record_undo:
        st.session_state["_global_undo_stack"] = []
    _refresh_undo_checkpoint()


def _keep_tuner_open() -> None:
    """Keep Symbol Size & Position Tuner expanded across widget reruns."""
    st.session_state["tuner_expanded"] = True


def _supports_lazy_download() -> bool:
    """Return True on Streamlit >= 1.52 where st.download_button accepts a callable data factory."""
    try:
        ver_str = str(getattr(st, "__version__", "0.0.0") or "0.0.0")
        nums = [int(p) for p in re.findall(r"\d+", ver_str)[:2]]
        return len(nums) >= 2 and (nums[0], nums[1]) >= (1, 52)
    except Exception:
        return False


def _commit_sheet_edits_on_switch(new_idx: int):
    """Persist edits into base_sheets when switching sheets so returning keeps all changes."""
    prev_idx = st.session_state.get("prev_sheet_idx", 0)
    if prev_idx != new_idx and 0 <= prev_idx < len(st.session_state["sheets"]):
        m_prev, df_prev = st.session_state["sheets"][prev_idx]
        st.session_state["base_sheets"][prev_idx] = (dict(m_prev), normalize_editor_df(df_prev))
        st.session_state["prev_sheet_idx"] = new_idx
        st.session_state["data_version"] = int(st.session_state.get("data_version", 0)) + 1


# ---------------------------------------------------------------------------
# Row & Sheet Helper Actions (for Left Structural Navigator & Top Ribbon)
# ---------------------------------------------------------------------------
def _next_sheet_number() -> str:
    nums = []
    for m, _ in st.session_state.get("sheets", []):
        digits = re.findall(r"\d+", str(m.get("SHEET", "")))
        if digits:
            nums.append(int(digits[-1]))
    nxt = (max(nums) + 1) if nums else 1
    return f"{nxt:03d}"


def _add_new_sheet():
    _push_global_undo()
    # Sync any in-progress cell edits into base_sheets before appending
    st.session_state["base_sheets"] = [(dict(m), normalize_editor_df(df)) for m, df in st.session_state["sheets"]]
    sh_no = _next_sheet_number()
    new_meta = dict(DEFAULT_META)
    new_meta["SHEET"] = sh_no
    new_meta["HEADING"] = f"CTR SHEET {sh_no}"
    new_meta["FILENAME"] = f"Sheet_{sh_no}"
    new_df = normalize_editor_df(pd.DataFrame(columns=TERMINAL_COLUMNS))
    st.session_state["base_sheets"].append((dict(new_meta), new_df.copy()))
    st.session_state["sheets"].append((dict(new_meta), new_df.copy()))
    new_idx = len(st.session_state["sheets"]) - 1
    st.session_state["selected_sheet_idx"] = new_idx
    st.session_state["prev_sheet_idx"] = new_idx
    st.session_state.setdefault("_undo_stack", {})[new_idx] = []
    st.session_state["data_version"] += 1
    st.session_state["_vc_workflow_context_active"] = False
    _refresh_undo_checkpoint()


def _duplicate_current_sheet(idx: int):
    if not (0 <= idx < len(st.session_state["sheets"])):
        return
    _push_global_undo()
    st.session_state["base_sheets"] = [(dict(m), normalize_editor_df(df)) for m, df in st.session_state["sheets"]]
    m, df = st.session_state["sheets"][idx]
    sh_no = _next_sheet_number()
    dup_meta = dict(m)
    dup_meta["SHEET"] = sh_no
    dup_meta["FILENAME"] = f"{m.get('FILENAME', 'Sheet')}_copy"
    dup_df = normalize_editor_df(df)
    st.session_state["base_sheets"].append((dict(dup_meta), dup_df.copy()))
    st.session_state["sheets"].append((dict(dup_meta), dup_df.copy()))
    new_idx = len(st.session_state["sheets"]) - 1
    # Copy any per-symbol size/position overrides from the cloned sheet
    adjs = st.session_state.get("symbol_adjustments", {})
    for (s_id, rid, st_p, en_p), cfg in list(adjs.items()):
        if s_id == idx:
            adjs[(new_idx, rid, st_p, en_p)] = dict(cfg)
    st.session_state["selected_sheet_idx"] = new_idx
    st.session_state["prev_sheet_idx"] = new_idx
    st.session_state.setdefault("_undo_stack", {})[new_idx] = []
    st.session_state["data_version"] += 1
    st.session_state["_vc_workflow_context_active"] = False
    _refresh_undo_checkpoint()


def _delete_sheet(idx: int) -> bool:
    """Delete the sheet at idx (keeps at least 1 sheet) and re-index symbol_adjustments & _undo_stack."""
    sheets = st.session_state.get("sheets", [])
    if len(sheets) <= 1 or not (0 <= idx < len(sheets)):
        return False

    _push_global_undo()
    st.session_state["base_sheets"] = [(dict(m), normalize_editor_df(df)) for m, df in sheets]
    base_sheets = st.session_state["base_sheets"]

    sheets.pop(idx)
    if 0 <= idx < len(base_sheets):
        base_sheets.pop(idx)

    old_adjs = st.session_state.get("symbol_adjustments", {})
    new_adjs = {}
    for (s_id, rid, st_p, en_p), cfg in old_adjs.items():
        if s_id == idx:
            continue
        new_s_id = s_id - 1 if s_id > idx else s_id
        new_adjs[(new_s_id, rid, st_p, en_p)] = dict(cfg)
    st.session_state["symbol_adjustments"] = new_adjs

    old_undo = st.session_state.get("_undo_stack", {})
    new_undo = {}
    for s_id, stack in old_undo.items():
        if s_id == idx:
            continue
        new_s_id = s_id - 1 if s_id > idx else s_id
        new_undo[new_s_id] = stack
    st.session_state["_undo_stack"] = new_undo

    new_sel = max(0, min(idx, len(sheets) - 1))
    st.session_state["selected_sheet_idx"] = new_sel
    st.session_state["prev_sheet_idx"] = new_sel
    st.session_state["active_row_id"] = "ALL"
    st.session_state["prev_row_filter"] = "ALL"
    st.session_state["data_version"] += 1
    _refresh_undo_checkpoint()
    return True


def _apply_common_cable_detail(
    df: pd.DataFrame,
    row_id: str,
    start: int,
    end: int,
    cable_detail: str,
    target_field: str = "CableDetail",
) -> pd.DataFrame:
    """Assign one common CableDetail (below) or TopCable (above) to row_id across [start..end].

    Automatically creates the target row or fills uncovered pins in [start..end] with SP
    when a newly added row only has pins 1-2 seeded or has unpopulated pin gaps.
    """
    norm = normalize_editor_df(df)
    r_clean = str(row_id or "").strip() or "A"
    s = int(min(start, end))
    e = int(max(start, end))
    cb_text = str(cable_detail or "").strip()
    field_name = target_field if target_field in ("TopCable", "GroupHeader", "CableDetail") else "CableDetail"

    row_order: List[str] = []
    for rid in norm["RowID"]:
        if rid and rid not in row_order:
            row_order.append(rid)

    matched_rid = next((rid for rid in row_order if rid.upper() == r_clean.upper()), None)
    if matched_rid is not None:
        r_clean = matched_rid
    else:
        if not cb_text:
            return norm
        row_order = _insert_row_id_in_order(row_order, r_clean, replace_slot_blank=True)

    target_rows = norm[norm["RowID"] == r_clean]
    out_rows: List[Dict] = []
    covered_pins = set()

    for _, r in target_rows.iterrows():
        if pd.isna(r["Start"]):
            if not cb_text:
                out_rows.append(r.to_dict())
            continue
        rs = int(r["Start"])
        re_p = int(r["End"]) if pd.notna(r["End"]) else rs
        if re_p < s or rs > e:
            out_rows.append(r.to_dict())
            continue
        is_blank_gap = _is_blank_entry(r_clean, rs, re_p, r.get("Function", ""), r.get("Symbol", ""))
        if rs < s:
            left = r.to_dict()
            left["Start"] = rs
            left["End"] = s - 1
            out_rows.append(left)
        ov_s, ov_e = max(rs, s), min(re_p, e)
        if is_blank_gap and cb_text:
            out_rows.append({
                "RowID": r_clean,
                "Start": ov_s,
                "End": ov_e,
                "Function": "SP",
                "GroupHeader": cb_text if field_name == "GroupHeader" else "",
                "TopCable": cb_text if field_name == "TopCable" else "",
                "Looped": False,
                "CableDetail": cb_text if field_name == "CableDetail" else "",
                "Symbol": "",
            })
            covered_pins.update(range(ov_s, ov_e + 1))
        else:
            mid = r.to_dict()
            mid["Start"] = ov_s
            mid["End"] = ov_e
            mid[field_name] = cb_text
            out_rows.append(mid)
            if not is_blank_gap:
                covered_pins.update(range(ov_s, ov_e + 1))
        if re_p > e:
            right = r.to_dict()
            right["Start"] = e + 1
            right["End"] = re_p
            out_rows.append(right)

    # Auto-fill any uncovered pins in [s..e] (e.g., pins 3-6 after +Row seeded only 1-2)
    if cb_text:
        missing_pins = [p for p in range(s, e + 1) if p not in covered_pins]
        if missing_pins:
            seg_s = seg_e = missing_pins[0]
            missing_spans = []
            for p in missing_pins[1:]:
                if p == seg_e + 1:
                    seg_e = p
                else:
                    missing_spans.append((seg_s, seg_e))
                    seg_s = seg_e = p
            missing_spans.append((seg_s, seg_e))
            for ms, me in missing_spans:
                out_rows.append({
                    "RowID": r_clean,
                    "Start": ms,
                    "End": me,
                    "Function": "SP",
                    "GroupHeader": cb_text if field_name == "GroupHeader" else "",
                    "TopCable": cb_text if field_name == "TopCable" else "",
                    "Looped": False,
                    "CableDetail": cb_text if field_name == "CableDetail" else "",
                    "Symbol": "",
                })

    out_rows.sort(key=lambda rec: (10**9 if pd.isna(rec.get("Start")) else int(rec["Start"])))

    # Coalesce adjacent plain SP entries inside [s..e] (e.g., 1-2 SP + 3-6 SP -> 1-6 SP)
    merged_rows: List[Dict] = []
    for rec in out_rows:
        if (
            merged_rows
            and not pd.isna(rec.get("Start"))
            and not pd.isna(merged_rows[-1].get("Start"))
            and str(rec.get("Function", "")).strip().upper() == "SP"
            and str(merged_rows[-1].get("Function", "")).strip().upper() == "SP"
            and int(rec["Start"]) == int(merged_rows[-1]["End"]) + 1
            and int(merged_rows[-1]["Start"]) >= s
            and int(rec["End"]) <= e
            and not str(rec.get("GroupHeader", "")).strip()
            and not str(merged_rows[-1].get("GroupHeader", "")).strip()
            and not str(rec.get("Symbol", "")).strip()
            and not str(merged_rows[-1].get("Symbol", "")).strip()
            and not bool(rec.get("Looped", False))
            and not bool(merged_rows[-1].get("Looped", False))
            and str(rec.get("TopCable", "")).strip() == str(merged_rows[-1].get("TopCable", "")).strip()
            and str(rec.get("CableDetail", "")).strip() == str(merged_rows[-1].get("CableDetail", "")).strip()
        ):
            merged_rows[-1]["End"] = int(rec["End"])
        else:
            merged_rows.append(rec)

    new_target_df = normalize_editor_df(pd.DataFrame(merged_rows, columns=TERMINAL_COLUMNS))

    chunks = []
    for rid in row_order:
        if rid == r_clean:
            if not new_target_df.empty:
                chunks.append(new_target_df)
        else:
            part = norm[norm["RowID"] == rid]
            if not part.empty:
                chunks.append(part)
    if not chunks:
        return normalize_editor_df(pd.DataFrame(columns=TERMINAL_COLUMNS))
    return normalize_editor_df(pd.concat(chunks, ignore_index=True))


def _apply_split_cable_across_rows(
    df: pd.DataFrame,
    row_1: str,
    start_1: int,
    end_1: int,
    row_2: str,
    start_2: int,
    end_2: int,
    cable_detail: str,
    target_field: str = "CableDetail",
) -> pd.DataFrame:
    """Assign one split cable across two rows (e.g., Row A 21–30 and Row B 1–14) so ★ continuity markers appear automatically."""
    cb_clean = str(cable_detail or "").strip()
    cur = _apply_common_cable_detail(df, row_1, int(start_1), int(end_1), cb_clean, target_field=target_field)
    cur = _apply_common_cable_detail(cur, row_2, int(start_2), int(end_2), cb_clean, target_field=target_field)
    return cur


def _apply_repeated_symbols(
    df: pd.DataFrame,
    row_id: str,
    start: int,
    count: int,
    pins_per_symbol: int,
    symbol_name: str,
    func_prefix: str = "",
    cable_detail: str = "",
    top_cable: str = "",
    group_header: str = "",
    looped: bool = False,
) -> pd.DataFrame:
    """Place the same symbol continuously across `count` consecutive slots starting at `start`."""
    cur = normalize_editor_df(df)
    r_clean = str(row_id or "").strip() or "A"
    s = int(max(1, start))
    cnt = int(max(1, count))
    step = int(max(1, pins_per_symbol))
    sym = str(symbol_name or "").strip().upper()
    fn_base = str(func_prefix or "").strip().replace("\\n", "\n")

    for i in range(cnt):
        slot_s = s + i * step
        slot_e = slot_s + step - 1
        entry = {
            "Function": fn_base,
            "GroupHeader": str(group_header or "").strip().replace("\\n", "\n"),
            "TopCable": str(top_cable or "").strip().replace("\\n", "\n"),
            "Looped": bool(looped),
            "CableDetail": str(cable_detail or "").strip(),
            "Symbol": sym,
        }
        cur = _apply_terminal_range_mutation(cur, r_clean, slot_s, slot_e, mode="allot", new_entry=entry)
    return cur


MAX_UNDO_STEPS = 25


def _capture_workspace_state(
    override_sheet: Optional[Tuple[int, Dict[str, str], pd.DataFrame]] = None,
) -> Dict:
    """Capture a complete deep snapshot of the editable workspace state."""
    sheets_copy = [
        (dict(m), normalize_editor_df(df))
        for m, df in st.session_state.get("sheets", [])
    ]
    if override_sheet is not None:
        o_idx, o_meta, o_df = override_sheet
        if 0 <= o_idx < len(sheets_copy):
            sheets_copy[o_idx] = (dict(o_meta), normalize_editor_df(o_df))
    return {
        "sheets": sheets_copy,
        "alterations": normalize_alterations_df(st.session_state.get("alterations")),
        "symbol_adjustments": {
            k: dict(v) for k, v in st.session_state.get("symbol_adjustments", {}).items()
        },
        "symbol_scale": round(float(st.session_state.get("symbol_scale", 1.35)), 3),
        "symbol_placement": str(st.session_state.get("symbol_placement", "replace")),
        "symbol_ink_mode": str(st.session_state.get("symbol_ink_mode", "dark_crisp")),
        "show_symbol_pin_nums": bool(st.session_state.get("show_symbol_pin_nums", False)),
        "group_style": str(st.session_state.get("group_style", "detached_bracket")),
        "selected_sheet_idx": int(st.session_state.get("selected_sheet_idx", 0)),
    }


def _workspace_state_fingerprint(snap: Dict) -> str:
    """Deterministic fingerprint of editable workspace state (excludes sheet navigation index)."""
    alts_clean = extract_clean_alterations(snap.get("alterations"))
    return _sheets_fingerprint(
        snap.get("sheets", []),
        alterations=alts_clean,
        extra_parts=(
            _adjustments_fingerprint(snap.get("symbol_adjustments")),
            round(float(snap.get("symbol_scale", 1.35)), 3),
            str(snap.get("symbol_placement", "replace")),
            str(snap.get("symbol_ink_mode", "dark_crisp")),
            bool(snap.get("show_symbol_pin_nums", False)),
            str(snap.get("group_style", "detached_bracket")),
        ),
    )


def _refresh_undo_checkpoint() -> None:
    """Sync the baseline checkpoint to current workspace state so rerun won't duplicate-push."""
    snap = _capture_workspace_state()
    st.session_state["_last_committed_state"] = (_workspace_state_fingerprint(snap), snap)


def _push_global_undo(
    override_sheet: Optional[Tuple[int, Dict[str, str], pd.DataFrame]] = None,
) -> None:
    """Push a pre-mutation workspace snapshot onto _global_undo_stack (deduplicated)."""
    snap = _capture_workspace_state(override_sheet=override_sheet)
    fp = _workspace_state_fingerprint(snap)
    stack = st.session_state.setdefault("_global_undo_stack", [])
    if stack and stack[-1][0] == fp:
        return
    stack.append((fp, snap))
    if len(stack) > MAX_UNDO_STEPS:
        del stack[:-MAX_UNDO_STEPS]


def _sync_global_undo_checkpoint() -> None:
    """Detect direct widget edits (Excel table cells, Tuner sliders, Title Block, Alterations, Drafting)
    and automatically push the prior committed state onto _global_undo_stack."""
    cur_snap = _capture_workspace_state()
    cur_fp = _workspace_state_fingerprint(cur_snap)
    last_entry = st.session_state.get("_last_committed_state")
    if last_entry is None:
        st.session_state["_last_committed_state"] = (cur_fp, cur_snap)
        return
    last_fp, last_snap = last_entry
    if cur_fp != last_fp:
        stack = st.session_state.setdefault("_global_undo_stack", [])
        if not stack or stack[-1][0] != last_fp:
            stack.append((last_fp, last_snap))
            if len(stack) > MAX_UNDO_STEPS:
                del stack[:-MAX_UNDO_STEPS]
        st.session_state["_last_committed_state"] = (cur_fp, cur_snap)


def _get_global_undo_count() -> int:
    return len(st.session_state.get("_global_undo_stack", []))


def _undo_global() -> bool:
    """Restore the most recent workspace snapshot across all sheets, tables, tunings & metadata."""
    stack = st.session_state.setdefault("_global_undo_stack", [])
    if not stack:
        return False
    prev_fp, prev_snap = stack.pop()
    restored_sheets = [
        (dict(m), normalize_editor_df(df)) for m, df in prev_snap.get("sheets", [])
    ]
    st.session_state["base_sheets"] = [(dict(m), df.copy()) for m, df in restored_sheets]
    st.session_state["sheets"] = [(dict(m), df.copy()) for m, df in restored_sheets]
    restored_alts = normalize_alterations_df(prev_snap.get("alterations"))
    st.session_state["base_alterations"] = restored_alts.copy()
    st.session_state["alterations"] = restored_alts.copy()
    st.session_state["symbol_adjustments"] = {
        k: dict(v) for k, v in prev_snap.get("symbol_adjustments", {}).items()
    }
    st.session_state["symbol_scale"] = float(prev_snap.get("symbol_scale", 1.35))
    st.session_state["symbol_placement"] = str(prev_snap.get("symbol_placement", "replace"))
    st.session_state["symbol_ink_mode"] = str(prev_snap.get("symbol_ink_mode", "dark_crisp"))
    st.session_state["show_symbol_pin_nums"] = bool(prev_snap.get("show_symbol_pin_nums", False))
    st.session_state["group_style"] = str(prev_snap.get("group_style", "detached_bracket"))
    max_idx = max(0, len(restored_sheets) - 1)
    restored_idx = max(0, min(int(prev_snap.get("selected_sheet_idx", 0)), max_idx))
    st.session_state["selected_sheet_idx"] = restored_idx
    st.session_state["prev_sheet_idx"] = restored_idx
    st.session_state["data_version"] = int(st.session_state.get("data_version", 0)) + 1
    st.session_state["undo_version"] = int(st.session_state.get("undo_version", 0)) + 1
    st.session_state["_last_committed_state"] = (prev_fp, prev_snap)
    return True


def _get_undo_count(sheet_idx: int) -> int:
    return _get_global_undo_count()


def _undo_last_mutation(sheet_idx: int) -> bool:
    return _undo_global()


def _commit_df_mutation(
    sheet_idx: int,
    new_meta: Dict[str, str],
    new_df: pd.DataFrame,
    record_undo: bool = True,
    undo_snapshot: Optional[Tuple[Dict[str, str], pd.DataFrame]] = None,
    row_rename_map: Optional[Dict[str, str]] = None,
):
    """Persist programmatic row/circuit edits into both base_sheets and sheets and record global undo."""
    if record_undo and 0 <= sheet_idx < len(st.session_state["sheets"]):
        if undo_snapshot is not None:
            snap_meta, snap_df = undo_snapshot
            _push_global_undo(override_sheet=(sheet_idx, snap_meta, snap_df))
        else:
            _push_global_undo()
    if row_rename_map:
        old_adjs = st.session_state.get("symbol_adjustments", {})
        if old_adjs:
            new_adjs = {}
            for (s_id, rid, st_p, en_p), cfg in old_adjs.items():
                if s_id == sheet_idx and rid in row_rename_map:
                    new_adjs[(s_id, row_rename_map[rid], st_p, en_p)] = dict(cfg)
                else:
                    new_adjs[(s_id, rid, st_p, en_p)] = dict(cfg)
            st.session_state["symbol_adjustments"] = new_adjs
            st.session_state["undo_version"] = int(st.session_state.get("undo_version", 0)) + 1
    norm = normalize_editor_df(new_df)
    st.session_state["base_sheets"][sheet_idx] = (dict(new_meta), norm.copy())
    st.session_state["sheets"][sheet_idx] = (dict(new_meta), norm.copy())
    st.session_state["data_version"] += 1
    _refresh_undo_checkpoint()


SKIPPED_AUTO_ROW_LABELS = {"I"}


def _next_row_label(existing_ids: List[str]) -> str:
    used = {str(x).strip().upper() for x in existing_ids if str(x).strip()} | SKIPPED_AUTO_ROW_LABELS
    for ch in "ABCDEFGHJKLMNOPQRSTUVWXYZ":
        if ch not in used:
            return ch
    n = 1
    while f"R{n}" in used:
        n += 1
    return f"R{n}"


def _natural_row_sort_key(row_id: str) -> Optional[Tuple[int, str, int]]:
    """Return a comparable natural key for standard row labels (A-Z, R1-R99, 1-99), else None."""
    u = str(row_id or "").strip().upper()
    if not u or _is_blank_row_id(u):
        return None
    if len(u) == 1 and "A" <= u <= "Z":
        return (0, "", ord(u) - ord("A"))
    m = re.fullmatch(r"([A-Z]+)(\d+)", u)
    if m:
        return (1, m.group(1), int(m.group(2)))
    if u.isdigit():
        return (2, "", int(u))
    return None


def _format_natural_row_label(family: int, prefix: str, num: int) -> str:
    """Format a natural row label from its (family, prefix, num) tuple."""
    if family == 0:
        if 0 <= num < 26:
            return chr(ord("A") + num)
        return f"R{max(1, num - 25)}"
    if family == 1:
        return f"{prefix}{max(1, num)}"
    return str(max(1, num))


def _step_natural_row_label(label: str, avoid_upper: Optional[set] = None) -> str:
    """Return the next natural label after `label` (e.g., B->C, H->J, R2->R3, 2->3), skipping I and avoid_upper."""
    avoid = set(avoid_upper or set()) | SKIPPED_AUTO_ROW_LABELS
    key = _natural_row_sort_key(label)
    if key is None:
        return _next_row_label(list(avoid))
    fam, pref, num = key
    step = 1
    while True:
        cand = _format_natural_row_label(fam, pref, num + step)
        if cand.upper() not in avoid:
            return cand
        step += 1


def _plan_row_insertion_after(
    row_order: List[str],
    after_row_id: str,
) -> Tuple[str, Dict[str, str]]:
    """Compute (new_row_id, rename_map) when inserting a new row directly after `after_row_id`.

    - Picks the label immediately following `after_row_id` (e.g., inserting after B creates C).
    - Automatically cascades +1 renumbering to subsequent colliding rows (C->D, D->E, ..., G->H),
      leaving BLANK_* placeholders untouched and preserving any non-colliding rows.
    """
    if not row_order or after_row_id not in row_order:
        return _next_row_label(row_order), {}

    anchor_idx = row_order.index(after_row_id)
    before_ids = row_order[: anchor_idx + 1]
    after_ids = row_order[anchor_idx + 1 :]
    used_before = {str(r).strip().upper() for r in before_ids if str(r).strip()}

    # Find nearest natural label at or before anchor_idx
    ref_label = None
    for rid in reversed(before_ids):
        if _natural_row_sort_key(rid) is not None:
            ref_label = rid
            break

    if ref_label is not None:
        new_rid = _step_natural_row_label(ref_label, avoid_upper=used_before)
    else:
        # All preceding rows are blank/custom: derive from first natural row after anchor_idx
        next_nat = next((r for r in after_ids if _natural_row_sort_key(r) is not None), None)
        if next_nat is not None:
            fam, pref, num = _natural_row_sort_key(next_nat)
            cand_num = num - 1 if num > 0 else 0
            cand = _format_natural_row_label(fam, pref, cand_num)
            if cand.upper() in SKIPPED_AUTO_ROW_LABELS and cand_num > 0:
                cand_num -= 1
                cand = _format_natural_row_label(fam, pref, cand_num)
            new_rid = (
                cand
                if (cand.upper() not in used_before and cand.upper() not in SKIPPED_AUTO_ROW_LABELS)
                else _next_row_label(row_order)
            )
        else:
            new_rid = _next_row_label(row_order)

    # Cascade rename any subsequent rows that collide with new_rid or a shifted label
    rename_map: Dict[str, str] = {}
    occupied = set(used_before)
    occupied.add(new_rid.upper())
    for rid in after_ids:
        if _is_blank_row_id(rid):
            continue
        if rid.upper() in occupied:
            shifted = _step_natural_row_label(rid, avoid_upper=occupied)
            rename_map[rid] = shifted
            occupied.add(shifted.upper())
        else:
            occupied.add(rid.upper())

    return new_rid, rename_map


def _insert_row_id_in_order(
    row_order: List[str],
    new_rid: str,
    replace_slot_blank: bool = True,
) -> List[str]:
    """Insert new_rid into its natural position in row_order (e.g., B between A and C).

    If replace_slot_blank is True and a BLANK_* placeholder sits directly in that slot
    (e.g., from Leave Blank on B), reclaim that blank slot in-place instead of leaving
    an extra empty gap.
    """
    out = list(row_order)
    if new_rid in out:
        return out
    new_key = _natural_row_sort_key(new_rid)
    if new_key is None:
        out.append(new_rid)
        return out
    for idx, existing in enumerate(out):
        ex_key = _natural_row_sort_key(existing)
        if ex_key is not None and ex_key[0] == new_key[0] and ex_key[1] == new_key[1] and ex_key[2] > new_key[2]:
            if replace_slot_blank and idx > 0 and _is_blank_row_id(out[idx - 1]):
                out[idx - 1] = new_rid
            else:
                out.insert(idx, new_rid)
            return out
    out.append(new_rid)
    return out


def _reorder_row_id(df: pd.DataFrame, target_row_id: str, direction: int) -> pd.DataFrame:
    """Move all entries belonging to target_row_id up (-1) or down (+1) in RowID display order."""
    norm = normalize_editor_df(df)
    row_order = []
    for rid in norm["RowID"]:
        if rid and rid not in row_order:
            row_order.append(rid)
    if target_row_id not in row_order:
        return norm
    pos = row_order.index(target_row_id)
    new_pos = pos + direction
    if not (0 <= new_pos < len(row_order)):
        return norm
    row_order[pos], row_order[new_pos] = row_order[new_pos], row_order[pos]
    chunks = [norm[norm["RowID"] == rid] for rid in row_order]
    leftovers = norm[~norm["RowID"].isin(row_order)]
    if not leftovers.empty:
        chunks.append(leftovers)
    return pd.concat(chunks, ignore_index=True)


def _sort_bucket_by_start(df_bucket: pd.DataFrame) -> pd.DataFrame:
    """Stably sort entries sharing a single RowID by Start terminal number (NA kept last)."""
    if df_bucket.empty or len(df_bucket) <= 1:
        return df_bucket
    tmp = df_bucket.copy()
    tmp["_sk"] = tmp["Start"].apply(lambda v: 10**9 if pd.isna(v) else int(v))
    tmp = tmp.sort_values("_sk", kind="mergesort").drop(columns=["_sk"])
    return tmp.reset_index(drop=True)


def _group_and_sort_df(df: pd.DataFrame) -> pd.DataFrame:
    """Group matching non-blank RowIDs in order of first appearance & sort each row by Start pin.

    - Preserves standalone whole-row BLANK placeholders in their exact vertical position.
    - Keeps completely empty trailing rows (RowID='', Start=NA) at the bottom so typing isn't lost.
    """
    norm = normalize_editor_df(df)
    if norm.empty:
        return norm

    buckets: List[Tuple[str, List[int]]] = []
    nonblank_bucket_idx: Dict[str, int] = {}
    trailing_empty_idxs: List[int] = []

    for idx, r in norm.iterrows():
        rid = str(r["RowID"] or "").strip()
        is_na = pd.isna(r["Start"])
        if not rid and is_na and not r["Function"] and not r["Symbol"] and not r["CableDetail"] and not r["TopCable"]:
            trailing_empty_idxs.append(idx)
            continue
        if _is_blank_row_id(rid) and is_na:
            buckets.append((rid, [idx]))
            continue
        key = rid.upper() if rid else "__EMPTY_RID__"
        if key in nonblank_bucket_idx:
            buckets[nonblank_bucket_idx[key]][1].append(idx)
        else:
            nonblank_bucket_idx[key] = len(buckets)
            buckets.append((rid, [idx]))

    chunks = []
    for rid, idxs in buckets:
        part = norm.loc[idxs].reset_index(drop=True)
        if rid and not (_is_blank_row_id(rid) and part["Start"].isna().all()):
            part = _sort_bucket_by_start(part)
        chunks.append(part)
    if trailing_empty_idxs:
        chunks.append(norm.loc[trailing_empty_idxs].reset_index(drop=True))
    if not chunks:
        return normalize_editor_df(pd.DataFrame(columns=TERMINAL_COLUMNS))
    return normalize_editor_df(pd.concat(chunks, ignore_index=True))


def _insert_new_row_after(
    df: pd.DataFrame,
    new_rid: Optional[str] = None,
    after_row_id: Optional[str] = None,
    return_details: bool = False,
):
    """Insert a seeded new rack row directly after after_row_id with automatic subsequent row renumbering.

    - When after_row_id is given (e.g., 'B'), the new row takes the next label ('C') and subsequent
      colliding rows automatically shift forward (C->D, D->E, ..., G->H).
    - When after_row_id is None (All Rows active), inserts new_rid into its natural slot.
    """
    norm = normalize_editor_df(df)
    row_order = []
    for rid in norm["RowID"]:
        if rid and rid not in row_order:
            row_order.append(rid)

    rename_map: Dict[str, str] = {}
    if after_row_id and after_row_id in row_order:
        actual_new_rid, rename_map = _plan_row_insertion_after(row_order, after_row_id)
    else:
        actual_new_rid = new_rid or _next_row_label(row_order)

    seed_pins = 30
    seed = pd.DataFrame([
        {
            "RowID": actual_new_rid,
            "Start": pd.NA,
            "End": pd.NA,
            "Function": "",
            "GroupHeader": "",
            "TopCable": "",
            "Looped": False,
            "CableDetail": "",
            "Symbol": "",
        }
        for _ in range(seed_pins)
    ])

    if norm.empty:
        res_df = normalize_editor_df(seed)
        return (res_df, actual_new_rid, rename_map) if return_details else res_df

    if not after_row_id or after_row_id not in row_order:
        new_order = _insert_row_id_in_order(row_order, actual_new_rid, replace_slot_blank=True)
        grouped = _group_and_sort_df(norm)
        chunks = []
        for rid in new_order:
            if rid == actual_new_rid:
                chunks.append(seed)
            else:
                part = grouped[grouped["RowID"] == rid]
                if not part.empty:
                    chunks.append(part)
        res_df = normalize_editor_df(pd.concat(chunks, ignore_index=True))
        return (res_df, actual_new_rid, rename_map) if return_details else res_df

    grouped = _group_and_sort_df(norm)
    chunks = []
    inserted = False
    seg_start = 0
    n_rows = len(grouped)
    while seg_start < n_rows:
        seg_rid = grouped.iloc[seg_start]["RowID"]
        seg_end = seg_start + 1
        if not (_is_blank_row_id(seg_rid) and pd.isna(grouped.iloc[seg_start]["Start"])):
            while seg_end < n_rows and grouped.iloc[seg_end]["RowID"] == seg_rid:
                seg_end += 1
        seg_df = grouped.iloc[seg_start:seg_end].copy()
        if inserted and seg_rid in rename_map:
            seg_df["RowID"] = rename_map[seg_rid]
        chunks.append(seg_df)
        if seg_rid == after_row_id and not inserted:
            chunks.append(seed)
            inserted = True
        seg_start = seg_end
    if not inserted:
        chunks.append(seed)
    res_df = normalize_editor_df(pd.concat(chunks, ignore_index=True))
    return (res_df, actual_new_rid, rename_map) if return_details else res_df


def _is_truthy_checkbox(val) -> bool:
    """Safely parse checkbox cell values from st.data_editor (handles None, pd.NA, np.bool_)."""
    if val is None:
        return False
    try:
        if pd.isna(val):
            return False
    except Exception:
        pass
    if isinstance(val, bool):
        return val
    if hasattr(val, "item"):
        try:
            return bool(val.item())
        except Exception:
            pass
    return str(val).strip().upper() in {"TRUE", "1", "YES", "Y"}


def _format_row_ref(rec: Dict) -> str:
    ref_rid = str(rec.get("RowID", "") or "").strip()
    ref_s = rec.get("Start")
    ref_e = rec.get("End")
    if ref_rid and not pd.isna(ref_s):
        e_disp = int(ref_e) if not pd.isna(ref_e) else int(ref_s)
        return f"Row {ref_rid} [{int(ref_s)}–{e_disp}]"
    if ref_rid:
        return f"Row {ref_rid}"
    return "row"


def _blank_template_for_ref(row_dict: Dict) -> Dict:
    r_rid = str(row_dict.get("RowID", "") or "").strip()
    if not r_rid or _is_blank_row_id(r_rid):
        new_rid = ""
        new_cable = ""
    else:
        new_rid = r_rid
        new_cable = str(row_dict.get("CableDetail", "") or "")
    return {
        "RowID": new_rid,
        "Start": pd.NA,
        "End": pd.NA,
        "Function": "",
        "GroupHeader": "",
        "TopCable": "",
        "Looped": False,
        "CableDetail": new_cable,
        "Symbol": "",
    }


ROW_ACTION_OPTIONS = ["—", "Insert Above", "Insert Below", "Delete Row"]


def _apply_row_action(
    df: pd.DataFrame,
    actions: List[Tuple[int, str]],
) -> Tuple[pd.DataFrame, str]:
    """Apply clean dropdown row actions (Insert Above, Insert Below, Delete Row) safely.

    - Preserves concurrent cell edits made in the same rerun before selecting an action.
    - Inserted lines inherit RowID and CableDetail from the reference row (unless blank/empty RowID).
    """
    norm = normalize_editor_df(df)
    n = len(norm)
    action_map: Dict[int, str] = {}
    for pos, act in (actions or []):
        p = int(pos)
        a_clean = str(act or "").strip()
        if 0 <= p < n and a_clean in {"Insert Above", "Insert Below", "Delete Row"}:
            action_map[p] = a_clean
    if not action_map:
        return norm, ""

    rows_list = [norm.iloc[i].to_dict() for i in range(n)]
    out_rows: List[Dict] = []
    notes: List[str] = []

    for i, row_dict in enumerate(rows_list):
        act = action_map.get(i, "—")
        ref_lbl = _format_row_ref(row_dict)
        if act == "Insert Above":
            out_rows.append(_blank_template_for_ref(row_dict))
            out_rows.append(row_dict)
            notes.append(f"Inserted row above {ref_lbl}")
        elif act == "Insert Below":
            out_rows.append(row_dict)
            out_rows.append(_blank_template_for_ref(row_dict))
            notes.append(f"Inserted row below {ref_lbl}")
        elif act == "Delete Row":
            notes.append(f"Deleted {ref_lbl}")
        else:
            out_rows.append(row_dict)

    summary = notes[0] if len(notes) == 1 else f"Applied {len(notes)} row actions"
    return normalize_editor_df(pd.DataFrame(out_rows, columns=TERMINAL_COLUMNS)), summary


def _append_editable_line(
    full_df: pd.DataFrame,
    active_filter: str,
) -> pd.DataFrame:
    """Append a fresh editable line via the matrix '+ Add' toolbar button (handles empty sheets)."""
    norm = normalize_editor_df(full_df)
    if active_filter != "ALL":
        sub = norm[norm["RowID"] == active_filter].reset_index(drop=True)
        cable_hint = str(sub.iloc[-1]["CableDetail"]) if not sub.empty else ""
        new_row = pd.DataFrame([{
            "RowID": active_filter,
            "Start": pd.NA,
            "End": pd.NA,
            "Function": "",
            "GroupHeader": "",
            "TopCable": "",
            "Looped": False,
            "CableDetail": cable_hint,
            "Symbol": "",
        }])
        sub_updated = normalize_editor_df(pd.concat([sub, new_row], ignore_index=True))
        return _merge_row_edits(norm, active_filter, sub_updated, sort_by_start=False)

    # All Rows active
    if norm.empty:
        seed_row = pd.DataFrame([{
            "RowID": "A",
            "Start": pd.NA,
            "End": pd.NA,
            "Function": "",
            "GroupHeader": "",
            "TopCable": "",
            "Looped": False,
            "CableDetail": "",
            "Symbol": "",
        }])
        return normalize_editor_df(seed_row)

    last_nonblank_rid = ""
    last_cable = ""
    for i in range(len(norm) - 1, -1, -1):
        rid = str(norm.iloc[i]["RowID"] or "").strip()
        if rid and not _is_blank_row_id(rid):
            last_nonblank_rid = rid
            last_cable = str(norm.iloc[i]["CableDetail"] or "")
            break
    new_row = pd.DataFrame([{
        "RowID": last_nonblank_rid or "A",
        "Start": pd.NA,
        "End": pd.NA,
        "Function": "",
        "GroupHeader": "",
        "TopCable": "",
        "Looped": False,
        "CableDetail": last_cable,
        "Symbol": "",
    }])
    return normalize_editor_df(pd.concat([norm, new_row], ignore_index=True))


def _insert_entries_below(df: pd.DataFrame, insert_positions: List[int]) -> Tuple[pd.DataFrame, str]:
    """Insert a fresh editable row directly below each specified 0-based index inside df.

    - Normal rows (e.g., Row A [3–4]) inherit RowID and CableDetail so the new line stays
      inside that exact row and cable group while Start/End/Function/Symbol are blank for typing.
    - Standalone BLANK_* placeholder rows insert an empty untyped row directly beneath them.
    """
    norm = normalize_editor_df(df)
    rows_list = [norm.iloc[i].to_dict() for i in range(len(norm))]
    valid_positions = sorted({int(p) for p in insert_positions if 0 <= int(p) < len(rows_list)}, reverse=True)
    if not valid_positions:
        return norm, ""

    first_ref = rows_list[valid_positions[-1]]
    ref_rid = str(first_ref.get("RowID", "") or "").strip()
    ref_s = first_ref.get("Start")
    ref_e = first_ref.get("End")
    if ref_rid and not pd.isna(ref_s):
        e_disp = int(ref_e) if not pd.isna(ref_e) else int(ref_s)
        ref_lbl = f"Row {ref_rid} [{int(ref_s)}–{e_disp}]"
    elif ref_rid:
        ref_lbl = f"Row {ref_rid}"
    else:
        ref_lbl = "selected row"

    for pos in valid_positions:
        ref = rows_list[pos]
        r_rid = str(ref.get("RowID", "") or "").strip()
        if not r_rid or _is_blank_row_id(r_rid):
            new_rid = ""
            new_cable = ""
        else:
            new_rid = r_rid
            new_cable = str(ref.get("CableDetail", "") or "")
        rows_list.insert(
            pos + 1,
            {
                "RowID": new_rid,
                "Start": pd.NA,
                "End": pd.NA,
                "Function": "",
                "GroupHeader": "",
                "TopCable": "",
                "Looped": False,
                "CableDetail": new_cable,
                "Symbol": "",
            },
        )

    return normalize_editor_df(pd.DataFrame(rows_list, columns=TERMINAL_COLUMNS)), ref_lbl


def _merge_row_edits(
    full_df: pd.DataFrame,
    focus_row: str,
    edited_sub_df: pd.DataFrame,
    sort_by_start: bool = False,
) -> pd.DataFrame:
    """Merge edits made to a single filtered RowID back into its exact vertical slot.

    Keeps in-progress rows exactly where inserted when sort_by_start=False (so a newly inserted
    blank row below A [3–4] does not jump to the bottom of Row A while typing).
    """
    full_norm = normalize_editor_df(full_df)
    sub_norm = normalize_editor_df(edited_sub_df)
    # Any newly added row with blank RowID inherits focus_row
    sub_norm["RowID"] = sub_norm["RowID"].apply(lambda v: v if str(v).strip() else focus_row)
    if sort_by_start and not _is_blank_row_id(focus_row):
        sub_norm = _sort_bucket_by_start(sub_norm)

    # Preserve physical RowID ordering while replacing focus_row rows in place
    row_order = []
    for rid in full_norm["RowID"]:
        if rid and rid not in row_order:
            row_order.append(rid)
    if focus_row not in row_order:
        row_order.append(focus_row)

    chunks = []
    for rid in row_order:
        if rid == focus_row:
            if not sub_norm.empty:
                chunks.append(sub_norm)
        else:
            part = full_norm[full_norm["RowID"] == rid]
            if not part.empty:
                chunks.append(part)
    if not chunks:
        return normalize_editor_df(pd.DataFrame(columns=TERMINAL_COLUMNS))
    return normalize_editor_df(pd.concat(chunks, ignore_index=True))


def _commit_active_edits_to_base(sheet_idx: int):
    """Sync live edits (grouped by RowID & sorted by Start) into base_sheets before switching views."""
    if 0 <= sheet_idx < len(st.session_state["sheets"]):
        m_cur, df_cur = st.session_state["sheets"][sheet_idx]
        sorted_df = _group_and_sort_df(df_cur)
        st.session_state["base_sheets"][sheet_idx] = (dict(m_cur), sorted_df.copy())
        st.session_state["sheets"][sheet_idx] = (dict(m_cur), sorted_df.copy())
        st.session_state["data_version"] = int(st.session_state.get("data_version", 0)) + 1


def _replace_row_with_blank_space(df: pd.DataFrame, target_row_id: str, keep_label: bool = False) -> Tuple[pd.DataFrame, str]:
    """Replace target_row_id in-place with an empty blank row so rows below do NOT shift upward."""
    norm = normalize_editor_df(df)
    row_order = []
    for rid in norm["RowID"]:
        if rid and rid not in row_order:
            row_order.append(rid)
    if target_row_id not in row_order:
        return norm, target_row_id

    blank_rid = target_row_id if keep_label else _next_blank_row_id(row_order)
    blank_rec = pd.DataFrame([{
        "RowID": blank_rid,
        "Start": pd.NA,
        "End": pd.NA,
        "Function": "BLANK",
        "GroupHeader": "",
        "TopCable": "",
        "Looped": False,
        "CableDetail": "",
        "Symbol": "",
    }])

    chunks = []
    for rid in row_order:
        if rid == target_row_id:
            chunks.append(blank_rec)
        else:
            part = norm[norm["RowID"] == rid]
            if not part.empty:
                chunks.append(part)
    if not chunks:
        return normalize_editor_df(blank_rec), blank_rid
    return normalize_editor_df(pd.concat(chunks, ignore_index=True)), blank_rid


def _insert_blank_row_space(df: pd.DataFrame, after_row_id: Optional[str] = None) -> Tuple[pd.DataFrame, str]:
    """Insert a completely blank horizontal row space (after after_row_id, or at the bottom)."""
    norm = normalize_editor_df(df)
    row_order = []
    for rid in norm["RowID"]:
        if rid and rid not in row_order:
            row_order.append(rid)

    blank_rid = _next_blank_row_id(row_order)
    blank_rec = pd.DataFrame([{
        "RowID": blank_rid,
        "Start": pd.NA,
        "End": pd.NA,
        "Function": "BLANK",
        "GroupHeader": "",
        "TopCable": "",
        "Looped": False,
        "CableDetail": "",
        "Symbol": "",
    }])

    if not row_order or not after_row_id or after_row_id not in row_order:
        return normalize_editor_df(pd.concat([norm, blank_rec], ignore_index=True)), blank_rid

    chunks = []
    for rid in row_order:
        part = norm[norm["RowID"] == rid]
        if not part.empty:
            chunks.append(part)
        if rid == after_row_id:
            chunks.append(blank_rec)
    return normalize_editor_df(pd.concat(chunks, ignore_index=True)), blank_rid


def _apply_terminal_range_mutation(
    df: pd.DataFrame,
    row_id: str,
    start: int,
    end: int,
    mode: str = "allot",
    new_entry: Optional[Dict] = None,
) -> pd.DataFrame:
    """Carve [start..end] out of any overlapping/spare ranges in row_id, then allot, blank, or remove.

    - Preserves exact physical RowID ordering across the sheet.
    - Automatically splits broader ranges (e.g., allotting 27-28 inside 25-30 SP yields 25-26 SP,
      27-28 [new], 29-30 SP with zero overlap warnings).
    - mode='allot'  : insert new_entry on [start..end]
    - mode='blank'  : leave [start..end] as blank physical space (Function='BLANK', no pins drawn)
    - mode='remove' : delete pins [start..end] completely (useful for trimming trailing spare pins)
    """
    norm = normalize_editor_df(df)
    r_clean = str(row_id or "").strip() or "A"
    s = int(min(start, end))
    e = int(max(start, end))

    row_order = []
    for rid in norm["RowID"]:
        if rid and rid not in row_order:
            row_order.append(rid)
    matched_rid = next((rid for rid in row_order if rid.upper() == r_clean.upper()), None)
    if matched_rid is not None:
        r_clean = matched_rid
    else:
        row_order = _insert_row_id_in_order(row_order, r_clean, replace_slot_blank=True)

    # Carve [s..e] out of all existing entries in r_clean
    target_rows = norm[norm["RowID"] == r_clean]
    carved: List[Dict] = []
    blank_placeholders: List[Dict] = []
    for _, r in target_rows.iterrows():
        if pd.isna(r["Start"]):
            if mode == "remove":
                carved.append(r.to_dict())
            elif mode == "allot" and not str(r.get("Function", "")).strip() and not str(r.get("Symbol", "")).strip():
                blank_placeholders.append(r.to_dict())
            continue
        rs = int(r["Start"])
        re_p = int(r["End"]) if pd.notna(r["End"]) else rs
        if re_p < s or rs > e:
            carved.append(r.to_dict())
            continue
        # Left remainder before s
        if rs < s:
            left_rec = r.to_dict()
            left_rec["Start"] = rs
            left_rec["End"] = s - 1
            carved.append(left_rec)
        # Right remainder after e
        if re_p > e:
            right_rec = r.to_dict()
            right_rec["Start"] = e + 1
            right_rec["End"] = re_p
            carved.append(right_rec)

    if mode == "allot" and new_entry is not None:
        rec = dict(new_entry)
        rec["RowID"] = r_clean
        rec["Start"] = s
        rec["End"] = e
        carved.append(rec)
        # Consume proportional blank placeholder rows so remaining blank Excel slots stay ready
        consume_n = max(1, e - s + 1)
        if len(blank_placeholders) > consume_n:
            carved.extend(blank_placeholders[consume_n:])
    elif mode == "blank":
        carved.append({
            "RowID": r_clean,
            "Start": s,
            "End": e,
            "Function": "BLANK",
            "GroupHeader": "",
            "TopCable": "",
            "Looped": False,
            "CableDetail": "",
            "Symbol": "",
        })

    # Sort entries inside r_clean by Start terminal number
    carved.sort(key=lambda rec: (10**9 if pd.isna(rec.get("Start")) else int(rec["Start"])))
    new_target_df = normalize_editor_df(pd.DataFrame(carved, columns=TERMINAL_COLUMNS))

    chunks = []
    for rid in row_order:
        if rid == r_clean:
            if not new_target_df.empty:
                chunks.append(new_target_df)
        else:
            part = norm[norm["RowID"] == rid]
            if not part.empty:
                chunks.append(part)
    if not chunks:
        return normalize_editor_df(pd.DataFrame(columns=TERMINAL_COLUMNS))
    return normalize_editor_df(pd.concat(chunks, ignore_index=True))


def _compute_sheet_telemetry(df: pd.DataFrame) -> Tuple[int, int, int, Dict[str, Tuple[int, int, int]]]:
    """Return (row_count, circuit_count, active_pin_count, per_row_summary).

    Preserves newly added rows whose 30 editable rows have blank Start/End so they remain
    selectable in the Rack Row Index and filterable in the editable Excel sheet.
    """
    norm = normalize_editor_df(df)
    clean = sanitize_for_render(norm)
    if norm.empty and clean.empty:
        return 0, 0, 0, {}

    # Seed per_row in exact physical RowID order from normalized editor data
    per_row: Dict[str, Tuple[int, int, int]] = {}
    if not norm.empty:
        for rid_raw in norm["RowID"].tolist():
            rid_s = str(rid_raw or "").strip()
            if rid_s and rid_s not in per_row:
                cnt_raw = int((norm["RowID"] == rid_s).sum())
                per_row[rid_s] = (0, 0, cnt_raw)

    total_pins = 0
    if not clean.empty:
        for rid, grp in clean.groupby("RowID", sort=False):
            pins = set()
            for _, r in grp.iterrows():
                s, e = int(r["Start"]), int(r["End"])
                if _is_blank_entry(rid, s, e, r.get("Function", ""), r.get("Symbol", "")):
                    continue
                if s > 0 and e >= s:
                    pins.update(range(s, e + 1))
            total_pins += len(pins)
            min_p = min(pins) if pins else 0
            max_p = max(pins) if pins else 0
            per_row[str(rid)] = (min_p, max_p, len(grp))
    return len(per_row), len(clean), total_pins, per_row


# ---------------------------------------------------------------------------
# Streamlit UI (Corporate / Academic Research Workbench Architecture)
# ---------------------------------------------------------------------------

def _render_zoomable_preview_image(img_bytes: bytes, zoom_pct: int = 100, caption: str = "", max_vh: int = 74) -> None:
    """Render an A3 preview image at 75%–250% zoom (scroll + mouse drag-to-pan when >100%)."""
    z = max(50, min(300, int(zoom_pct)))
    if z == 100:
        st.image(img_bytes, caption=(caption or None), width="stretch")
        return
    if z < 100:
        pad = max(0.03, (1.0 - z / 100.0) / 2.0)
        _, mid_c, _ = st.columns([pad, 1.0 - 2 * pad, pad])
        with mid_c:
            st.image(img_bytes, caption=(caption or None), width="stretch")
        return

    mime = "image/webp" if (len(img_bytes) >= 12 and img_bytes[:4] == b"RIFF" and img_bytes[8:12] == b"WEBP") else "image/png"
    b64 = base64.b64encode(img_bytes).decode("ascii")
    cap_html = f'<div style="font-size:0.74rem;color:#475569;margin-top:4px;text-align:center;">{caption} · Zoom {z}% (drag or scroll to pan)</div>' if caption else f'<div style="font-size:0.72rem;color:#64748B;margin-top:3px;text-align:right;">Zoom {z}% — drag or scroll to inspect details</div>'
    st.markdown(
        f'<div class="ctr-zoom-viewport" style="width:100%;max-height:{max_vh}vh;overflow:auto;'
        f'border:1px solid #CBD5E1;border-radius:5px;background:#E2E8F0;padding:10px;cursor:grab;">'
        f'<img src="data:{mime};base64,{b64}" draggable="false" '
        f'style="width:{z}%;max-width:none;height:auto;display:block;background:#FFFFFF;'
        f'border:1px solid #94A3B8;box-shadow:0 4px 16px rgba(15,23,42,0.14);border-radius:2px;" />'
        f'</div>{cap_html}',
        unsafe_allow_html=True,
    )


def _vc_render_selectable_table(df_show: pd.DataFrame, key: str, height: int) -> int:
    """Render an interactive single-row-selectable dataframe; returns selected 0-based row index (default 0)."""
    if df_show is None or df_show.empty:
        return 0
    try:
        ev = st.dataframe(
            df_show,
            hide_index=True,
            width="stretch",
            height=height,
            on_select="rerun",
            selection_mode="single-row",
            key=key,
        )
        sel_rows = getattr(getattr(ev, "selection", None), "rows", None)
        if sel_rows:
            idx_pick = int(sel_rows[0])
            if 0 <= idx_pick < len(df_show):
                return idx_pick
    except TypeError:
        st.dataframe(df_show, hide_index=True, width="stretch", height=height)
    return 0


def _vc_build_inline_preview_images(
    meta: Dict[str, str],
    df: pd.DataFrame,
    alterations: List[Dict[str, str]],
    symbol_library: Dict[str, Image.Image],
    auto_match_keys: List[str],
    symbol_placement: str,
    group_style: str,
    symbol_scale: float,
    show_symbol_pin_nums: bool,
    symbol_adjustments: Dict,
    sheet_id: int,
    vc_stamp: Optional[Dict],
) -> List[Image.Image]:
    """Build cached A3 preview images for inline Tab 04 review before signing/approving."""
    fp = _sheets_fingerprint(
        [(meta, df)],
        alterations=alterations,
        extra_parts=(
            "tab04_inline_preview",
            _symbols_fingerprint(symbol_library),
            symbol_placement,
            group_style,
            round(float(symbol_scale), 3),
            bool(show_symbol_pin_nums),
            _adjustments_fingerprint(symbol_adjustments),
            (vc_stamp or {}).get("status", ""),
            (vc_stamp or {}).get("rev", ""),
            (vc_stamp or {}).get("short_hash", ""),
            tuple(sorted((k, (v or {}).get("at", ""), bool((v or {}).get("sig_b64"))) for k, v in ((vc_stamp or {}).get("signatures") or {}).items())),
        ),
    )

    def _build():
        pdf_raw = generate_ctr_pdf(
            [(meta, df)],
            symbol_library,
            alterations=alterations,
            symbol_placement=symbol_placement,
            group_style=group_style,
            auto_match_keys=auto_match_keys,
            symbol_scale=symbol_scale,
            show_symbol_pin_nums=show_symbol_pin_nums,
            symbol_adjustments=symbol_adjustments,
            sheet_ids=[sheet_id],
            vc_stamps=[vc_stamp],
        )
        return render_pdf_preview_bytes(pdf_raw, scale=1.25)

    return _get_cached_artifact("tab04_inline_preview", fp, _build)


def _render_public_qr_verification_view() -> bool:
    """Render a clean mobile-friendly verification card when opened via ?verify=... QR scan.
    Returns True if verification landing view was rendered (short-circuiting main workbench)."""
    try:
        qp = st.query_params
    except Exception:
        return False
    if not qp or "verify" not in qp or st.session_state.get("_exit_verify_mode", False):
        return False

    verify_raw = str(qp.get("verify", "") or "").strip()
    stn_q = str(qp.get("stn", "") or "").strip()
    loc_q = str(qp.get("loc", "") or "").strip()
    drg_q = str(qp.get("drg", "") or "").strip()
    dkey_q = ""
    if "::" in verify_raw:
        dkey_q = verify_raw.upper()
    elif not drg_q:
        drg_q = verify_raw
    sh_q = str(qp.get("sh", "") or "").strip()
    rev_q = str(qp.get("rev", "") or "").strip().upper()
    hash_q = str(qp.get("hash", "") or "").strip().upper()

    if _gas_is_configured():
        st.session_state["_vc_registry_err"] = ""
        res = vc_verify_lookup(
            drg_no=drg_q, sheet_no=sh_q, short_hash=hash_q, rev_hint=rev_q,
            force_remote=True, station=stn_q, location=loc_q, dkey_hint=dkey_q,
        )
        reg_err = st.session_state.get("_vc_registry_err", "")
    else:
        reg, reg_err = vc_load_registry(force_refresh=True, station=stn_q)
        res = vc_verify_lookup(
            drg_no=drg_q, sheet_no=sh_q, short_hash=hash_q, rev_hint=rev_q,
            registry=reg, station=stn_q, location=loc_q, dkey_hint=dkey_q,
        )
    verdict = res["verdict"]

    st.markdown(
        """
        <div class="exec-ribbon">
            <div class="exec-brand-wrap">
                <div class="exec-monogram">CTR</div>
                <div>
                    <div class="exec-title">CTR Studio — Site Drawing Verification</div>
                    <div class="exec-sub">Central Repository Cross-Check (Hash Authenticity)</div>
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if reg_err:
        st.warning(f"Registry connection notice: {reg_err}")

    if verdict in ("VALID_LATEST", "LATEST_FOUND"):
        st.success(f"### ✅ {res['title']}\n{res['detail']}")
    elif verdict == "SUPERSEDED":
        st.error(f"### ⛔ {res['title']}\n{res['detail']}")
    else:
        st.warning(f"### ⚠️ {res['title']}\n{res['detail']}")

    with st.container(border=True):
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**Scanned Sheet Details**")
            if stn_q or loc_q:
                st.write(f"- **Station / Rack:** `{stn_q or '—'}` / `{loc_q or '—'}`")
            if drg_q:
                st.write(f"- **Drawing No:** `{drg_q}`")
            st.write(f"- **Sheet No:** `{sh_q or '—'}`")
            st.write(f"- **Scanned Revision:** `{rev_q or '—'}`")
            st.write(f"- **Scanned Hash:** `{hash_q or '—'}`")
        with c2:
            latest = res.get("latest_rev")
            entry = res.get("entry") or {}
            st.markdown("**Central Approved Record**")
            if latest:
                st.write(f"- **Station / Location:** `{entry.get('station', '—')}` / `{entry.get('location', '—')}`")
                st.write(f"- **Latest Approved Rev:** `{latest.get('rev')}` (`{latest.get('short_hash')}`)")
                if latest.get("checked_by"):
                    st.write(f"- **Checked (SSE):** `{latest.get('checked_by')}` ({str(latest.get('checked_at', ''))[:10]})")
                if latest.get("verified_by"):
                    st.write(f"- **Checked (ASTE/DSTE):** `{latest.get('verified_by')}` ({str(latest.get('verified_at', ''))[:10]})")
                st.write(f"- **Approved (Dy.CSTE/Sr.DSTE):** `{latest.get('approved_by')}` ({latest.get('approved_date')})")
                st.write(f"- **Signature Mode:** `{latest.get('signature_mode', '—')}`")
                st.write(f"- **Particulars:** {latest.get('particulars', '—')}")
            else:
                st.write("No approved revision found in central repository.")

        entry_qr = res.get("entry") or {}
        latest = res.get("latest_rev")
        matched = res.get("matched_rev")
        pw_qr = entry_qr.get("pending_workflow") if isinstance(entry_qr.get("pending_workflow"), dict) else None
        if latest:
            pdf_raw, pdf_fname, src_lbl = _vc_get_verified_pdf_bytes(entry_qr, rev_rec=latest)
            if pdf_raw:
                st.download_button(
                    f"Download Latest Approved A3 PDF ({latest.get('rev')} · {latest.get('short_hash', '')})",
                    data=pdf_raw,
                    file_name=pdf_fname,
                    mime="application/pdf",
                    type="primary",
                    width="stretch",
                    key="qr_dl_latest_verified_pdf",
                )
            elif src_lbl:
                st.caption(f"Verified PDF unavailable: {src_lbl}")
        if verdict == "SUPERSEDED" and matched and (not latest or matched.get("rev") != latest.get("rev")):
            old_raw, old_fname, _ = _vc_get_verified_pdf_bytes(entry_qr, rev_rec=matched)
            if old_raw:
                st.download_button(
                    f"Download Scanned Older Copy ({matched.get('rev')} · {matched.get('short_hash', '')})",
                    data=old_raw,
                    file_name=old_fname,
                    mime="application/pdf",
                    width="stretch",
                    key="qr_dl_matched_old_pdf",
                )
        elif verdict == "PENDING_WORKFLOW" and pw_qr:
            pw_raw, pw_fname, _ = _vc_get_verified_pdf_bytes(entry_qr, pending_wf=pw_qr)
            if pw_raw:
                st.download_button(
                    f"Download Verified In-Progress Page ({pw_qr.get('target_rev', '')} · Under Checking)",
                    data=pw_raw,
                    file_name=pw_fname,
                    mime="application/pdf",
                    width="stretch",
                    key="qr_dl_pending_pdf",
                )

    if st.button("Open Full CTR Studio Workbench", width="stretch"):
        st.session_state["_exit_verify_mode"] = True
        try:
            st.query_params.clear()
        except Exception:
            pass
        st.rerun()
    return True


def main():
    _init_session_state()
    if "active_row_id" not in st.session_state:
        st.session_state["active_row_id"] = "ALL"
    if "prev_row_filter" not in st.session_state:
        st.session_state["prev_row_filter"] = "ALL"
    if "workspace_view" not in st.session_state:
        st.session_state["workspace_view"] = "01 · Schematic Workbench"
    _nav_target = st.session_state.pop("_nav_target_view", None)
    if _nav_target:
        st.session_state["workspace_view"] = _nav_target
        st.session_state["prev_workspace_view"] = _nav_target
        st.session_state["top_view_radio"] = _nav_target
    _section_jump = st.session_state.pop("_vc_section_jump", None)
    if _section_jump:
        st.session_state["vc_section_nav"] = _section_jump
    if "dock_layout" not in st.session_state:
        st.session_state["dock_layout"] = "Canvas Left / Inspector Right"
    if "canvas_zoom_lbl" not in st.session_state:
        st.session_state["canvas_zoom_lbl"] = "100%"
    if "show_left_panel" not in st.session_state:
        st.session_state["show_left_panel"] = True
    if "show_editor_panel" not in st.session_state:
        st.session_state["show_editor_panel"] = True

    # Swiss Academic / Corporate Engineering Design System
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500;600&family=IBM+Plex+Sans:wght@400;500;600;700&family=Source+Serif+4:wght@600;700&display=swap');

        html, body, [class*="css"] {
            font-family: 'IBM Plex Sans', -apple-system, BlinkMacSystemFont, sans-serif;
            color: #111827;
        }
        .stApp {
            background-color: #F4F5F7;
        }
        .block-container {
            padding-top: 0.45rem !important;
            padding-bottom: 1.0rem !important;
            padding-left: 1.1rem !important;
            padding-right: 1.1rem !important;
            max-width: 100% !important;
        }
        header[data-testid="stHeader"] {
            height: 2.0rem;
            background: transparent;
        }

        /* Architectural White Top Ribbon with 3px Oxford-Teal accent rule */
        .exec-ribbon {
            background: #FFFFFF;
            border: 1px solid #DDE2E8;
            border-top: 3px solid #0F3D4C;
            border-radius: 6px;
            padding: 10px 16px;
            margin-bottom: 10px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
        }
        .exec-brand-wrap {
            display: flex;
            align-items: center;
            gap: 12px;
        }
        .exec-monogram {
            width: 34px;
            height: 34px;
            background: #0F3D4C;
            color: #FFFFFF;
            font-family: 'IBM Plex Mono', monospace;
            font-size: 0.78rem;
            font-weight: 600;
            letter-spacing: 0.06em;
            border-radius: 4px;
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .exec-title {
            font-family: 'Source Serif 4', Georgia, serif;
            font-size: 1.12rem;
            font-weight: 700;
            color: #111827;
            line-height: 1.15;
            margin: 0;
        }
        .exec-sub {
            font-size: 0.73rem;
            color: #52606D;
            letter-spacing: 0.01em;
            margin: 1px 0 0 0;
        }
        .exec-breadcrumb {
            font-family: 'IBM Plex Mono', monospace;
            font-size: 0.72rem;
            color: #334E68;
            background: #F0F4F7;
            border: 1px solid #D9E2EC;
            padding: 4px 10px;
            border-radius: 4px;
        }

        /* Disciplined Monochrome / Oxford-Teal Buttons */
        .stButton > button, .stDownloadButton > button {
            border-radius: 5px !important;
            font-family: 'IBM Plex Sans', sans-serif !important;
            font-weight: 500 !important;
            font-size: 0.78rem !important;
            padding: 0.30rem 0.65rem !important;
            border: 1px solid #CBD2D9 !important;
            background-color: #FFFFFF !important;
            color: #1F2933 !important;
            transition: all 0.12s ease !important;
        }
        .stButton > button:hover, .stDownloadButton > button:hover {
            border-color: #0F3D4C !important;
            background-color: #F0F5F7 !important;
            color: #0F3D4C !important;
        }
        .stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"] {
            background-color: #0F3D4C !important;
            border-color: #0F3D4C !important;
            color: #FFFFFF !important;
        }
        .stButton > button[kind="primary"]:hover, .stDownloadButton > button[kind="primary"]:hover {
            background-color: #165366 !important;
            border-color: #165366 !important;
            color: #FFFFFF !important;
        }

        /* 2x2 Workspace View Radio Grid: aligns 04 · Version Control directly beneath 02 · Title Block */
        .st-key-top_view_radio [role="radiogroup"] {
            display: grid !important;
            grid-template-columns: max-content max-content !important;
            column-gap: 18px !important;
            row-gap: 4px !important;
            align-items: center !important;
        }
        .st-key-top_view_radio [role="radiogroup"] > label {
            margin: 0 !important;
            white-space: nowrap !important;
        }

        /* Section Eyebrow Labels */
        .nav-eyebrow {
            font-family: 'IBM Plex Mono', monospace;
            font-size: 0.67rem;
            font-weight: 600;
            letter-spacing: 0.08em;
            text-transform: uppercase;
            color: #616E7C;
            margin-bottom: 6px;
            border-bottom: 1px solid #E4E7EB;
            padding-bottom: 4px;
        }

        /* Drafting Board Dot-Grid & A3 Sheet Shadow */
        .drafting-bar {
            font-family: 'IBM Plex Mono', monospace;
            font-size: 0.72rem;
            color: #475569;
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 4px 2px 0 2px;
        }
        div[data-testid="stImage"] img {
            border: 1px solid #CBD5E1;
            box-shadow: 0 4px 16px rgba(15, 23, 42, 0.09);
            border-radius: 2px;
            background: #FFFFFF;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if _render_public_qr_verification_view():
        return

    # Enable Excel-style drag-to-resize borders on split columns & bordered menu panels
    inject_excel_drag_resizers()

    resolved_sym_dirs = find_permanent_symbols_dirs()
    permanent_symbols = load_permanent_symbols()
    permanent_dxf_symbols = load_permanent_dxf_symbols()
    all_symbols = get_combined_symbols()
    custom_symbol_keys = get_custom_symbol_keys()
    # Strictly use symbols from GitHub Symbol_Library/ (plus any session-uploaded symbols)
    all_symbol_keys = list(custom_symbol_keys)

    # Load MRDL CTR-3 dataset automatically on first launch
    if not st.session_state["sheets"] and st.session_state["data_version"] == 0:
        meta_s, df_s, alts_s = get_sample_mrdl_data()
        _load_sheets_into_state([(meta_s, df_s)], alts_s)

    ver = st.session_state["data_version"]
    u_ver = st.session_state["undo_version"]
    has_sheets = bool(st.session_state["sheets"])
    if has_sheets:
        selected_idx = min(st.session_state["selected_sheet_idx"], len(st.session_state["sheets"]) - 1)
        st.session_state["selected_sheet_idx"] = selected_idx
    else:
        selected_idx = 0

    placement_mode = st.session_state["symbol_placement"]
    group_style = st.session_state["group_style"]

    active_meta = dict(st.session_state["sheets"][selected_idx][0]) if has_sheets else dict(DEFAULT_META)

    # =======================================================================
    # 1. TOP HORIZONTAL ARCHITECTURAL RIBBON (Identity + Views + Export Group)
    # =======================================================================
    rly = active_meta.get("RAILWAY", "E.Co.R.")
    div = active_meta.get("DIVISION", "DIV-KUR")
    stn = active_meta.get("STATION", "STATION")
    sh = active_meta.get("SHEET", "001")
    drg = active_meta.get("DRG_NO", "")

    auth_user = vc_get_current_user()
    show_pending_on_wb = bool(auth_user and st.session_state.get("_vc_workflow_context_active", False))
    vc_registry, vc_registry_err = vc_load_registry(force_refresh=False, station=stn)
    header_stamp = None
    if has_sheets:
        header_stamp = vc_get_sheet_stamp(
            meta=active_meta,
            df=st.session_state["sheets"][selected_idx][1],
            alterations=extract_clean_alterations(st.session_state["alterations"]),
            symbol_placement=st.session_state["symbol_placement"],
            group_style=st.session_state["group_style"],
            symbol_scale=float(st.session_state["symbol_scale"]),
            show_symbol_pin_nums=bool(st.session_state["show_symbol_pin_nums"]),
            symbol_adjustments=st.session_state["symbol_adjustments"],
            sheet_id=selected_idx,
            registry=vc_registry,
            show_stamp=bool(st.session_state.get("vc_show_qr_stamp", True)),
            show_draft_watermark=bool(st.session_state.get("vc_show_draft_watermark", True)),
            include_pending=show_pending_on_wb,
        )
    if header_stamp and header_stamp["status"] == "APPROVED":
        vc_pill_html = (
            f'<span style="background:#DCFCE7;color:#166534;border:1px solid #86EFAC;'
            f'padding:2px 7px;border-radius:4px;font-weight:600;margin-left:8px;">'
            f'✓ APPROVED · {header_stamp["rev"]} · {header_stamp["short_hash"]}</span>'
        )
    elif header_stamp and header_stamp["status"] == "PENDING_ASTE":
        vc_pill_html = (
            f'<span style="background:#DBEAFE;color:#1E40AF;border:1px solid #93C5FD;'
            f'padding:2px 7px;border-radius:4px;font-weight:600;margin-left:8px;">'
            f'◔ SSE CHECKED · PENDING ASTE/DSTE · {header_stamp["rev"]}</span>'
        )
    elif header_stamp and header_stamp["status"] == "PENDING_APPROVAL":
        vc_pill_html = (
            f'<span style="background:#EDE9FE;color:#5B21B6;border:1px solid #C4B5FD;'
            f'padding:2px 7px;border-radius:4px;font-weight:600;margin-left:8px;">'
            f'◕ ASTE/DSTE CHECKED · PENDING DY.CSTE/SR.DSTE · {header_stamp["rev"]}</span>'
        )
    elif header_stamp and header_stamp["status"] == "RETURNED":
        vc_pill_html = (
            f'<span style="background:#FFEDD5;color:#9A3412;border:1px solid #FDBA74;'
            f'padding:2px 7px;border-radius:4px;font-weight:600;margin-left:8px;">'
            f'↩ RETURNED TO SSE · {header_stamp["rev"]}</span>'
        )
    elif header_stamp and header_stamp["status"] == "SUPERSEDED":
        vc_pill_html = (
            f'<span style="background:#FEE2E2;color:#991B1B;border:1px solid #FCA5A5;'
            f'padding:2px 7px;border-radius:4px;font-weight:600;margin-left:8px;">'
            f'⚠ SUPERSEDED · {header_stamp["rev"]} → {header_stamp["latest_rev"]}</span>'
        )
    elif header_stamp:
        vc_pill_html = (
            f'<span style="background:#FEF3C7;color:#92400E;border:1px solid #FCD34D;'
            f'padding:2px 7px;border-radius:4px;font-weight:600;margin-left:8px;">'
            f'● DRAFT · {header_stamp["short_hash"]}</span>'
        )
    else:
        vc_pill_html = ""

    user_chip_html = (
        f'<span style="background:#E0F2FE;color:#0F3D4C;border:1px solid #BAE6FD;'
        f'padding:2px 7px;border-radius:4px;font-weight:600;margin-left:8px;">'
        f'{auth_user["designation"]}</span>'
        if auth_user else ""
    )

    st.markdown(
        f"""
        <div class="exec-ribbon">
            <div class="exec-brand-wrap">
                <div class="exec-monogram">CTR</div>
                <div>
                    <div class="exec-title">CTR Studio</div>
                    <div class="exec-sub">Signaling Termination &amp; Rack Documentation Workbench</div>
                </div>
            </div>
            <div class="exec-breadcrumb">
                {rly} / {div} / {stn} &nbsp;›&nbsp; {drg} &nbsp;·&nbsp; SH-{sh} &nbsp;·&nbsp; ISO A3{vc_pill_html}{user_chip_html}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Horizontal Command Strip (export controls mount into exp_col_slot AFTER editors commit,
    # guaranteeing zero 1-edit-stale downloads while keeping the exact top toolbar position!)
    div_pending_wf = vc_get_division_pending_queue(vc_registry)
    div_pending_sigs = vc_get_division_pending_signatures(vc_registry)
    pending_counts = vc_summarize_pending_counts(div_pending_wf, div_pending_sigs)
    my_pending_wf, my_pending_sigs = vc_get_personal_pending_items(
        auth_user, div_pending_wf, div_pending_sigs, tray_mode="Pending With Me"
    )
    my_pending_total = len(my_pending_wf) + len(my_pending_sigs)

    cmd_box = st.container(border=True)
    with cmd_box:
        tog_col, nav_col, exp_col = st.columns([0.75, 2.85, 3.15], vertical_alignment="center")
        with tog_col:
            panel_btn_lbl = "◀ Hide Panel" if st.session_state["show_left_panel"] else "▶ Options"
            if st.button(
                panel_btn_lbl,
                width="stretch",
                help="Collapse or expand the left options panel to give more space to the drawing preview and editor",
                key="btn_toggle_left_panel",
            ):
                _commit_active_edits_to_base(selected_idx)
                st.session_state["show_left_panel"] = not st.session_state["show_left_panel"]
                _trigger_js_resize_clear("_ctrClearColOverrides")
                st.rerun()
        with nav_col:
            view_options = [
                "01 · Schematic Workbench",
                "02 · Title Block & Revisions",
                "03 · Symbol Repository",
                "04 · Version Control & Verify",
            ]
            cur_v_idx = view_options.index(st.session_state["workspace_view"]) if st.session_state["workspace_view"] in view_options else 0
            view_choice = st.radio(
                "Workspace View",
                options=view_options,
                index=cur_v_idx,
                format_func=lambda v: (
                    f"{v} ({my_pending_total})"
                    if (v == "04 · Version Control & Verify" and auth_user and my_pending_total > 0)
                    else v
                ),
                horizontal=True,
                label_visibility="collapsed",
                key="top_view_radio",
            )
            if view_choice != st.session_state["prev_workspace_view"]:
                # Commit active table/alteration edits cleanly before leaving view
                if st.session_state["prev_workspace_view"] == "01 · Schematic Workbench":
                    _commit_active_edits_to_base(selected_idx)
                elif st.session_state["prev_workspace_view"] == "02 · Title Block & Revisions":
                    st.session_state["base_alterations"] = normalize_alterations_df(st.session_state["alterations"])
                st.session_state["prev_workspace_view"] = view_choice
            st.session_state["workspace_view"] = view_choice

        exp_col_slot = exp_col.container()

    # Personal Pending Alert Strip — visible ONLY when signed in AND that user has items waiting on their own desk
    if auth_user and my_pending_total > 0 and st.session_state["workspace_view"] != "04 · Version Control & Verify":
        parts_my = []
        if len(my_pending_wf) > 0:
            wf_word = "returned to you" if auth_user["role"] == "SSE" else "awaiting your action"
            parts_my.append(f"**{len(my_pending_wf)}** {wf_word}")
        if len(my_pending_sigs) > 0:
            parts_my.append(f"**{len(my_pending_sigs)}** signed PDF upload(s)")
        with st.container(border=True):
            al_txt, al_btn = st.columns([4.1, 1.0], vertical_alignment="center")
            al_txt.markdown(
                f"🔔 Pending with **{auth_user['designation']}**: " + " · ".join(parts_my)
            )
            if al_btn.button("Open My Desk →", type="primary", width="stretch", key="btn_alert_open_inbox"):
                if st.session_state["workspace_view"] == "01 · Schematic Workbench" and has_sheets:
                    _commit_active_edits_to_base(selected_idx)
                elif st.session_state["workspace_view"] == "02 · Title Block & Revisions":
                    st.session_state["base_alterations"] = normalize_alterations_df(st.session_state["alterations"])
                st.session_state["_nav_target_view"] = "04 · Version Control & Verify"
                st.session_state["_vc_section_jump"] = "2 · Approve & Sign Desk"
                st.session_state["_vc_inbox_expanded"] = True
                st.rerun()

    if not has_sheets:
        st.info("Click **Reset** above to load the sample CTR-3 sheet or import an Excel file.")
        return

    _, base_df = st.session_state["base_sheets"][selected_idx]
    meta = dict(st.session_state["sheets"][selected_idx][0])
    current_live_df = st.session_state["sheets"][selected_idx][1]
    alt_records = extract_clean_alterations(st.session_state["alterations"])

    # Compute initial telemetry and validation for Left Navigator selectors
    row_count, circuit_count, active_pin_count, per_row_info = _compute_sheet_telemetry(current_live_df)
    row_ids_present = list(per_row_info.keys())
    pins_n = int(meta.get("PINS_PER_ROW", 36) or 36)

    # =======================================================================
    # 2. COLLAPSIBLE 2-REGION BODY: Optional Left Navigator | Full-Width Stage
    # =======================================================================
    def _fmt_row(rid: str) -> str:
        if rid == "ALL":
            return f"All Rows ({len(row_ids_present)})"
        if _is_blank_row_id(rid):
            return f"Blank Space ({rid})"
        return f"Row {rid}"

    row_options = ["ALL"] + row_ids_present
    if st.session_state["active_row_id"] not in row_options:
        st.session_state["active_row_id"] = "ALL"

    if st.session_state["show_left_panel"]:
        rail_col, stage_col = st.columns([0.70, 3.30], gap="medium")
    else:
        rail_col = None
        stage_col = st.container()

    # -----------------------------------------------------------------------
    # COLLAPSIBLE FAR-LEFT VERTICAL NAVIGATOR RAIL
    # -----------------------------------------------------------------------
    if rail_col is not None:
        with rail_col:
            with st.container(border=True):
                # --- I. Workbook Input ---
                st.markdown('<div class="nav-eyebrow">I. Workbook Source</div>', unsafe_allow_html=True)
                uploaded_files = st.file_uploader(
                    "Import .xlsx / .txt / .zip",
                    type=["xlsx", "txt", "zip"],
                    accept_multiple_files=True,
                    label_visibility="collapsed",
                    help="Upload an Excel workbook (.xlsx), plain-text (.txt), or batch .zip.",
                )
                if uploaded_files:
                    sig = compute_upload_signature(uploaded_files)
                    if sig != st.session_state["last_upload_sig"]:
                        parsed_sheets, parsed_alts = parse_uploaded_batch(uploaded_files)
                        if parsed_sheets:
                            _load_sheets_into_state(parsed_sheets, parsed_alts, record_undo=True)
                            st.session_state["last_upload_sig"] = sig
                            st.session_state["active_row_id"] = "ALL"
                            st.toast(f"Imported {len(parsed_sheets)} sheet(s).", icon="✅")
                            st.rerun()
                    if st.button("Reload Original File", width="stretch"):
                        st.session_state["last_upload_sig"] = None
                        st.rerun()
                else:
                    st.session_state["last_upload_sig"] = None

                st.markdown('<div class="nav-eyebrow" style="margin-top:12px;">II. Booklet Sheets</div>', unsafe_allow_html=True)
                sheet_labels = [
                    f"SH-{m.get('SHEET', f'{i+1:03d}')} · {m.get('STATION', '')[:12]}"
                    for i, (m, _) in enumerate(st.session_state["sheets"])
                ]
                new_sel = st.radio(
                    "Sheets",
                    options=list(range(len(sheet_labels))),
                    index=selected_idx,
                    format_func=lambda i: sheet_labels[i],
                    label_visibility="collapsed",
                    key=f"rail_sheet_radio_{ver}",
                )
                if new_sel != selected_idx:
                    _commit_sheet_edits_on_switch(new_sel)
                    st.session_state["selected_sheet_idx"] = new_sel
                    st.session_state["active_row_id"] = "ALL"
                    st.rerun()

                sc1, sc2, sc3 = st.columns([1.0, 0.9, 0.85])
                with sc1:
                    if st.button("+ Sheet", width="stretch", help="Add a new blank sheet tab"):
                        _add_new_sheet()
                        st.rerun()
                with sc2:
                    if st.button("Clone", width="stretch", help="Duplicate the currently selected sheet"):
                        _duplicate_current_sheet(selected_idx)
                        st.rerun()
                with sc3:
                    can_del_sheet = len(st.session_state["sheets"]) > 1
                    if st.button(
                        "Delete",
                        width="stretch",
                        disabled=not can_del_sheet,
                        help="Delete the currently selected sheet (at least 1 sheet must remain)" if can_del_sheet else "Cannot delete the only remaining sheet",
                        key="rail_btn_del_sheet",
                    ):
                        del_sh_no = meta.get("SHEET", f"{selected_idx + 1:03d}")
                        if _delete_sheet(selected_idx):
                            st.toast(f"Deleted sheet SH-{del_sh_no}.", icon="🗑️")
                            st.rerun()

                # --- III. Rack Row Index ---
                st.markdown('<div class="nav-eyebrow" style="margin-top:12px;">III. Rack Row Index</div>', unsafe_allow_html=True)
                picked_row = st.selectbox(
                    "Focus Row",
                    options=row_options,
                    index=row_options.index(st.session_state["active_row_id"]),
                    format_func=_fmt_row,
                    label_visibility="collapsed",
                    key="rail_row_sel",
                )
                if picked_row != st.session_state["prev_row_filter"]:
                    _commit_active_edits_to_base(selected_idx)
                    st.session_state["prev_row_filter"] = picked_row
                st.session_state["active_row_id"] = picked_row

                rr1, rr2, rr3, rr4 = st.columns(4)
                is_specific_row = picked_row != "ALL" and picked_row in row_ids_present
                with rr1:
                    if st.button("+Row", width="stretch", help="Insert a new rack row right after the selected row (auto-renumbers subsequent rows)"):
                        after_id = picked_row if is_specific_row else None
                        updated, new_rid, rename_map = _insert_new_row_after(
                            current_live_df,
                            new_rid=None,
                            after_row_id=after_id,
                            return_details=True,
                        )
                        _commit_df_mutation(selected_idx, meta, updated, row_rename_map=rename_map)
                        st.session_state["active_row_id"] = new_rid
                        st.session_state["prev_row_filter"] = new_rid
                        st.rerun()
                with rr2:
                    if st.button("↑", width="stretch", disabled=not is_specific_row, help="Move selected row up"):
                        reordered = _reorder_row_id(current_live_df, picked_row, -1)
                        _commit_df_mutation(selected_idx, meta, reordered)
                        st.rerun()
                with rr3:
                    if st.button("↓", width="stretch", disabled=not is_specific_row, help="Move selected row down"):
                        reordered = _reorder_row_id(current_live_df, picked_row, +1)
                        _commit_df_mutation(selected_idx, meta, reordered)
                        st.rerun()
                with rr4:
                    if st.button("×", width="stretch", disabled=not is_specific_row, help="Delete selected row"):
                        kept = normalize_editor_df(current_live_df)
                        kept = kept[kept["RowID"] != picked_row].reset_index(drop=True)
                        _commit_df_mutation(selected_idx, meta, kept)
                        st.session_state["active_row_id"] = "ALL"
                        st.session_state["prev_row_filter"] = "ALL"
                        st.rerun()

                rb1, rb2 = st.columns(2)
                with rb1:
                    if st.button("+Blank Row", width="stretch", help="Insert a blank row space"):
                        after_id = picked_row if is_specific_row else None
                        updated, new_b_id = _insert_blank_row_space(current_live_df, after_row_id=after_id)
                        _commit_df_mutation(selected_idx, meta, updated)
                        st.session_state["active_row_id"] = new_b_id
                        st.session_state["prev_row_filter"] = new_b_id
                        st.rerun()
                with rb2:
                    if st.button("Leave Blank", width="stretch", disabled=not is_specific_row, help="Clear row to blank space"):
                        updated, new_b_id = _replace_row_with_blank_space(current_live_df, picked_row, keep_label=False)
                        _commit_df_mutation(selected_idx, meta, updated)
                        st.session_state["active_row_id"] = new_b_id
                        st.session_state["prev_row_filter"] = new_b_id
                        st.rerun()
                # --- IV. Canvas & Editor Layout (shifted from top bar to left rail) ---
                st.markdown('<div class="nav-eyebrow" style="margin-top:12px;">IV. Canvas &amp; Editor</div>', unsafe_allow_html=True)
                lay_choice = st.selectbox(
                    "Workspace Layout",
                    options=["Canvas Left / Inspector Right", "Canvas Top / Data Below"],
                    index=0 if st.session_state["dock_layout"].startswith("Canvas Left") else 1,
                    label_visibility="collapsed",
                    key="rail_layout_sel",
                )
                if lay_choice != st.session_state["dock_layout"]:
                    _trigger_js_resize_clear("_ctrResetDraggedSizes")
                st.session_state["dock_layout"] = lay_choice

                rt1, rt2 = st.columns(2)
                with rt1:
                    st.session_state["show_editor_panel"] = st.toggle(
                        "Editor",
                        value=st.session_state["show_editor_panel"],
                        key="rail_editor_toggle",
                        help="Hide or show the terminal schedule matrix",
                    )
                with rt2:
                    st.session_state["show_preview"] = st.toggle(
                        "Preview",
                        value=st.session_state["show_preview"],
                        key="rail_preview_toggle",
                        help="Pause or show live A3 drawing preview",
                    )
                if st.button(
                    "↺ Reset Panel Sizes",
                    width="stretch",
                    key="rail_btn_reset_sizes",
                    help="Reset any Excel-style dragged panel borders (or double-click any divider line)",
                ):
                    _trigger_js_resize_clear("_ctrResetDraggedSizes")

                # --- V. Drafting Preferences (Collapsible) ---
                with st.expander("Drafting & Viewport", expanded=False):
                    st.session_state["preview_quality"] = st.selectbox(
                        "Render Density",
                        options=["Standard (Fast)", "High Detail (Crisp)"],
                        index=0 if st.session_state["preview_quality"].startswith("Standard") else 1,
                        key="rail_quality_sel",
                    )
                    place_opts = ["Replace ARA Pins", "Above Terminal Bracket"]
                    chosen_p = st.selectbox(
                        "Special Symbol Mode",
                        options=place_opts,
                        index=0 if st.session_state["symbol_placement"] == "replace" else 1,
                        key=f"rail_sym_place_sel_{u_ver}",
                    )
                    st.session_state["symbol_placement"] = "replace" if chosen_p.startswith("Replace") else "above"
                    st.session_state["symbol_scale"] = st.slider(
                        "Global Symbol Scale",
                        min_value=0.50,
                        max_value=2.50,
                        value=float(st.session_state["symbol_scale"]),
                        step=0.05,
                        format="%.2fx",
                        help="Uniformly increase or decrease all placed symbols (auto-shifts Function labels above).",
                        key=f"rail_sym_scale_slider_{u_ver}",
                    )
                    ink_opts = ["dark_crisp", "extra_bold", "original"]
                    ink_labels = {
                        "dark_crisp": "Dark & Crisp (Match Links)",
                        "extra_bold": "Extra Bold (Thin CAD PNGs)",
                        "original": "Original (No Ink Boost)",
                    }
                    cur_ink = st.session_state.get("symbol_ink_mode", "dark_crisp")
                    st.session_state["symbol_ink_mode"] = st.selectbox(
                        "Symbol Ink & Boldness",
                        options=ink_opts,
                        index=ink_opts.index(cur_ink) if cur_ink in ink_opts else 0,
                        format_func=lambda m: ink_labels[m],
                        help="Darkens faint/thin PNG symbols to solid jet-black matching ARA terminal links & text.",
                        key=f"rail_sym_ink_sel_{u_ver}",
                    )
                    st.session_state["show_symbol_pin_nums"] = st.checkbox(
                        "Show Pin Numbers Under Symbols",
                        value=bool(st.session_state["show_symbol_pin_nums"]),
                        help="Off by default so terminal position numbers (e.g. 01–02) do not appear under placed symbols.",
                        key=f"rail_show_sym_pins_chk_{u_ver}",
                    )
                    grp_opts = ["Detached Bracket (Air Gap)", "Horizontal Bar Only"]
                    chosen_g = st.selectbox(
                        "Grouping Indicator Style",
                        options=grp_opts,
                        index=0 if st.session_state["group_style"] == "detached_bracket" else 1,
                        help="Keeps function & cable grouping bars separated from terminal studs so they never look electrically interconnected.",
                        key=f"rail_group_style_sel_{u_ver}",
                    )
                    st.session_state["group_style"] = (
                        "detached_bracket" if chosen_g.startswith("Detached") else "horizontal_bar"
                    )
                    cont_labels = {
                        "star_ref": "Star (★) + Row Ref (CONT. IN ROW B)",
                        "star_only": "Star Symbol Only (★ / ★★)",
                        "off": "Off (No Split-Cable Markers)",
                    }
                    cur_cm = st.session_state.get("cable_continuity_mode", "star_ref")
                    st.session_state["cable_continuity_mode"] = st.selectbox(
                        "Split-Cable Continuity Markers",
                        options=CABLE_CONTINUITY_MODES,
                        index=CABLE_CONTINUITY_MODES.index(cur_cm) if cur_cm in CABLE_CONTINUITY_MODES else 0,
                        format_func=lambda m: cont_labels[m],
                        help="Automatically marks cables split across two or more rows (e.g. 24C split across Row A & Row B) with matched vector stars (★).",
                        key=f"rail_cont_mode_sel_{u_ver}",
                    )
                    st.session_state["vc_show_qr_stamp"] = st.checkbox(
                        "Stamp Version & Hash Code on A3",
                        value=bool(st.session_state.get("vc_show_qr_stamp", True)),
                        help="Prints the revision and 8-character verification hash at the bottom of the ALTERATION column.",
                        key="rail_vc_qr_chk",
                    )


    # -----------------------------------------------------------------------
    # MAIN WORKSPACE STAGE (Expands to 100% width when Left Panel is collapsed)
    # -----------------------------------------------------------------------
    with stage_col:
        active_view = st.session_state["workspace_view"]

        # ===================================================================
        # VIEW 01: SCHEMATIC WORKBENCH (Adaptive Split & Collapsible Editor)
        # ===================================================================
        if active_view == "01 · Schematic Workbench":
            # Layout, Editor & Preview controls live in the Left Panel (IV. Canvas & Editor).
            # Only show a compact quick-bar here when the Left Panel is collapsed.
            if not st.session_state["show_left_panel"]:
                with st.container(border=True):
                    w_sh, w_rw, w_lay, w_ed, w_pr, w_sz = st.columns(
                        [1.15, 1.15, 1.55, 0.80, 0.80, 0.75], vertical_alignment="center"
                    )
                    with w_sh:
                        sh_opts = [
                            f"SH-{m.get('SHEET', f'{i+1:03d}')} · {m.get('STATION', '')[:9]}"
                            for i, (m, _) in enumerate(st.session_state["sheets"])
                        ]
                        c_sh = st.selectbox(
                            "Sheet",
                            options=list(range(len(sh_opts))),
                            index=selected_idx,
                            format_func=lambda i: sh_opts[i],
                            label_visibility="collapsed",
                            key=f"mini_sheet_sel_{ver}",
                        )
                        if c_sh != selected_idx:
                            _commit_sheet_edits_on_switch(c_sh)
                            st.session_state["selected_sheet_idx"] = c_sh
                            st.session_state["active_row_id"] = "ALL"
                            st.rerun()
                    with w_rw:
                        c_rw = st.selectbox(
                            "Row",
                            options=row_options,
                            index=row_options.index(st.session_state["active_row_id"]),
                            format_func=_fmt_row,
                            label_visibility="collapsed",
                            key=f"mini_row_sel_{ver}_{selected_idx}",
                        )
                        if c_rw != st.session_state["prev_row_filter"]:
                            _commit_active_edits_to_base(selected_idx)
                            st.session_state["prev_row_filter"] = c_rw
                        st.session_state["active_row_id"] = c_rw
                    with w_lay:
                        lay_choice = st.selectbox(
                            "Layout",
                            options=["Canvas Left / Inspector Right", "Canvas Top / Data Below"],
                            index=0 if st.session_state["dock_layout"].startswith("Canvas Left") else 1,
                            label_visibility="collapsed",
                            key="mini_layout_sel",
                        )
                        if lay_choice != st.session_state["dock_layout"]:
                            _trigger_js_resize_clear("_ctrResetDraggedSizes")
                        st.session_state["dock_layout"] = lay_choice
                    with w_ed:
                        st.session_state["show_editor_panel"] = st.toggle(
                            "Editor",
                            value=st.session_state["show_editor_panel"],
                            key="mini_editor_toggle",
                            help="Hide the terminal table temporarily to inspect the A3 drawing at full width/height",
                        )
                    with w_pr:
                        st.session_state["show_preview"] = st.toggle(
                            "Preview",
                            value=st.session_state["show_preview"],
                            key="mini_preview_toggle",
                            help="Pause live A3 preview during rapid bulk table edits",
                        )
                    with w_sz:
                        if st.button(
                            "↺ Sizes",
                            width="stretch",
                            key="mini_btn_reset_sizes",
                            help="Reset any Excel-style dragged panel borders (or double-click any divider line)",
                        ):
                            _trigger_js_resize_clear("_ctrResetDraggedSizes")

            is_right_inspector = (
                st.session_state["dock_layout"].startswith("Canvas Left")
                and st.session_state["show_preview"]
                and st.session_state["show_editor_panel"]
            )

            if is_right_inspector:
                canvas_zone, data_zone = st.columns([65, 35], gap="medium")
            else:
                canvas_zone = st.container() if st.session_state["show_preview"] else None
                data_zone = st.container() if st.session_state["show_editor_panel"] else None

            # --- A. Data & Circuit Editor Zone (runs first so live edits appear in preview on same rerun) ---
            if data_zone is not None:
                with data_zone:
                    with st.container(border=True):
                        focus_tag = (
                            f"Row {st.session_state['active_row_id']}"
                            if st.session_state["active_row_id"] != "ALL"
                            else "All Physical Rows"
                        )
                        st.markdown(f"**Terminal Schedule Matrix** &nbsp; `{focus_tag}`")
                        default_row_for_add = (
                            st.session_state["active_row_id"]
                            if st.session_state["active_row_id"] != "ALL"
                            else (row_ids_present[0] if row_ids_present else "A")
                        )
                        with st.expander("Quick-Add / Allot / Clear Terminals", expanded=False):
                            qa1, qa2, qa3, qa4 = st.columns([0.75, 0.85, 0.85, 2.25])
                            q_row = qa1.text_input("Row", value=default_row_for_add, key="qa_r_sticky")
                            q_s = qa2.number_input("Start", min_value=1, max_value=99, value=25, step=1, key="qa_s_sticky")
                            q_e = qa3.number_input("End", min_value=1, max_value=99, value=26, step=1, key="qa_e_sticky")
                            qa_sym_options = ["", BUILTIN_PIN_SYMBOL, BUILTIN_SPLIT_LINK_SYMBOL] + [k for k in all_symbol_keys if k not in BUILTIN_SYMBOLS]
                            q_sym = qa4.selectbox(
                                "Symbol",
                                options=qa_sym_options,
                                index=0,
                                format_func=lambda v: (
                                    "(None — Standard Pins)" if v == ""
                                    else ("PINS — Blank ARA Pins (No Bracket)" if v == BUILTIN_PIN_SYMBOL
                                    else ("SPLIT_LINK — Disconnected Link (1 Top / 1 Bot)" if v == BUILTIN_SPLIT_LINK_SYMBOL else v))
                                ),
                                help=f"PINS = bare pins (no bracket); SPLIT_LINK = disconnected 1-top/1-bottom link (supports Top || Bottom functions); or choose from {len(all_symbol_keys)} custom symbol(s).",
                                key="qa_sym_sticky",
                            )

                            if q_sym == BUILTIN_SPLIT_LINK_SYMBOL:
                                qm1, qm1b, qm2, qm3 = st.columns([1.25, 1.25, 1.2, 0.75], vertical_alignment="bottom")
                                q_fn_top = qm1.text_input("Top Function", placeholder="e.g., B24V", key="qa_f_sticky")
                                q_fn_bot = qm1b.text_input("Bottom Function", placeholder="e.g., N24V", key="qa_f_bot_sticky")
                                q_fn = f"{q_fn_top.strip()} || {q_fn_bot.strip()}" if q_fn_bot.strip() else q_fn_top.strip()
                                q_gh = qm2.text_input("Group Header", placeholder="Optional super-heading", key="qa_g_sticky")
                                q_lp = qm3.checkbox("Looped", value=False, key="qa_lp_sticky")
                            else:
                                qm1, qm2, qm3 = st.columns([1.8, 1.5, 0.85], vertical_alignment="bottom")
                                q_fn = qm1.text_input("Function (\\n for 2 lines)", placeholder="e.g., 12R or CHARGER 24V", key="qa_f_sticky")
                                q_gh = qm2.text_input("Group Header", placeholder="Optional super-heading", key="qa_g_sticky")
                                q_lp = qm3.checkbox("Looped", value=False, key="qa_lp_sticky")

                            qc1, qc2 = st.columns(2)
                            q_tc = qc1.text_input("Top Cable", placeholder="", key="qa_tc_sticky")
                            q_cb = qc2.text_input("Bottom Cable", placeholder="", key="qa_cb_sticky")
                            qb1, qb2, qb3, qb4, qb5 = st.columns([1.2, 1.0, 0.95, 1.0, 0.9])
                            with qb1:
                                if st.button(
                                    "Allot / Update",
                                    type="primary",
                                    width="stretch",
                                    help="Allots Start–End to this Function/Symbol (if only Group Header is filled, applies Group Header without replacing existing Function names)",
                                ):
                                    r_clean = q_row.strip() or "A"
                                    fn_clean = q_fn.strip().replace("\\n", "\n")
                                    gh_clean = q_gh.strip().replace("\\n", "\n")
                                    if gh_clean and not fn_clean and not q_sym.strip() and not q_tc.strip() and not q_cb.strip() and not q_lp:
                                        updated = _apply_common_cable_detail(
                                            current_live_df, r_clean, int(q_s), int(q_e), gh_clean, target_field="GroupHeader"
                                        )
                                    else:
                                        new_entry = {
                                            "Function": fn_clean,
                                            "GroupHeader": gh_clean,
                                            "TopCable": q_tc.strip().replace("\\n", "\n"),
                                            "Looped": bool(q_lp),
                                            "CableDetail": q_cb.strip(),
                                            "Symbol": q_sym.strip().upper(),
                                        }
                                        updated = _apply_terminal_range_mutation(
                                            current_live_df, r_clean, int(q_s), int(q_e), mode="allot", new_entry=new_entry
                                        )
                                    _commit_df_mutation(selected_idx, meta, updated)
                                    st.rerun()
                            with qb2:
                                if st.button(
                                    "Group Hdr",
                                    width="stretch",
                                    help="Applies Group Header + group bracket above terminals Start–End without changing existing Function names",
                                ):
                                    r_clean = q_row.strip() or "A"
                                    updated = _apply_common_cable_detail(
                                        current_live_df, r_clean, int(q_s), int(q_e), q_gh.strip().replace("\\n", "\n"), target_field="GroupHeader"
                                    )
                                    _commit_df_mutation(selected_idx, meta, updated)
                                    st.rerun()
                            with qb3:
                                if st.button(
                                    "Top Cable",
                                    width="stretch",
                                    help="Applies Top Cable Detail above terminals Start–End without changing Functions or Symbols",
                                ):
                                    r_clean = q_row.strip() or "A"
                                    updated = _apply_common_cable_detail(
                                        current_live_df, r_clean, int(q_s), int(q_e), q_tc.strip(), target_field="TopCable"
                                    )
                                    _commit_df_mutation(selected_idx, meta, updated)
                                    st.rerun()
                            with qb4:
                                if st.button(
                                    "Bottom Cable",
                                    width="stretch",
                                    help="Applies Bottom Cable Detail below terminals Start–End without changing Functions or Symbols",
                                ):
                                    r_clean = q_row.strip() or "A"
                                    updated = _apply_common_cable_detail(
                                        current_live_df, r_clean, int(q_s), int(q_e), q_cb.strip(), target_field="CableDetail"
                                    )
                                    _commit_df_mutation(selected_idx, meta, updated)
                                    st.rerun()
                            with qb5:
                                if st.button(
                                    "Delete Pins",
                                    width="stretch",
                                    help="Deletes Start–End completely (automatically trims surrounding SP/spare range)",
                                ):
                                    r_clean = q_row.strip() or "A"
                                    updated = _apply_terminal_range_mutation(
                                        current_live_df, r_clean, int(q_s), int(q_e), mode="remove"
                                    )
                                    _commit_df_mutation(selected_idx, meta, updated)
                                    st.rerun()

                            st.markdown('<div style="border-top:1px solid #E2E8F0;margin:8px 0 6px 0;"></div>', unsafe_allow_html=True)
                            st.caption("**Repeat Same Symbol Continuously** (e.g., multiple fuses/resistors starting at **Start** using **Symbol**, **Function**, & **Cable Detail** above)")
                            rs1, rs2 = st.columns([1.0, 1.5], vertical_alignment="bottom")
                            q_rep_cnt = rs1.number_input("Count", min_value=1, max_value=36, value=4, step=1, key="qa_rep_cnt_sticky")
                            with rs2:
                                if st.button(
                                    "Insert Repeated",
                                    width="stretch",
                                    disabled=not bool(q_sym),
                                    help="Select a Symbol above, then insert Count consecutive symbols starting at Start",
                                    key=f"qa_btn_rep_{ver}",
                                ):
                                    r_clean = q_row.strip() or "A"
                                    updated = _apply_repeated_symbols(
                                        current_live_df,
                                        row_id=r_clean,
                                        start=int(q_s),
                                        count=int(q_rep_cnt),
                                        pins_per_symbol=1,
                                        symbol_name=q_sym,
                                        func_prefix=q_fn,
                                        cable_detail=q_cb,
                                        top_cable=q_tc,
                                        group_header=q_gh,
                                        looped=bool(q_lp),
                                    )
                                    _commit_df_mutation(selected_idx, meta, updated)
                                    end_pin = int(q_s) + int(q_rep_cnt) - 1
                                    lbl_rep = "Blank Pin" if q_sym == BUILTIN_PIN_SYMBOL else ("Split Link" if q_sym == BUILTIN_SPLIT_LINK_SYMBOL else q_sym)
                                    st.toast(f"Inserted {int(q_rep_cnt)} × {lbl_rep} on Row {r_clean} [{int(q_s)}–{end_pin}].", icon="✅")
                                    st.rerun()

                            st.markdown('<div style="border-top:1px solid #E2E8F0;margin:8px 0 6px 0;"></div>', unsafe_allow_html=True)
                            st.caption("**Split Cable Across Two Rows (Auto ★ Continuity)** — e.g., 24C cable split across Row A [21–30] & Row B [1–14]")
                            sc_top1, sc_top2 = st.columns([2.1, 1.1])
                            sc_name = sc_top1.text_input(
                                "Split Cable Name",
                                placeholder='e.g., 1X24C TO LOC BOX-1',
                                key="qa_split_cb_name",
                            )
                            sc_side = sc_top2.selectbox(
                                "Cable Side",
                                options=["Bottom Cable", "Top Cable"],
                                index=0,
                                key="qa_split_cb_side",
                            )
                            sp1, sp2, sp3 = st.columns([0.9, 0.9, 0.9])
                            default_r2 = row_ids_present[1] if len(row_ids_present) > 1 else "B"
                            sc_r1 = sp1.text_input("Row 1", value=default_row_for_add, key="qa_split_r1")
                            sc_s1 = sp2.number_input("Row 1 Start", min_value=1, max_value=99, value=21, step=1, key="qa_split_s1")
                            sc_e1 = sp3.number_input("Row 1 End", min_value=1, max_value=99, value=30, step=1, key="qa_split_e1")
                            sp4, sp5, sp6 = st.columns([0.9, 0.9, 0.9])
                            sc_r2 = sp4.text_input("Row 2", value=default_r2, key="qa_split_r2")
                            sc_s2 = sp5.number_input("Row 2 Start", min_value=1, max_value=99, value=1, step=1, key="qa_split_s2")
                            sc_e2 = sp6.number_input("Row 2 End", min_value=1, max_value=99, value=14, step=1, key="qa_split_e2")
                            if st.button(
                                "Apply Split Cable Across Both Rows (Auto ★)",
                                width="stretch",
                                key=f"qa_btn_split_cb_{ver}",
                                help="Assigns the exact same cable name to both row ranges so matching ★ continuity markers are drawn automatically.",
                            ):
                                if not sc_name.strip():
                                    st.warning("Please enter a Split Cable Name first.")
                                else:
                                    tgt_f = "TopCable" if sc_side.startswith("Top") else "CableDetail"
                                    updated_sc = _apply_split_cable_across_rows(
                                        current_live_df,
                                        row_1=(sc_r1.strip() or "A"),
                                        start_1=int(sc_s1),
                                        end_1=int(sc_e1),
                                        row_2=(sc_r2.strip() or "B"),
                                        start_2=int(sc_s2),
                                        end_2=int(sc_e2),
                                        cable_detail=sc_name.strip(),
                                        target_field=tgt_f,
                                    )
                                    _commit_df_mutation(selected_idx, meta, updated_sc)
                                    st.toast(
                                        f"Split cable linked across Row {sc_r1.strip() or 'A'} [{int(sc_s1)}–{int(sc_e1)}] ★ Row {sc_r2.strip() or 'B'} [{int(sc_s2)}–{int(sc_e2)}].",
                                        icon="⭐",
                                    )
                                    st.rerun()

                        # Mount Symbol Size & Position Tuner directly below Quick-Add (populated after matrix edits commit)
                        tuner_slot = st.container()

                        _, refreshed_base_df = st.session_state["base_sheets"][selected_idx]
                        refreshed_base_df = normalize_editor_df(refreshed_base_df)
                        active_filter = st.session_state["active_row_id"]

                        # Build Symbol dropdown options (built-in PINS + Symbol_Library + any existing Excel value)
                        existing_syms = {
                            str(v).strip().upper()
                            for v in refreshed_base_df["Symbol"].tolist()
                            if str(v).strip() and str(v).strip().upper() not in ("NAN", "NONE")
                        }
                        symbol_dropdown_options = (
                            ["", BUILTIN_PIN_SYMBOL, BUILTIN_SPLIT_LINK_SYMBOL]
                            + [k for k in all_symbol_keys if k not in BUILTIN_SYMBOLS]
                            + sorted(existing_syms - set(all_symbol_keys) - BUILTIN_SYMBOLS)
                        )
                        sym_help_text = (
                            f"PINS = blank pins; SPLIT_LINK = 1-top/1-bottom link (use TOP || BOT in Function); or pick from {len(all_symbol_keys)} custom symbol(s)"
                            if all_symbol_keys
                            else "PINS = blank pins; SPLIT_LINK = 1-top/1-bottom link (use TOP || BOT in Function)."
                        )

                        edited_df = refreshed_base_df.copy()
                        st.session_state["sheets"][selected_idx] = (meta, edited_df)
                        st.caption(
                            f"Sheet entries: **{len(refreshed_base_df)}** · Live-synced with Quick-Add, Split Cable, and A3 PDF."
                        )
                        with st.expander("View / Edit Uploaded Excel Sheet", expanded=False):
                            ACTION_COL = "_RowAction"
                            show_all_excel = True
                            if active_filter != "ALL":
                                show_all_excel = st.checkbox(
                                    f"Show all rows in Excel table (uncheck to filter to Row {active_filter} only)",
                                    value=st.session_state.get("_excel_show_all_rows", True),
                                    key=f"excel_show_all_{selected_idx}",
                                )
                                if show_all_excel != st.session_state.get("_excel_show_all_rows", True):
                                    st.session_state["_excel_show_all_rows"] = show_all_excel
                                    _commit_active_edits_to_base(selected_idx)
                                    st.rerun()

                            table_filter = "ALL" if show_all_excel else active_filter
                            if table_filter != "ALL":
                                editor_input_df = refreshed_base_df[
                                    refreshed_base_df["RowID"] == table_filter
                                ].reset_index(drop=True)
                            else:
                                editor_input_df = refreshed_base_df.reset_index(drop=True)

                            if editor_input_df.empty:
                                st.info("No terminal entries on this sheet yet. Use **+Row** in the left panel or **Quick-Add** above.")
                            else:
                                editor_display_df = editor_input_df.copy()
                                editor_display_df.insert(
                                    0,
                                    ACTION_COL,
                                    pd.Series(["—"] * len(editor_display_df), dtype="object", index=editor_display_df.index),
                                )
                                editor_col_config = {
                                    ACTION_COL: st.column_config.SelectboxColumn(
                                        "Action",
                                        help="Insert Above, Insert Below, or Delete Row",
                                        options=ROW_ACTION_OPTIONS,
                                        default="—",
                                        required=False,
                                        width="small",
                                    ),
                                    "RowID": st.column_config.TextColumn("Row", width="small", pinned=True),
                                    "Start": st.column_config.NumberColumn("Start", min_value=1, max_value=99, step=1, format="%d", width="small", pinned=True),
                                    "End": st.column_config.NumberColumn("End", min_value=1, max_value=99, step=1, format="%d", width="small", pinned=True),
                                    "Function": st.column_config.TextColumn("Function", width="medium"),
                                    "GroupHeader": st.column_config.TextColumn("Group Header", width="medium"),
                                    "TopCable": st.column_config.TextColumn("Top Cable", width="medium"),
                                    "Looped": st.column_config.CheckboxColumn("Loop", default=False, width="small"),
                                    "CableDetail": st.column_config.TextColumn("Cable Detail", width="large"),
                                    "Symbol": st.column_config.SelectboxColumn(
                                        "Symbol",
                                        help=sym_help_text,
                                        options=symbol_dropdown_options,
                                        required=False,
                                        width="medium",
                                    ),
                                }
                                # Content hash of base editor_input_df guarantees any external change
                                # (Quick-Add, Split Cable, +Row, Tab 02/04, Undo) refreshes the table cleanly
                                base_df_sig = hashlib.md5(editor_input_df.to_csv(index=False).encode("utf-8")).hexdigest()[:8]
                                edited_view_df = st.data_editor(
                                    editor_display_df,
                                    num_rows="fixed",
                                    hide_index=True,
                                    width="stretch",
                                    height=360,
                                    column_order=[ACTION_COL] + TERMINAL_COLUMNS,
                                    column_config=editor_col_config,
                                    key=f"sheet_viewer_{ver}_{selected_idx}_{table_filter}_{base_df_sig}",
                                )
                                selected_actions: List[Tuple[int, str]] = []
                                if ACTION_COL in edited_view_df.columns:
                                    for i, v in enumerate(edited_view_df[ACTION_COL].tolist()):
                                        act_val = "" if (v is None or (isinstance(v, float) and pd.isna(v))) else str(v).strip()
                                        if act_val in {"Insert Above", "Insert Below", "Delete Row"}:
                                            selected_actions.append((i, act_val))
                                    clean_view_df = edited_view_df.drop(columns=[ACTION_COL])
                                else:
                                    clean_view_df = edited_view_df

                                if selected_actions:
                                    if table_filter != "ALL":
                                        pre_snap_df = _merge_row_edits(refreshed_base_df, table_filter, clean_view_df, sort_by_start=False)
                                    else:
                                        pre_snap_df = normalize_editor_df(clean_view_df)
                                    sub_updated, action_summary = _apply_row_action(clean_view_df, selected_actions)
                                    if table_filter != "ALL":
                                        merged_new_df = _merge_row_edits(refreshed_base_df, table_filter, sub_updated, sort_by_start=False)
                                    else:
                                        merged_new_df = sub_updated
                                    _commit_df_mutation(selected_idx, meta, merged_new_df, record_undo=True, undo_snapshot=(meta, pre_snap_df))
                                    if table_filter != "ALL" and sub_updated.empty:
                                        st.session_state["active_row_id"] = "ALL"
                                        st.session_state["prev_row_filter"] = "ALL"
                                    st.toast(action_summary, icon="✅")
                                    st.rerun()

                                if table_filter != "ALL":
                                    edited_df = _merge_row_edits(refreshed_base_df, table_filter, clean_view_df, sort_by_start=False)
                                else:
                                    edited_df = normalize_editor_df(clean_view_df)
                                st.session_state["sheets"][selected_idx] = (meta, edited_df)

                        # Collapsible Per-Symbol Size & Position Tuner (moves symbol + Function label together)
                        clean_for_tuner = sanitize_for_render(edited_df)
                        placed_sym_entries = []
                        if not clean_for_tuner.empty:
                            for _, tr in clean_for_tuner.iterrows():
                                ts, te = int(tr["Start"]), int(tr["End"])
                                if ts <= 0 or te < ts:
                                    continue
                                t_sym_col = str(tr.get("Symbol", "")).strip()
                                t_fn = str(tr.get("Function", "")).strip()
                                if _is_blank_entry(str(tr["RowID"]), ts, te, t_fn, t_sym_col) or t_sym_col.upper() in BUILTIN_SYMBOLS:
                                    continue
                                matched_k = resolve_symbol_key(
                                    t_sym_col, t_fn, all_symbol_keys, auto_match_keys=custom_symbol_keys
                                )
                                if matched_k is None and t_sym_col:
                                    matched_k = os.path.splitext(t_sym_col.upper())[0]
                                if matched_k:
                                    t_key = (selected_idx, str(tr["RowID"]).strip(), ts, te)
                                    fn_short = t_fn.replace("\n", " ")[:18]
                                    t_lbl = f"Row {tr['RowID']} [{ts:02d}–{te:02d}] · {matched_k}" + (f" · {fn_short}" if fn_short else "")
                                    placed_sym_entries.append((t_key, t_lbl))

                        with tuner_slot:
                            with st.expander(
                                f"Symbol Size & Position Tuner ({len(placed_sym_entries)} placed)",
                                expanded=bool(st.session_state.get("tuner_expanded", False)),
                            ):
                                if not st.session_state["show_left_panel"]:
                                    # Expose global scale & pin-number toggle inline when Left Rail is collapsed
                                    gt1, gt2 = st.columns([1.6, 1.4], vertical_alignment="center")
                                    with gt1:
                                        st.session_state["symbol_scale"] = st.slider(
                                            "Global Scale",
                                            min_value=0.50,
                                            max_value=2.50,
                                            value=float(st.session_state["symbol_scale"]),
                                            step=0.05,
                                            format="%.2fx",
                                            key=f"tuner_global_scale_{u_ver}",
                                            on_change=_keep_tuner_open,
                                        )
                                    with gt2:
                                        st.session_state["show_symbol_pin_nums"] = st.checkbox(
                                            "Show Pin # Under Symbols",
                                            value=bool(st.session_state["show_symbol_pin_nums"]),
                                            key=f"tuner_show_sym_pins_{u_ver}",
                                            on_change=_keep_tuner_open,
                                        )
                                    _ink_opts = ["dark_crisp", "extra_bold", "original"]
                                    _ink_lbls = {
                                        "dark_crisp": "Dark & Crisp (Match Links)",
                                        "extra_bold": "Extra Bold (Thin CAD PNGs)",
                                        "original": "Original (No Ink Boost)",
                                    }
                                    _cur_ink = st.session_state.get("symbol_ink_mode", "dark_crisp")
                                    st.session_state["symbol_ink_mode"] = st.selectbox(
                                        "Symbol Ink & Boldness",
                                        options=_ink_opts,
                                        index=_ink_opts.index(_cur_ink) if _cur_ink in _ink_opts else 0,
                                        format_func=lambda m: _ink_lbls[m],
                                        key=f"tuner_sym_ink_sel_{u_ver}",
                                        on_change=_keep_tuner_open,
                                    )

                                if not placed_sym_entries:
                                    st.caption("Assign a symbol via **Quick-Add** above or the **Symbol** column below to adjust its size or nudge its position & function label.")
                                else:
                                    entry_keys = [p[0] for p in placed_sym_entries]
                                    entry_lbls = {p[0]: p[1] for p in placed_sym_entries}
                                    picked_adj_key = st.selectbox(
                                        "Select Placed Symbol",
                                        options=entry_keys,
                                        format_func=lambda k: entry_lbls[k],
                                        key=f"tuner_sel_{ver}_{selected_idx}",
                                        on_change=_keep_tuner_open,
                                    )
                                    adjs = st.session_state["symbol_adjustments"]
                                    cur_cfg = adjs.get(picked_adj_key, {})
                                    base_sc = float(st.session_state["symbol_scale"])
                                    cur_sc = float(cur_cfg.get("scale", base_sc))
                                    cur_dx = float(cur_cfg.get("dx", 0.0))
                                    cur_dy = float(cur_cfg.get("dy", 0.0))
                                    cur_fdy = float(cur_cfg.get("func_dy", 0.0))
                                    k_slug = f"{selected_idx}_{picked_adj_key[1]}_{picked_adj_key[2]}_{picked_adj_key[3]}"

                                    tc1, tc2 = st.columns(2)
                                    new_sc = tc1.slider(
                                        "Symbol Size (Scale)",
                                        min_value=0.40,
                                        max_value=3.00,
                                        value=min(3.00, max(0.40, cur_sc)),
                                        step=0.05,
                                        format="%.2fx",
                                        key=f"ts_sc_{u_ver}_{k_slug}",
                                        on_change=_keep_tuner_open,
                                    )
                                    new_fdy = tc2.slider(
                                        "Function Label Gap (↓/↑)",
                                        min_value=-15.0,
                                        max_value=25.0,
                                        value=min(25.0, max(-15.0, cur_fdy)),
                                        step=1.0,
                                        format="%.0f pt",
                                        help="Extra vertical offset for the Function label above this symbol",
                                        key=f"ts_fdy_{u_ver}_{k_slug}",
                                        on_change=_keep_tuner_open,
                                    )
                                    tc3, tc4 = st.columns(2)
                                    new_dx = tc3.slider(
                                        "Move Horizontal (←/→)",
                                        min_value=-40.0,
                                        max_value=40.0,
                                        value=min(40.0, max(-40.0, cur_dx)),
                                        step=1.0,
                                        format="%.0f pt",
                                        help="Shifts both the symbol and its Function label left/right",
                                        key=f"ts_dx_{u_ver}_{k_slug}",
                                        on_change=_keep_tuner_open,
                                    )
                                    new_dy = tc4.slider(
                                        "Move Vertical (↓/↑)",
                                        min_value=-30.0,
                                        max_value=30.0,
                                        value=min(30.0, max(-30.0, cur_dy)),
                                        step=1.0,
                                        format="%.0f pt",
                                        help="Shifts both the symbol and its Function label down/up",
                                        key=f"ts_dy_{u_ver}_{k_slug}",
                                        on_change=_keep_tuner_open,
                                    )

                                    # Persist override only when different from default (or already overridden)
                                    is_custom = (
                                        abs(new_sc - base_sc) > 1e-4
                                        or abs(new_dx) > 1e-4
                                        or abs(new_dy) > 1e-4
                                        or abs(new_fdy) > 1e-4
                                    )
                                    if is_custom:
                                        adjs[picked_adj_key] = {
                                            "scale": float(new_sc),
                                            "dx": float(new_dx),
                                            "dy": float(new_dy),
                                            "func_dy": float(new_fdy),
                                        }
                                    elif picked_adj_key in adjs:
                                        adjs.pop(picked_adj_key, None)

                                    tb1, tb2 = st.columns(2)
                                    with tb1:
                                        if st.button("Reset This Symbol", width="stretch", key=f"btn_rst_one_{u_ver}_{k_slug}"):
                                            if picked_adj_key in adjs:
                                                _push_global_undo()
                                                adjs.pop(picked_adj_key, None)
                                                st.session_state["undo_version"] = int(st.session_state.get("undo_version", 0)) + 1
                                                _refresh_undo_checkpoint()
                                            st.session_state["tuner_expanded"] = True
                                            st.rerun()
                                    with tb2:
                                        if st.button("Reset All Tunings", width="stretch", key=f"btn_rst_all_{u_ver}_{selected_idx}"):
                                            if st.session_state.get("symbol_adjustments"):
                                                _push_global_undo()
                                                st.session_state["symbol_adjustments"] = {}
                                                st.session_state["undo_version"] = int(st.session_state.get("undo_version", 0)) + 1
                                                _refresh_undo_checkpoint()
                                            st.session_state["tuner_expanded"] = True
                                            st.rerun()

                        live_warnings = validate_sequence(edited_df, pins_per_row=pins_n, symbol_library=all_symbols, extra_symbol_keys=all_symbol_keys)
                        if live_warnings:
                            with st.expander(f"Verification Warnings ({len(live_warnings)})", expanded=True):
                                for w in live_warnings:
                                    st.warning(w)

            # --- B. Primary A3 Drafting Canvas Zone ---
            if canvas_zone is not None:
                with canvas_zone:
                    with st.container(border=True):
                        live_meta, live_df = st.session_state["sheets"][selected_idx]
                        active_ink_mode = st.session_state.get("symbol_ink_mode", "dark_crisp")
                        render_symbols = prepare_symbols_for_render(all_symbols, active_ink_mode)
                        adj_fp = _adjustments_fingerprint(st.session_state["symbol_adjustments"])
                        live_vc_stamp = vc_get_sheet_stamp(
                            meta=live_meta,
                            df=live_df,
                            alterations=alt_records,
                            symbol_placement=st.session_state["symbol_placement"],
                            group_style=st.session_state["group_style"],
                            symbol_scale=float(st.session_state["symbol_scale"]),
                            show_symbol_pin_nums=bool(st.session_state["show_symbol_pin_nums"]),
                            symbol_adjustments=st.session_state["symbol_adjustments"],
                            sheet_id=selected_idx,
                            registry=vc_registry,
                            show_stamp=bool(st.session_state.get("vc_show_qr_stamp", True)),
                            show_draft_watermark=bool(st.session_state.get("vc_show_draft_watermark", True)),
                            include_pending=show_pending_on_wb,
                        )
                        vc_stamp_fp = (
                            live_vc_stamp["status"],
                            live_vc_stamp["rev"],
                            live_vc_stamp["short_hash"],
                            live_vc_stamp["approved_at"],
                            live_vc_stamp["show_stamp"],
                            live_vc_stamp["show_draft_watermark"],
                            live_vc_stamp["qr_payload"],
                        )
                        preview_key = _sheets_fingerprint(
                            [(live_meta, live_df)],
                            alterations=alt_records,
                            extra_parts=(
                                _symbols_fingerprint(all_symbols),
                                active_ink_mode,
                                tuple(custom_symbol_keys),
                                st.session_state["symbol_placement"],
                                st.session_state["group_style"],
                                round(float(st.session_state["symbol_scale"]), 3),
                                bool(st.session_state["show_symbol_pin_nums"]),
                                adj_fp,
                                selected_idx,
                                vc_stamp_fp,
                                st.session_state.get("cable_continuity_mode", "star_ref"),
                            ),
                        )
                        preview_pdf_bytes = _get_cached_artifact(
                            "single_pdf",
                            preview_key,
                            lambda: generate_ctr_pdf(
                                [(live_meta, live_df)],
                                render_symbols,
                                alterations=alt_records,
                                symbol_placement=st.session_state["symbol_placement"],
                                group_style=st.session_state["group_style"],
                                auto_match_keys=custom_symbol_keys,
                                symbol_scale=float(st.session_state["symbol_scale"]),
                                show_symbol_pin_nums=bool(st.session_state["show_symbol_pin_nums"]),
                                symbol_adjustments=st.session_state["symbol_adjustments"],
                                sheet_ids=[selected_idx],
                                vc_stamps=[live_vc_stamp],
                                cable_continuity_mode=st.session_state.get("cable_continuity_mode", "star_ref"),
                            ),
                        )
                        ZOOM_OPTS = ["75%", "90%", "100%", "125%", "150%", "200%", "250%"]
                        cur_zoom_lbl = st.session_state.get("canvas_zoom_lbl", "100%")
                        if cur_zoom_lbl not in ZOOM_OPTS:
                            cur_zoom_lbl = "100%"
                            st.session_state["canvas_zoom_lbl"] = cur_zoom_lbl
                        zoom_pct_now = int(cur_zoom_lbl.rstrip("%"))

                        preview_scale = 1.4 if st.session_state["preview_quality"].startswith("Standard") else 2.1
                        if zoom_pct_now >= 200:
                            preview_scale = max(preview_scale, 3.0)
                        elif zoom_pct_now > 100:
                            preview_scale = max(preview_scale, 2.2)

                        if HAS_PYPDFIUM2:
                            try:
                                preview_images = _get_cached_artifact(
                                    "single_pdf_imgs",
                                    f"{preview_key}|{preview_scale}",
                                    lambda: render_pdf_preview_bytes(preview_pdf_bytes, scale=preview_scale),
                                )
                                if not preview_images:
                                    st.info("No preview pages rendered for this sheet.")
                                else:
                                    page_to_show = 0
                                    if len(preview_images) > 1:
                                        saved_pages = st.session_state.setdefault("_active_preview_page", {})
                                        cur_p = int(saved_pages.get(selected_idx, 0) or 0)
                                        cur_p = max(0, min(cur_p, len(preview_images) - 1))
                                        pg_key = f"stage_page_sel_{selected_idx}"
                                        if pg_key in st.session_state:
                                            try:
                                                prev_v = int(st.session_state[pg_key])
                                                if 0 <= prev_v < len(preview_images):
                                                    cur_p = prev_v
                                                else:
                                                    st.session_state[pg_key] = cur_p
                                            except Exception:
                                                st.session_state[pg_key] = cur_p
                                        page_to_show = st.radio(
                                            "Sheet Page",
                                            options=list(range(len(preview_images))),
                                            index=cur_p,
                                            format_func=lambda p: f"Page {p + 1} / {len(preview_images)}",
                                            horizontal=True,
                                            key=pg_key,
                                        )
                                        saved_pages[selected_idx] = int(page_to_show)
                                    _render_zoomable_preview_image(preview_images[page_to_show], zoom_pct=zoom_pct_now)
                            except Exception as exc:
                                st.error(f"Preview render error: {exc}")
                        else:
                            st.warning("Add `pypdfium2>=4.25.0` to `requirements.txt` for inline A3 preview.")

                        st.markdown('<div style="border-top:1px solid #E2E8F0;margin:8px 0 6px 0;"></div>', unsafe_allow_html=True)
                        b1, bz_m, b2, bz_p, b3 = st.columns([2.1, 0.34, 1.45, 0.34, 1.15], vertical_alignment="center")
                        with b1:
                            st.markdown(
                                f'<div class="drafting-bar"><span>ISO A3 LANDSCAPE · 420×297 mm · SH {live_meta.get("SHEET", "")} · {live_meta.get("LOCATION", "")}</span></div>',
                                unsafe_allow_html=True,
                            )
                        cur_z_idx = ZOOM_OPTS.index(cur_zoom_lbl)
                        with bz_m:
                            if st.button("−", width="stretch", disabled=(cur_z_idx == 0), key="btn_zoom_out", help="Zoom out"):
                                st.session_state["canvas_zoom_lbl"] = ZOOM_OPTS[max(0, cur_z_idx - 1)]
                                st.rerun()
                        with b2:
                            new_z_lbl = st.select_slider(
                                "Viewport Zoom",
                                options=ZOOM_OPTS,
                                value=cur_zoom_lbl,
                                label_visibility="collapsed",
                                key="bottom_zoom_slider",
                            )
                            if new_z_lbl != cur_zoom_lbl:
                                st.session_state["canvas_zoom_lbl"] = new_z_lbl
                                st.rerun()
                        with bz_p:
                            if st.button("+", width="stretch", disabled=(cur_z_idx == len(ZOOM_OPTS) - 1), key="btn_zoom_in", help="Zoom in (up to 250%)"):
                                st.session_state["canvas_zoom_lbl"] = ZOOM_OPTS[min(len(ZOOM_OPTS) - 1, cur_z_idx + 1)]
                                st.rerun()
                        with b3:
                            safe_sh = re.sub(r"[^A-Za-z0-9_-]+", "_", str(live_meta.get("SHEET", "001"))).strip("_") or "001"
                            st.download_button(
                                f"Sheet {live_meta.get('SHEET', '')} PDF",
                                data=preview_pdf_bytes,
                                file_name=f"CTR_Sheet_{safe_sh}_A3.pdf",
                                mime="application/pdf",
                                key=f"stage_dl_pdf_{ver}_{selected_idx}",
                                width="stretch",
                            )

            if canvas_zone is None and data_zone is None:
                st.info("Both **Editor** and **Preview** are toggled off. Enable either toggle under **IV. Canvas & Editor** in the left panel (or the top bar when collapsed).")

        # ===================================================================
        # VIEW 02: TITLE BLOCK SPECIFICATION & REVISION LOG
        # ===================================================================
        elif active_view == "02 · Title Block & Revisions":
            tcol1, tcol2 = st.columns([1.35, 1.0], gap="medium")

            with tcol1:
                with st.container(border=True):
                    st.markdown('<div class="nav-eyebrow">Drawing Metadata &amp; Bottom Title Block</div>', unsafe_allow_html=True)
                    f1, f2, f3 = st.columns(3)
                    meta["HEADING"] = f1.text_input("Top Sheet Heading", meta.get("HEADING", ""), key=f"h_{ver}_{selected_idx}")
                    meta["STATION"] = f2.text_input("Station Name", meta.get("STATION", ""), key=f"st_{ver}_{selected_idx}")
                    meta["LOCATION"] = f3.text_input("Rack / Location ID", meta.get("LOCATION", ""), key=f"loc_{ver}_{selected_idx}")

                    meta["RAILWAY"] = f1.text_input("Railway Zone", meta.get("RAILWAY", "E.Co.R."), key=f"rly_{ver}_{selected_idx}")
                    meta["DIVISION"] = f2.text_input("Division", meta.get("DIVISION", "DIV-KUR"), key=f"div_{ver}_{selected_idx}")
                    meta["TITLE"] = f3.text_input("Drawing Title", meta.get("TITLE", ""), key=f"ttl_{ver}_{selected_idx}")

                    meta["DRG_NO"] = f1.text_input("Drawing Number", meta.get("DRG_NO", ""), key=f"drg_{ver}_{selected_idx}")
                    meta["DRG_SUB"] = f2.text_input("Sub-Code", meta.get("DRG_SUB", "OD"), key=f"sub_{ver}_{selected_idx}")
                    meta["SHEET"] = f3.text_input("Sheet Number", meta.get("SHEET", ""), key=f"sh_{ver}_{selected_idx}")

                    meta["PREPARED_BY"] = f1.text_input("Prepared By", meta.get("PREPARED_BY", ""), key=f"prep_{ver}_{selected_idx}")
                    meta["DRAWN_BY"] = f2.text_input("Drawn By", meta.get("DRAWN_BY", ""), key=f"drwn_{ver}_{selected_idx}")
                    meta["PINS_PER_ROW"] = str(
                        f3.number_input(
                            "Horizontal Pin Scale",
                            min_value=8,
                            max_value=72,
                            value=int(meta.get("PINS_PER_ROW", 36) or 36),
                            key=f"pins_{ver}_{selected_idx}",
                        )
                    )

                    meta["CHECKED_1"] = f1.text_input("Checked By (Left)", meta.get("CHECKED_1", ""), key=f"chk1_{ver}_{selected_idx}")
                    meta["CHECKED_2"] = f2.text_input("Checked By (Right)", meta.get("CHECKED_2", ""), key=f"chk2_{ver}_{selected_idx}")
                    meta["APPROVED_BY"] = f3.text_input("Approved By", meta.get("APPROVED_BY", ""), key=f"app_{ver}_{selected_idx}")

                    meta["SIP_REF"] = st.text_input("SIP & PCSTE Reference Line", meta.get("SIP_REF", ""), key=f"sip_{ver}_{selected_idx}")

                    norm_live_t2 = normalize_editor_df(current_live_df)
                    st.session_state["sheets"][selected_idx] = (dict(meta), norm_live_t2)
                    st.session_state["base_sheets"][selected_idx] = (dict(meta), norm_live_t2.copy())

            with tcol2:
                with st.container(border=True):
                    st.markdown('<div class="nav-eyebrow">Left-Most Alteration &amp; Revision Ledger</div>', unsafe_allow_html=True)
                    edited_alts_df = st.data_editor(
                        st.session_state["base_alterations"],
                        num_rows="dynamic",
                        width="stretch",
                        height=320,
                        key=f"alt_editor_{ver}",
                        column_config={
                            "AltNo": st.column_config.TextColumn("Rev #", width="small"),
                            "Date": st.column_config.TextColumn("Date", width="small"),
                            "Particulars": st.column_config.TextColumn("Particulars of Alteration", width="large"),
                            "Sign": st.column_config.TextColumn("Sign", width="small"),
                        },
                    )
                    st.session_state["alterations"] = normalize_alterations_df(edited_alts_df)
                    st.caption("Entries appear vertically inside the left-most ALTERATION column of every exported sheet.")

        # ===================================================================
        # VIEW 03: SYMBOL REPOSITORY & CAD CONVERTER CONFIGURATION
        # ===================================================================
        elif active_view == "03 · Symbol Repository":
            scol1, scol2 = st.columns([1.45, 1.0], gap="medium")

            with scol1:
                with st.container(border=True):
                    st.markdown(
                        f'<div class="nav-eyebrow">Permanent Repository (Symbol_Library/) — {len(permanent_symbols)} Loaded</div>',
                        unsafe_allow_html=True,
                    )
                    st.caption(
                        "Loads PNG/JPG/WEBP/BMP (and optional DXF) assets from your GitHub `Symbol_Library/` (or `symbols/`) folder. "
                        "Reference by filename stem (e.g., `CHARGER`, `QBAT`, `QN1 12F-4B`) from the **Symbol** dropdown. "
                        "Multi-position symbols automatically suppress top grouping brackets."
                    )
                    if resolved_sym_dirs:
                        st.caption("Scanned folder(s): " + ", ".join(f"`{d}`" for d in resolved_sym_dirs))
                    if permanent_symbols:
                        disp_perm = prepare_symbols_for_render(
                            permanent_symbols, st.session_state.get("symbol_ink_mode", "dark_crisp")
                        )
                        gcols = st.columns(5)
                        for idx_s, (kw, img) in enumerate(disp_perm.items()):
                            with gcols[idx_s % 5]:
                                st.image(img, caption=kw, width=82)
                    else:
                        st.info(
                            "No PNG/JPG/WEBP/BMP files found in `Symbol_Library/` on this server. "
                            "Add symbol images to your GitHub `Symbol_Library/` folder and redeploy."
                        )

                    if st.session_state["symbols"]:
                        st.markdown(
                            f'<div class="nav-eyebrow" style="margin-top:12px;">Session-Loaded Symbols ({len(st.session_state["symbols"])})</div>',
                            unsafe_allow_html=True,
                        )
                        disp_sess = prepare_symbols_for_render(
                            st.session_state["symbols"], st.session_state.get("symbol_ink_mode", "dark_crisp")
                        )
                        gcols2 = st.columns(5)
                        for idx_s, (kw, img) in enumerate(list(disp_sess.items())):
                            with gcols2[idx_s % 5]:
                                st.image(img, caption=kw, width=82)
                                if st.button("Remove", key=f"rm_sym_{kw}", width="stretch"):
                                    st.session_state["symbols"].pop(kw, None)
                                    st.rerun()

            with scol2:
                with st.container(border=True):
                    st.markdown('<div class="nav-eyebrow">Upload Session Symbol</div>', unsafe_allow_html=True)
                    s_kw = st.text_input("Symbol Identifier", placeholder="e.g., CHARGER, CHOKE, FUSE", key="repo_sym_kw")
                    s_file = st.file_uploader("Graphic File (Transparent PNG recommended)", type=["png", "jpg", "jpeg", "webp"], key="repo_sym_file")
                    if st.button("Register Symbol", type="primary", width="stretch") and s_kw and s_file:
                        img = _trim_symbol_image(Image.open(s_file))
                        st.session_state["symbols"][s_kw.strip().upper()] = img
                        st.toast(f"Registered `{s_kw.strip().upper()}`.", icon="✅")
                        st.rerun()

                with st.container(border=True):
                    st.markdown('<div class="nav-eyebrow">CAD / Binary DWG Engine</div>', unsafe_allow_html=True)
                    backend_name, backend_msg = detect_dwg_backend(st.session_state["odafc_path"])
                    st.caption(f"DXF Engine (`ezdxf`): **{'Active' if HAS_EZDXF else 'Not Installed'}**")
                    st.caption(f"Native DWG Writer (`ezdwg`): **{'Active' if HAS_EZDWG else 'Not Installed'}**")
                    st.caption(f"Active DWG Backend: **{backend_msg}**")

                    dwg_ver_opts = ["R2000", "R2018"]
                    cur_dv = st.session_state["dwg_version"]
                    st.session_state["dwg_version"] = st.selectbox(
                        "Target Binary DWG Version",
                        options=dwg_ver_opts,
                        index=dwg_ver_opts.index(cur_dv) if cur_dv in dwg_ver_opts else 0,
                        format_func=lambda v: "AutoCAD R2000 / AC1015 (Recommended)" if v == "R2000" else "AutoCAD R2018 / AC1032",
                        key="v3_dwg_ver_sel",
                    )
                    st.session_state["odafc_path"] = st.text_input(
                        "Local ODA File Converter Path (Optional Override)",
                        value=st.session_state["odafc_path"],
                        placeholder=r"C:\Program Files\ODA\ODAFileConverter\ODAFileConverter.exe",
                    )


        # ===================================================================
        # VIEW 04: APPROVE & VERIFY (SYSTEMATIC 3-SECTION DESK · ZERO DUPLICATES)
        # ===================================================================
        else:
            live_meta_vc, live_df_vc = st.session_state["sheets"][selected_idx]
            cur_alts_vc = extract_clean_alterations(st.session_state["alterations"])
            cur_stamp = header_stamp if header_stamp is not None else vc_get_sheet_stamp(
                meta=live_meta_vc,
                df=live_df_vc,
                alterations=cur_alts_vc,
                symbol_placement=st.session_state["symbol_placement"],
                group_style=st.session_state["group_style"],
                symbol_scale=float(st.session_state["symbol_scale"]),
                show_symbol_pin_nums=bool(st.session_state["show_symbol_pin_nums"]),
                symbol_adjustments=st.session_state["symbol_adjustments"],
                sheet_id=selected_idx,
                registry=vc_registry,
                show_stamp=bool(st.session_state.get("vc_show_qr_stamp", True)),
                show_draft_watermark=False,
            )

            _, gh_repo_v, gh_branch_v, _ = _vc_github_config()
            gas_active = _gas_is_configured()
            _, _, gas_root_name = _gas_config()
            gh_active = _vc_is_github_configured()
            lazy_dl_vc = _supports_lazy_download()
            demo_pins_list = _vc_any_default_role_pins()

            d_entry_cur = (vc_registry.get("drawings") or {}).get(cur_stamp["drg_key"])
            revs_cur = (d_entry_cur or {}).get("revisions", [])
            active_pw = (d_entry_cur or {}).get("pending_workflow") if isinstance((d_entry_cur or {}).get("pending_workflow"), dict) else None
            active_pw_stage = str((active_pw or {}).get("stage", "")).upper()
            latest_approved_cur = next(
                (r for r in reversed(revs_cur) if str(r.get("status", "")).upper() == "APPROVED"),
                revs_cur[-1] if revs_cur else None,
            )
            disp_hdr = cur_stamp.get("display_id") or _vc_display_sheet_id(
                cur_stamp.get("station", ""), cur_stamp.get("location", ""), cur_stamp.get("sheet", ""), cur_stamp.get("drg_no", "")
            )

            # ---- SHARED HELPER: DESIGNATION PICKER (USERS_DIRECTORY + MANUAL OVERRIDE) ----
            def _pick_designation(container, label: str, role_code: str, preferred: str, key_id: str) -> str:
                pref_clean = str(preferred or "").strip()
                cands = vc_get_role_designations(
                    role_code,
                    extra_candidates=[pref_clean] if pref_clean else [],
                    pending_wf=div_pending_wf,
                    pending_sigs=div_pending_sigs,
                )
                other_opt = "Other (Type manually)..."
                opts = cands + [other_opt]
                def_idx = 0
                if pref_clean:
                    for idx_c, c_val in enumerate(cands):
                        if _vc_norm_desig(c_val) == _vc_norm_desig(pref_clean):
                            def_idx = idx_c
                            break
                picked = container.selectbox(label, options=opts, index=def_idx, key=f"{key_id}_sel")
                if picked == other_opt:
                    return container.text_input(
                        f"Please enter {label}",
                        value=pref_clean,
                        placeholder="e.g., DSTE/KUR or SR.DSTE/KUR",
                        key=f"{key_id}_txt",
                    ).strip()
                return picked

            # ---- SLIM TOP STATUS BAR (Consistent for Guest & Signed-In · Zero Duplicate Popovers) ----
            cloud_configured = bool(gas_active or gh_active)
            if cloud_configured and not vc_registry_err:
                dot_col, conn_tip = "#16A34A", f"Connected ({gas_root_name}/)" if gas_active else f"GitHub ({gh_repo_v})"
            elif cloud_configured and vc_registry_err:
                dot_col, conn_tip = "#DC2626", "Cloud Sync Error"
            else:
                dot_col, conn_tip = "#D97706", "Local registry/ mode"
            safe_tip = conn_tip.replace('"', "&quot;")

            with st.container(border=True):
                if auth_user:
                    hb1, hb_ref, hb_out = st.columns([3.85, 0.50, 0.85], vertical_alignment="center")
                    stns_badge = ""
                    if auth_user.get("stations"):
                        stns_txt = ", ".join(auth_user["stations"][:4]) + ("…" if len(auth_user["stations"]) > 4 else "")
                        stns_badge = (
                            f' <span style="background:#F1F5F9;color:#334E68;border:1px solid #CBD5E1;'
                            f'padding:1px 7px;border-radius:999px;font-size:0.71rem;font-weight:500;">Stations: {stns_txt}</span>'
                        )
                    name_bit = f" · {auth_user['name']}" if auth_user.get("name") else ""
                    hb1.markdown(
                        f'<div style="display:flex;align-items:center;flex-wrap:wrap;gap:8px;">'
                        f'<span title="{safe_tip}" style="width:9px;height:9px;border-radius:50%;background:{dot_col};display:inline-block;cursor:help;"></span>'
                        f'<span style="font-size:0.86rem;font-weight:700;color:#0F3D4C;">{auth_user["designation"]}</span>'
                        f'<span style="font-size:0.78rem;color:#64748B;">({auth_user["role_label"]}{name_bit})</span>'
                        f'{stns_badge}</div>',
                        unsafe_allow_html=True,
                    )
                    if hb_ref.button("↻", width="stretch", key="vc_btn_refresh_reg", help="Refresh cloud registry"):
                        st.session_state.pop("_vc_snapshot_cache", None)
                        st.session_state.pop("_vc_rev_pdf_cache", None)
                        vc_load_registry(force_refresh=True, station=str(live_meta_vc.get("STATION", "")).strip())
                        st.toast("Refreshed.", icon="🔄")
                        st.rerun()
                    if hb_out.button("Sign Out", width="stretch", key="vc_btn_sign_out"):
                        vc_sign_out_user()
                        st.rerun()
                else:
                    hb1, hb_ref = st.columns([4.6, 0.55], vertical_alignment="center")
                    hb1.markdown(
                        f'<div style="display:flex;align-items:center;flex-wrap:wrap;gap:8px;">'
                        f'<span title="{safe_tip}" style="width:9px;height:9px;border-radius:50%;background:{dot_col};display:inline-block;cursor:help;"></span>'
                        f'<span style="font-size:0.86rem;font-weight:700;color:#0F3D4C;">Verify, Download &amp; Approvals</span>'
                        f'<span style="background:#ECFDF5;color:#166534;border:1px solid #BBF7D0;'
                        f'padding:1px 8px;border-radius:999px;font-size:0.71rem;font-weight:600;">Verify &amp; Download Open (No Login)</span></div>',
                        unsafe_allow_html=True,
                    )
                    if hb_ref.button("↻", width="stretch", key="vc_btn_refresh_reg_guest", help="Refresh registry"):
                        st.session_state.pop("_vc_snapshot_cache", None)
                        st.session_state.pop("_vc_rev_pdf_cache", None)
                        st.session_state.pop("_vc_verified_pdf_memo", None)
                        vc_load_registry(force_refresh=True, station=str(live_meta_vc.get("STATION", "")).strip())
                        st.toast("Refreshed.", icon="🔄")
                        st.rerun()

            if vc_registry_err:
                st.error(f"Cloud sync error: {vc_registry_err}")

            # ---- CLEAN 2-SECTION NAVIGATION BAR ----
            VC_SECTIONS = [
                "1 · Verify & Download",
                "2 · Approve & Sign Desk",
            ]
            if st.session_state.get("vc_section_nav") not in VC_SECTIONS:
                st.session_state["vc_section_nav"] = VC_SECTIONS[1] if auth_user else VC_SECTIONS[0]
            active_vc_sec = st.radio(
                "Approve & Verify Section",
                options=VC_SECTIONS,
                horizontal=True,
                label_visibility="collapsed",
                key="vc_section_nav",
            )

            # ===============================================================
            # SECTION 2: APPROVE & SIGN DESK
            # ===============================================================
            if active_vc_sec == VC_SECTIONS[1]:
                if not auth_user:
                    sp_l, sp_mid, sp_r = st.columns([0.75, 2.2, 0.75])
                    with sp_mid:
                        with st.container(border=True):
                            st.markdown('<div class="nav-eyebrow">Sign In to Your Approval Desk</div>', unsafe_allow_html=True)
                            st.caption(
                                "Sign in once with your designation and PIN to review, download signing copies, "
                                "upload signed PDFs (USB DSC or manual scan), and forward or approve drawings."
                            )
                            si_role = st.radio(
                                "Role",
                                options=["SSE", "ASTE/DSTE", "Dy.CSTE/Sr.DSTE"],
                                horizontal=True,
                                key="vc_signin_role",
                            )
                            si_role_code = vc_normalize_role(si_role)
                            si_def_pref = {
                                "SSE": str(live_meta_vc.get("CHECKED_1", "") or "SSE/S/C/HND"),
                                "ASTE": str(live_meta_vc.get("CHECKED_2", "") or "ASTE/C/BBS"),
                                "APPROVER": str(live_meta_vc.get("APPROVED_BY", "") or "DY.CSTE/C/BBS"),
                            }[si_role_code]
                            c_des, c_pin = st.columns([1.35, 1.0])
                            si_desig = _pick_designation(c_des, "Your Designation", si_role_code, si_def_pref, f"vc_si_desig_{si_role_code}")
                            si_pin_lbl = f"Personal PIN ({si_desig})" if vc_user_has_personal_pin(si_role_code, si_desig) else f"{si_role} PIN"
                            si_pin = c_pin.text_input(si_pin_lbl, type="password", placeholder="Enter PIN", key="vc_signin_pin")
                            if st.button("Sign In to My Desk", type="primary", width="stretch", key="vc_btn_sign_in"):
                                ok_li, msg_li = vc_sign_in_user(si_role, si_desig, si_pin)
                                if ok_li:
                                    st.toast(msg_li, icon="✅")
                                    st.rerun()
                                else:
                                    st.error(msg_li)
                            if demo_pins_list:
                                st.caption(
                                    "Demo PINs active (" + ", ".join(f"`{d}`" for d in demo_pins_list) + "). "
                                    "Configure `SSE_PIN`, `ASTE_PIN`, `APPROVER_PIN` or `Personal_PIN` in `CTR_Users_Directory`."
                                )
                else:
                    my_role = auth_user["role"]          # SSE | ASTE | APPROVER
                    my_desig = auth_user["designation"]
                    my_pin = auth_user["pin"]

                    # ---- STEP 1: PERSONAL PENDING INBOX ----
                    cur_my_wf, cur_my_sigs = vc_get_personal_pending_items(
                        auth_user, div_pending_wf, div_pending_sigs, tray_mode="Pending With Me"
                    )
                    desk_wf_cnt = len(cur_my_wf)
                    desk_sig_cnt = len(cur_my_sigs) if my_role == "APPROVER" else 0
                    desk_total = desk_wf_cnt + desk_sig_cnt

                    desk_scope_lbl = my_desig
                    if my_role == "APPROVER":
                        inbox_title = f"Step 1 · Pending Desk — {desk_scope_lbl} ({desk_wf_cnt} Approval · {desk_sig_cnt} Signed PDF Upload)"
                    elif my_role == "ASTE":
                        inbox_title = f"Step 1 · Pending Desk — {desk_scope_lbl} ({desk_wf_cnt} Pending Check & Sign)"
                    else:
                        inbox_title = f"Step 1 · Pending Desk — {desk_scope_lbl} ({desk_wf_cnt} Returned to You)"

                    inbox_exp = (desk_total > 0) if my_role == "SSE" else bool(st.session_state.get("_vc_inbox_expanded", True))
                    with st.expander(inbox_title, expanded=inbox_exp):

                        inbox_pool_for_stns = [
                            it for it in (div_pending_wf + div_pending_sigs)
                            if vc_user_station_matches(auth_user.get("stations"), it)
                        ]
                        avail_stns = sorted({
                            str(it.get("station", "") or it.get("station_slug", "")).strip()
                            for it in inbox_pool_for_stns
                            if str(it.get("station", "") or it.get("station_slug", "")).strip()
                        })
                        tf1, tf2 = st.columns([1.3, 1.2], vertical_alignment="bottom")
                        tray_opts = ["Pending With Me", "Sent / Tracking"]
                        tray_mode = tf1.radio(
                            "Tray",
                            options=tray_opts,
                            horizontal=True,
                            label_visibility="collapsed",
                            key=f"vc_my_tray_{my_role}",
                        )
                        pick_stn = tf2.selectbox(
                            "Station",
                            options=["All Stations"] + avail_stns,
                            index=0,
                            label_visibility="collapsed",
                            key="vc_my_stn_filter",
                        )

                        shown_wf, shown_sigs = vc_get_personal_pending_items(
                            auth_user,
                            div_pending_wf,
                            div_pending_sigs,
                            tray_mode=tray_mode,
                            station_filter=pick_stn,
                        )

                        def _render_compact_wf_list(items_list: List[Dict]):
                            if not items_list:
                                if tray_mode == "Sent / Tracking":
                                    st.caption("No drawings forwarded by you are currently in transit.")
                                elif my_role == "SSE":
                                    st.caption("No returned drawings. Use **Step 2 · Action Workspace** below to lock and forward the active sheet.")
                                else:
                                    st.caption("All clear — no drawings are currently pending with you.")
                                return
                            q_rows = [
                                {
                                    "Station": it.get("station", ""),
                                    "Drawing": f"{it.get('location', '')} / SH-{it.get('sheet', '')}",
                                    "Rev": it.get("target_rev", ""),
                                    "From" if tray_mode == "Pending With Me" else "Pending With": (
                                        (_vc_item_from_user(it) or "—")
                                        if tray_mode == "Pending With Me"
                                        else (_vc_item_pending_with(it) or "Unassigned")
                                    ),
                                    "Particulars / Remarks": it.get("return_remarks") if it.get("stage") == "RETURNED" else it.get("particulars", ""),
                                }
                                for it in items_list
                            ]
                            sel_i = _vc_render_selectable_table(
                                pd.DataFrame(q_rows),
                                key=f"vc_my_wf_tbl_{my_role}_{tray_mode}_{pick_stn}",
                                height=min(200, 42 + 35 * len(q_rows)),
                            )
                            chosen = items_list[sel_i]
                            b1, b2 = st.columns([2.7, 1.0], vertical_alignment="center")
                            b1.caption(
                                f"Selected: **{chosen.get('station', '')} / {chosen.get('location', '')} / SH-{chosen.get('sheet', '')}** · `{chosen.get('target_rev', '')}`"
                            )
                            if b2.button("Open Selected Sheet", type="primary", width="stretch", key="vc_btn_open_my_wf"):
                                snap_p, err_p = vc_load_snapshot(chosen.get("snapshot_path", ""), chosen.get("snapshot_file_id", ""))
                                if snap_p:
                                    _vc_restore_snapshot_into_workbench(selected_idx, snap_p)
                                    st.session_state["_vc_workflow_context_active"] = True
                                    st.session_state["_vc_inbox_expanded"] = False
                                    st.session_state["_vc_show_action_workspace"] = True
                                    st.toast(f"Opened {chosen.get('station', '')} / SH-{chosen.get('sheet', '')} ({chosen.get('target_rev', '')}).", icon="📂")
                                    st.rerun()
                                else:
                                    st.error(err_p or "Could not load pending snapshot.")

                        def _render_compact_sig_list(sigs_list: List[Dict]):
                            if not sigs_list:
                                st.caption("All approved drawings already have their signed PDF uploaded to Google Drive.")
                                return
                            s_rows = [
                                {
                                    "Station": it.get("station", ""),
                                    "Drawing": f"{it.get('location', '')} / SH-{it.get('sheet', '')}",
                                    "Approved Rev": it.get("rev", ""),
                                    "Date": it.get("approved_date", "") or "—",
                                    "Mode": it.get("signature_mode", "") or "—",
                                }
                                for it in sigs_list
                            ]
                            sel_s = _vc_render_selectable_table(
                                pd.DataFrame(s_rows),
                                key=f"vc_my_sig_tbl_{pick_stn}",
                                height=min(200, 42 + 35 * len(s_rows)),
                            )
                            s_item = sigs_list[sel_s]
                            sb1, sb2 = st.columns([2.7, 1.0], vertical_alignment="center")
                            sb1.caption(
                                f"Selected: **{s_item.get('station', '')} / {s_item.get('location', '')} / SH-{s_item.get('sheet', '')}** · `{s_item.get('rev', '')}`"
                            )
                            if sb2.button("Open for Signed PDF Upload →", type="primary", width="stretch", key="vc_btn_open_my_sig"):
                                snap_s, _ = vc_load_snapshot(s_item.get("snapshot_path", ""), s_item.get("snapshot_file_id", ""))
                                if snap_s:
                                    _vc_restore_snapshot_into_workbench(selected_idx, snap_s)
                                else:
                                    cur_m, cur_d = st.session_state["sheets"][selected_idx]
                                    upd_m = dict(cur_m)
                                    upd_m["STATION"] = s_item.get("station", upd_m.get("STATION", ""))
                                    upd_m["LOCATION"] = s_item.get("location", upd_m.get("LOCATION", ""))
                                    upd_m["SHEET"] = s_item.get("sheet", upd_m.get("SHEET", ""))
                                    if s_item.get("drg_no"):
                                        upd_m["DRG_NO"] = s_item["drg_no"]
                                    _commit_df_mutation(selected_idx, upd_m, cur_d)
                                    vc_load_registry(force_refresh=False, station=upd_m["STATION"])
                                st.session_state["_vc_workflow_context_active"] = True
                                st.session_state["_vc_inbox_expanded"] = False
                                st.session_state["_vc_show_action_workspace"] = True
                                st.toast(f"Opened {s_item.get('station', '')} / SH-{s_item.get('sheet', '')} for Signed PDF upload.", icon="📎")
                                st.rerun()

                        if my_role == "APPROVER" and tray_mode == "Pending With Me":
                            mt1, mt2 = st.tabs([
                                f"Pending Approval ({len(shown_wf)})",
                                f"Pending Signed PDF Upload ({len(shown_sigs)})",
                            ])
                            with mt1:
                                _render_compact_wf_list(shown_wf)
                            with mt2:
                                _render_compact_sig_list(shown_sigs)
                        else:
                            _render_compact_wf_list(shown_wf)

                    # ---- STEP 2: FOCUSED ACTION WORKSPACE (Always ready for SSE; on-click for ASTE/Approver) ----
                    show_action = True if my_role == "SSE" else bool(st.session_state.get("_vc_show_action_workspace", False))

                    if show_action:
                        with st.container(border=True):
                            st_lbl_now = vc_format_stage_label(cur_stamp["status"])
                            rev_now = str(cur_stamp.get("rev", "") or "").strip()
                            step2_badge = (
                                st_lbl_now
                                if (
                                    not rev_now
                                    or rev_now.upper() == st_lbl_now.upper()
                                    or str(cur_stamp.get("status", "")).upper() == "DRAFT"
                                )
                                else f"{rev_now} · {st_lbl_now}"
                            )
                            hdr_badge_html = (
                                f'<div style="display:flex;align-items:center;flex-wrap:wrap;gap:8px;">'
                                f'<span style="font-size:0.86rem;font-weight:700;color:#0F3D4C;">Step 2 · Action Workspace — {disp_hdr}</span>'
                                f'<span style="background:#F1F5F9;color:#334E68;border:1px solid #CBD5E1;'
                                f'padding:2px 8px;border-radius:999px;font-size:0.72rem;font-weight:600;">'
                                f'{step2_badge}</span></div>'
                            )
                            if my_role == "SSE":
                                st.markdown(hdr_badge_html, unsafe_allow_html=True)
                            else:
                                ah1, ah2 = st.columns([4.0, 0.7], vertical_alignment="center")
                                ah1.markdown(hdr_badge_html, unsafe_allow_html=True)
                                if ah2.button("✕ Close", width="stretch", key="vc_btn_close_action_ws"):
                                    st.session_state["_vc_show_action_workspace"] = False
                                    st.session_state["_vc_inbox_expanded"] = True
                                    st.rerun()

                            # Only 2 non-duplicate inline inspection toggles (Revision History lives cleanly in Section 3!)
                            dt1, dt2 = st.columns(2)
                            show_prev_now = dt1.toggle("Preview A3 Drawing", value=False, key="vc_ws_prev_tog")
                            has_audit = bool(active_pw and active_pw.get("audit_trail"))
                            show_audit_now = dt2.toggle(
                                f"Audit Trail ({len(active_pw['audit_trail'])})" if has_audit else "Audit Trail",
                                value=False,
                                disabled=not has_audit,
                                key="vc_ws_audit_tog",
                            )

                            if show_prev_now:
                                prev_meta, prev_df, prev_alts = live_meta_vc, live_df_vc, cur_alts_vc
                                prev_place = st.session_state["symbol_placement"]
                                prev_grp = st.session_state["group_style"]
                                prev_scale = float(st.session_state["symbol_scale"])
                                prev_pins = bool(st.session_state["show_symbol_pin_nums"])
                                prev_adjs = st.session_state["symbol_adjustments"]
                                prev_sid = selected_idx
                                if active_pw and active_pw_stage in ("PENDING_ASTE", "PENDING_APPROVAL") and not cur_stamp.get("matched_pending"):
                                    snap_prev, _ = vc_load_snapshot(active_pw.get("snapshot_path", ""), active_pw.get("snapshot_file_id", ""))
                                    if snap_prev:
                                        prev_meta = dict(DEFAULT_META)
                                        prev_meta.update(snap_prev.get("meta") or {})
                                        prev_df = normalize_editor_df(pd.DataFrame(snap_prev.get("rows", []), columns=TERMINAL_COLUMNS))
                                        prev_alts = list(snap_prev.get("alterations") or [])
                                        rs_p = snap_prev.get("render_settings") or {}
                                        prev_place = str(rs_p.get("symbol_placement", prev_place))
                                        prev_grp = str(rs_p.get("group_style", prev_grp))
                                        prev_scale = float(rs_p.get("symbol_scale", prev_scale))
                                        prev_pins = bool(rs_p.get("show_symbol_pin_nums", prev_pins))
                                        prev_adjs = {}
                                        for sk, sv in (rs_p.get("symbol_adjustments") or {}).items():
                                            pts = str(sk).split("|")
                                            if len(pts) == 3:
                                                try:
                                                    prev_adjs[(0, pts[0], int(pts[1]), int(pts[2]))] = dict(sv)
                                                except Exception:
                                                    pass
                                        prev_sid = 0
                                prev_syms = prepare_symbols_for_render(all_symbols, st.session_state.get("symbol_ink_mode", "dark_crisp"))
                                ws_z = st.select_slider(
                                    "Preview Zoom",
                                    options=["100%", "150%", "200%", "250%"],
                                    value="100%",
                                    key="vc_ws_prev_zoom",
                                )
                                ws_z_pct = int(ws_z.rstrip("%"))
                                ws_scale = 1.35 if ws_z_pct <= 100 else (2.2 if ws_z_pct <= 150 else 2.8)
                                prev_imgs = _get_cached_artifact(
                                    "tab04_inline_preview",
                                    f"{cur_stamp.get('short_hash', '')}|{ws_z_pct}|{st.session_state.get('cable_continuity_mode', 'star_ref')}",
                                    lambda: render_pdf_preview_bytes(
                                        generate_ctr_pdf(
                                            [(prev_meta, prev_df)], prev_syms, alterations=prev_alts,
                                            symbol_placement=prev_place, group_style=prev_grp,
                                            auto_match_keys=custom_symbol_keys, symbol_scale=prev_scale,
                                            show_symbol_pin_nums=prev_pins, symbol_adjustments=prev_adjs,
                                            sheet_ids=[prev_sid], vc_stamps=[cur_stamp],
                                            cable_continuity_mode=st.session_state.get("cable_continuity_mode", "star_ref"),
                                        ),
                                        scale=ws_scale,
                                    ),
                                )
                                if prev_imgs:
                                    for p_i, p_img in enumerate(prev_imgs, start=1):
                                        _render_zoomable_preview_image(p_img, zoom_pct=ws_z_pct, caption=f"A3 Sheet — Page {p_i} of {len(prev_imgs)}")
                                else:
                                    st.info("Please use **Tab 01** or export A3 PDF from the top bar to view the drawing.")

                            if show_audit_now and has_audit:
                                st.dataframe(pd.DataFrame(active_pw["audit_trail"]), hide_index=True, width="stretch")

                            st.markdown('<div style="border-top:1px solid #E2E8F0;margin:8px 0 10px 0;"></div>', unsafe_allow_html=True)

                            # Helper: inspect an uploaded PDF (1-sheet OR multi-sheet) strictly against Drive records
                            def _render_pdf_upload_guard(
                                up_file,
                                exp_dkey: str,
                                exp_hashes: List[str],
                                exp_rev: str,
                                exp_stn: str,
                                exp_loc: str,
                                exp_sh: str,
                                guard_key: str,
                                role_stage: str = "",
                            ) -> Tuple[bool, str]:
                                st.session_state[f"{guard_key}_is_multi"] = False
                                st.session_state[f"{guard_key}_scan_map"] = {}
                                if up_file is None:
                                    return True, ""
                                pdf_b_chk = up_file.getvalue()
                                ext_chk = vc_extract_pdf_sheets(pdf_b_chk)
                                is_multi_pdf = (
                                    len(ext_chk.get("sheets", [])) > 1
                                    or (ext_chk.get("total_pages", 0) > 1 and (len(ext_chk.get("sheets", [])) + len(ext_chk.get("untagged_pages", []))) > 1)
                                )
                                if is_multi_pdf and role_stage:
                                    st.session_state[f"{guard_key}_is_multi"] = True
                                    scan_map_in: Dict[int, str] = {}
                                    for up_pg in ext_chk.get("untagged_pages", []):
                                        scan_map_in[up_pg] = st.session_state.get(f"{guard_key}_pg_{up_pg}", "")
                                    pkg_ok, pkg_msg, pkg_info = vc_validate_pdf_package(
                                        pdf_bytes=pdf_b_chk,
                                        role_stage=role_stage,
                                        registry=vc_registry,
                                        expected_dkey=exp_dkey,
                                        manual_page_hashes=scan_map_in,
                                        filename=up_file.name,
                                    )
                                    if pkg_info.get("table_rows"):
                                        st.dataframe(
                                            pd.DataFrame(pkg_info["table_rows"]),
                                            hide_index=True,
                                            width="stretch",
                                            height=min(240, 42 + 35 * len(pkg_info["table_rows"])),
                                        )
                                    if pkg_info.get("unconfirmed_pages"):
                                        st.warning(
                                            f"⚠️ {len(pkg_info['unconfirmed_pages'])} scanned page(s) have no readable text layer. "
                                            "Enter each page's printed 8-character hash below to verify against Drive:"
                                        )
                                        for up_pg in pkg_info["unconfirmed_pages"]:
                                            scan_map_in[up_pg] = st.text_input(
                                                f"Page {up_pg} printed 8-char Hash",
                                                placeholder="e.g., 78F26515",
                                                key=f"{guard_key}_pg_{up_pg}",
                                            )
                                        st.session_state[f"{guard_key}_scan_map"] = scan_map_in
                                        pkg_ok, pkg_msg, pkg_info = vc_validate_pdf_package(
                                            pdf_bytes=pdf_b_chk,
                                            role_stage=role_stage,
                                            registry=vc_registry,
                                            expected_dkey=exp_dkey,
                                            manual_page_hashes=scan_map_in,
                                            filename=up_file.name,
                                        )
                                    if pkg_ok:
                                        st.success(f"✅ {pkg_msg}")
                                        return True, ""
                                    st.error(f"⛔ {pkg_msg}")
                                    return False, ""

                                conf_key = f"{guard_key}_scan_hash"
                                pre_ok, pre_msg, pre_info = vc_validate_uploaded_pdf(
                                    pdf_bytes=pdf_b_chk,
                                    expected_dkey=exp_dkey,
                                    expected_hashes=exp_hashes,
                                    expected_rev=exp_rev,
                                    expected_station=exp_stn,
                                    expected_location=exp_loc,
                                    expected_sheet=exp_sh,
                                    manual_confirm_hash=st.session_state.get(conf_key, ""),
                                    filename=up_file.name,
                                )
                                st_code = pre_info.get("status", "")
                                if pre_ok:
                                    st.success(f"✅ {pre_msg}")
                                    return True, st.session_state.get(conf_key, "")

                                if st_code in ("NO_TAG_NEED_CONFIRM", "NO_TAG_MISMATCH"):
                                    prim_h = next((str(h).strip().upper()[:8] for h in exp_hashes if str(h or "").strip()), "")
                                    st.warning(
                                        f"⚠️ No CTR Studio hash metadata detected inside **`{up_file.name}`** "
                                        f"(image-only scan or external drawing · File SHA `{pre_info.get('file_sha8', '')}`)."
                                    )
                                    conf_val = st.text_input(
                                        f"Confirm 8-character Hash printed on scanned sheet (Expected: {prim_h})",
                                        placeholder=f"Type {prim_h} from the ALTERATION box of the scanned sheet",
                                        key=conf_key,
                                    )
                                    re_ok, re_msg, _ = vc_validate_uploaded_pdf(
                                        pdf_bytes=pdf_b_chk,
                                        expected_dkey=exp_dkey,
                                        expected_hashes=exp_hashes,
                                        expected_rev=exp_rev,
                                        expected_station=exp_stn,
                                        expected_location=exp_loc,
                                        expected_sheet=exp_sh,
                                        manual_confirm_hash=conf_val,
                                        filename=up_file.name,
                                    )
                                    if re_ok:
                                        st.success(f"✅ {re_msg}")
                                        return True, conf_val
                                    if conf_val.strip():
                                        st.error(re_msg)
                                    return False, conf_val

                                st.error(f"⛔ {pre_msg}")
                                # Offer 1-click switch if the uploaded PDF matches another drawing in the pending desk
                                pdf_dk_m = pre_info.get("pdf_dkey", "")
                                pdf_h_m = pre_info.get("pdf_hash", "")
                                matched_item = None
                                matched_kind = ""
                                for it_w in div_pending_wf:
                                    if (pdf_dk_m and str(it_w.get("dkey", "")).upper() == pdf_dk_m) or (
                                        pdf_h_m and str(it_w.get("draft_short_hash", "")).upper() == pdf_h_m
                                    ):
                                        matched_item, matched_kind = it_w, "wf"
                                        break
                                if matched_item is None and my_role == "APPROVER":
                                    for it_s in div_pending_sigs:
                                        if (pdf_dk_m and str(it_s.get("dkey", "")).upper() == pdf_dk_m) or (
                                            pdf_h_m and str(it_s.get("short_hash", "")).upper() == pdf_h_m
                                        ):
                                            matched_item, matched_kind = it_s, "sig"
                                            break
                                if matched_item is not None:
                                    sw_lbl = (
                                        f"Switch Workspace to Matching Drawing: "
                                        f"{matched_item.get('station', '')} / {matched_item.get('location', '')} / SH-{matched_item.get('sheet', '')}"
                                    )
                                    if st.button(sw_lbl, width="stretch", key=f"{guard_key}_switch_match"):
                                        snap_m, err_m = vc_load_snapshot(
                                            matched_item.get("snapshot_path", ""),
                                            matched_item.get("snapshot_file_id", ""),
                                        )
                                        if snap_m:
                                            _vc_restore_snapshot_into_workbench(selected_idx, snap_m)
                                            st.session_state["_vc_workflow_context_active"] = True
                                            st.session_state["_vc_inbox_expanded"] = False
                                            st.session_state["_vc_show_action_workspace"] = True
                                            st.toast(f"Switched to {matched_item.get('station', '')} / SH-{matched_item.get('sheet', '')}.", icon="📂")
                                            st.rerun()
                                        else:
                                            st.error(err_m or "Could not load matching drawing snapshot.")
                                return False, ""

                            # Helper: build clean A3 signing PDF with pre-placed clickable AcroForm DSC fields (Sig_SSE, Sig_ASTE, Sig_APPROVER)
                            def _build_clean_signing_pdf_bytes() -> Tuple[bytes, str]:
                                s_meta, s_df, s_alts = live_meta_vc, live_df_vc, cur_alts_vc
                                s_place = st.session_state["symbol_placement"]
                                s_grp = st.session_state["group_style"]
                                s_scale = float(st.session_state["symbol_scale"])
                                s_pins = bool(st.session_state["show_symbol_pin_nums"])
                                s_adjs = st.session_state["symbol_adjustments"]
                                s_sid = selected_idx
                                if active_pw and active_pw_stage in ("PENDING_ASTE", "PENDING_APPROVAL") and not cur_stamp.get("matched_pending"):
                                    snap_s, _ = vc_load_snapshot(active_pw.get("snapshot_path", ""), active_pw.get("snapshot_file_id", ""))
                                    if snap_s:
                                        s_meta = dict(DEFAULT_META)
                                        s_meta.update(snap_s.get("meta") or {})
                                        s_df = normalize_editor_df(pd.DataFrame(snap_s.get("rows", []), columns=TERMINAL_COLUMNS))
                                        s_alts = list(snap_s.get("alterations") or [])
                                        rs_s = snap_s.get("render_settings") or {}
                                        s_place = str(rs_s.get("symbol_placement", s_place))
                                        s_grp = str(rs_s.get("group_style", s_grp))
                                        s_scale = float(rs_s.get("symbol_scale", s_scale))
                                        s_pins = bool(rs_s.get("show_symbol_pin_nums", s_pins))
                                        s_adjs = {}
                                        for sk, sv in (rs_s.get("symbol_adjustments") or {}).items():
                                            pts = str(sk).split("|")
                                            if len(pts) == 3:
                                                try:
                                                    s_adjs[(0, pts[0], int(pts[1]), int(pts[2]))] = dict(sv)
                                                except Exception:
                                                    pass
                                        s_sid = 0
                                sign_stamp = vc_get_sheet_stamp(
                                    meta=s_meta, df=s_df, alterations=s_alts,
                                    symbol_placement=s_place, group_style=s_grp,
                                    symbol_scale=s_scale, show_symbol_pin_nums=s_pins,
                                    symbol_adjustments=s_adjs, sheet_id=s_sid,
                                    registry=vc_registry, show_stamp=True,
                                    show_draft_watermark=False, include_pending=True,
                                )
                                s_syms = prepare_symbols_for_render(all_symbols, st.session_state.get("symbol_ink_mode", "dark_crisp"))
                                stn_s = _vc_safe_slug(s_meta.get("STATION", "GENERAL")).upper()
                                loc_s = _vc_safe_slug(s_meta.get("LOCATION", "GENERAL")).upper()
                                sh_s = _vc_safe_slug(s_meta.get("SHEET", "001"))
                                rev_s = str((active_pw or {}).get("target_rev", "") or sign_stamp.get("rev", "R00"))
                                fname_out = f"{stn_s}_{loc_s}_SH{sh_s}_{rev_s}_FOR_SIGNING.pdf"
                                sign_fp = _sheets_fingerprint(
                                    [(s_meta, s_df)],
                                    alterations=s_alts,
                                    extra_parts=(
                                        _symbols_fingerprint(all_symbols),
                                        st.session_state.get("symbol_ink_mode", "dark_crisp"),
                                        s_place, s_grp, round(s_scale, 3), s_pins,
                                        _adjustments_fingerprint(s_adjs),
                                        sign_stamp.get("rev", ""),
                                        sign_stamp.get("short_hash", ""),
                                        st.session_state.get("cable_continuity_mode", "star_ref"),
                                        "dsc_fields",
                                    ),
                                )
                                pdf_b = _get_cached_artifact(
                                    "vc_clean_signing_pdf",
                                    sign_fp,
                                    lambda: generate_ctr_pdf(
                                        [(s_meta, s_df)], s_syms, alterations=s_alts,
                                        symbol_placement=s_place, group_style=s_grp,
                                        auto_match_keys=custom_symbol_keys, symbol_scale=s_scale,
                                        show_symbol_pin_nums=s_pins, symbol_adjustments=s_adjs,
                                        sheet_ids=[s_sid], vc_stamps=[sign_stamp],
                                        cable_continuity_mode=st.session_state.get("cable_continuity_mode", "star_ref"),
                                        add_dsc_fields=True,
                                    ),
                                )
                                return pdf_b, fname_out

                            # =======================================================
                            # CASE 1: SSE — LEVEL 1 CHECK, DOWNLOAD & UPLOAD SIGNED PDF
                            # =======================================================
                            if my_role == "SSE":
                                if active_pw_stage in ("PENDING_ASTE", "PENDING_APPROVAL"):
                                    target_who = _vc_item_pending_with(active_pw) or (
                                        "ASTE/DSTE" if active_pw_stage == "PENDING_ASTE" else "Dy.CSTE/Sr.DSTE"
                                    )
                                    rev_tag = str((active_pw or {}).get("target_rev", "") or cur_stamp.get("rev", ""))
                                    hash_tag = str((active_pw or {}).get("draft_short_hash", "") or cur_stamp.get("short_hash", ""))
                                    st.success(
                                        f"Revision **{rev_tag}** (`{hash_tag}`) locked & forwarded to **`{target_who}`** ({vc_format_stage_label(active_pw_stage)})."
                                    )
                                    c_pdf, c_fname = _build_clean_signing_pdf_bytes()
                                    st.markdown("**A. Download Signing Copy (with clickable `Sig_SSE` / `Sig_ASTE` / `Sig_APPROVER` DSC boxes)**")
                                    st.download_button(
                                        f"Download A3 Signing PDF ({rev_tag} · {hash_tag})",
                                        data=c_pdf,
                                        file_name=c_fname,
                                        mime="application/pdf",
                                        type="primary",
                                        width="stretch",
                                        key=f"vc_dl_clean_sign_{cur_stamp['drg_key']}_{rev_tag}",
                                    )
                                    if active_pw_stage == "PENDING_ASTE":
                                        st.markdown("**B. Upload SSE Signed PDF (USB DSC or Scanned Manual Sign)**")
                                        has_wf_pdf_s = bool(active_pw.get("workflow_pdf_file_id") or active_pw.get("workflow_pdf_path"))
                                        if has_wf_pdf_s:
                                            st.info(
                                                f"📎 Attached by **`{active_pw.get('workflow_pdf_by', 'SSE')}`**: "
                                                f"`{active_pw.get('workflow_pdf_name', '')}` ({str(active_pw.get('workflow_pdf_at', ''))[:16]}). "
                                                "Re-upload below only if replacing."
                                            )
                                        sse_signed_up = st.file_uploader(
                                            "Select SSE Signed PDF (.pdf)",
                                            type=["pdf"],
                                            key=f"vc_sse_wf_pdf_{cur_stamp['drg_key']}_{rev_tag}",
                                        )
                                        sse_pdf_ok, sse_scan_conf = _render_pdf_upload_guard(
                                            sse_signed_up,
                                            exp_dkey=cur_stamp["drg_key"],
                                            exp_hashes=[hash_tag],
                                            exp_rev=rev_tag,
                                            exp_stn=cur_stamp.get("station", ""),
                                            exp_loc=cur_stamp.get("location", ""),
                                            exp_sh=cur_stamp.get("sheet", ""),
                                            guard_key=f"vc_sse_grd_{cur_stamp['drg_key']}_{rev_tag}",
                                            role_stage="SSE",
                                        )
                                        sse_grd_k = f"vc_sse_grd_{cur_stamp['drg_key']}_{rev_tag}"
                                        if st.button(
                                            "Upload Signed PDF",
                                            type="primary",
                                            disabled=(sse_signed_up is not None and not sse_pdf_ok),
                                            width="stretch",
                                            key=f"vc_btn_sse_att_wf_{cur_stamp['drg_key']}",
                                        ):
                                            if sse_signed_up is None:
                                                st.warning("Please select a signed PDF file first.")
                                            elif st.session_state.get(f"{sse_grd_k}_is_multi"):
                                                ok_wf, msg_wf, _ = vc_attach_workflow_pdf_package(
                                                    role="SSE",
                                                    entered_pin=my_pin,
                                                    signer_name=my_desig,
                                                    pdf_bytes=sse_signed_up.getvalue(),
                                                    orig_filename=sse_signed_up.name,
                                                    manual_page_hashes=st.session_state.get(f"{sse_grd_k}_scan_map"),
                                                )
                                            else:
                                                ok_wf, msg_wf, _ = vc_attach_workflow_pdf(
                                                    role="SSE",
                                                    entered_pin=my_pin,
                                                    station=cur_stamp.get("station", ""),
                                                    location=cur_stamp.get("location", ""),
                                                    sheet_no=cur_stamp.get("sheet", ""),
                                                    signer_name=my_desig,
                                                    pdf_bytes=sse_signed_up.getvalue(),
                                                    orig_filename=sse_signed_up.name,
                                                    manual_confirm_hash=sse_scan_conf,
                                                )
                                                if ok_wf:
                                                    st.success(msg_wf)
                                                    st.toast("SSE signed PDF attached for ASTE/DSTE.", icon="📎")
                                                    st.rerun()
                                                else:
                                                    st.error(msg_wf)
                                else:
                                    if active_pw and active_pw_stage == "RETURNED":
                                        st.error(
                                            f"**Returned by {vc_format_role_label(active_pw.get('returned_role', ''))} (`{active_pw.get('returned_by')}`):** "
                                            f"{active_pw.get('return_remarks', '')}"
                                        )
                                    st.caption(
                                        "1. Lock & forward this sheet below → 2. Download the A3 PDF (with clickable DSC boxes) → "
                                        "3. Sign with USB DSC or manually & upload the signed PDF for ASTE/DSTE."
                                    )
                                    f1, f2 = st.columns(2)
                                    aste_pref = str((active_pw or {}).get("forwarded_to_aste", "") or live_meta_vc.get("CHECKED_2", "") or "ASTE/C/BBS")
                                    fwd_aste = _pick_designation(f1, "Forward To (ASTE/DSTE)", "ASTE", aste_pref, f"vc_fwd_aste_{ver}_{selected_idx}")
                                    pub_part = f2.text_input(
                                        "Particulars of Alteration",
                                        value=str((active_pw or {}).get("particulars", "")) if active_pw_stage == "RETURNED" else "",
                                        placeholder="e.g., Initial Issue or Updated Row B 13–16",
                                        key="vc_pub_part",
                                    )
                                    f3, f4 = st.columns([1.6, 1.15], vertical_alignment="bottom")
                                    sse_rem = f3.text_input(
                                        "Checking / Dispatch Remarks (Optional)",
                                        placeholder="e.g., Checked & signed copy forwarded to ASTE/DSTE",
                                        key="vc_sse_rem",
                                    )
                                    pub_sig_mode = f4.selectbox("Signing Mode", options=SIGNATURE_MODE_OPTIONS, index=0, key="vc_pub_sig_mode")
                                    preview_next_rev = (
                                        str(active_pw.get("target_rev", "")).strip().upper()
                                        if (active_pw_stage == "RETURNED" and active_pw and active_pw.get("target_rev"))
                                        else _next_revision_code(revs_cur, alterations=cur_alts_vc)
                                    )
                                    st.caption(
                                        f"Revision **`{preview_next_rev}`** ({datetime.datetime.now().strftime('%d-%m-%Y')}) "
                                        "will be logged automatically in the upper **ALTERATION** column."
                                    )

                                    if st.button(f"Lock & Forward to {fwd_aste or 'ASTE/DSTE'}", type="primary", width="stretch", key="vc_btn_sse_fwd"):
                                        ok_s, msg_s, _ = vc_sse_submit_for_checking(
                                            entered_pin=my_pin,
                                            meta=live_meta_vc,
                                            df=live_df_vc,
                                            alterations=cur_alts_vc,
                                            sse_name=my_desig,
                                            particulars=pub_part,
                                            sse_remarks=sse_rem,
                                            signature_mode=pub_sig_mode,
                                            auto_append_alt=True,
                                            symbol_placement=st.session_state["symbol_placement"],
                                            group_style=st.session_state["group_style"],
                                            symbol_scale=float(st.session_state["symbol_scale"]),
                                            show_symbol_pin_nums=bool(st.session_state["show_symbol_pin_nums"]),
                                            symbol_adjustments=st.session_state["symbol_adjustments"],
                                            sheet_id=selected_idx,
                                            forward_to_aste=fwd_aste,
                                        )
                                        if ok_s:
                                            last_fwd = st.session_state.get("_vc_last_sse_forward") or {}
                                            if isinstance(last_fwd.get("alterations"), list):
                                                alt_df_locked = normalize_alterations_df(last_fwd["alterations"])
                                                st.session_state["base_alterations"] = alt_df_locked.copy()
                                                st.session_state["alterations"] = alt_df_locked.copy()
                                                st.session_state["data_version"] += 1
                                                _refresh_undo_checkpoint()
                                            st.session_state["_vc_workflow_context_active"] = True
                                            st.session_state["_vc_show_action_workspace"] = True
                                            st.session_state["_vc_inbox_expanded"] = False
                                            st.toast(f"Locked & forwarded to {fwd_aste or 'ASTE/DSTE'} — download signing PDF below.", icon="✅")
                                            st.rerun()
                                        else:
                                            st.error(msg_s)

                            # =======================================================
                            # CASE 2: ASTE/DSTE — LEVEL 2 DOWNLOAD, SIGN & UPLOAD PDF
                            # =======================================================
                            elif my_role == "ASTE":
                                if active_pw_stage != "PENDING_ASTE":
                                    st.info(
                                        f"This sheet is currently **{st_lbl_now}** and does not require ASTE/DSTE action. "
                                        "Select a pending drawing from **Step 1 · Pending Desk** above."
                                    )
                                else:
                                    st.caption(
                                        f"Sent by **{active_pw.get('sse_checked_by', '—')}** ({str(active_pw.get('sse_checked_at', ''))[:16]}) · "
                                        f"Particulars: *{active_pw.get('particulars', '—')}* · SSE Remarks: *{active_pw.get('sse_remarks', '—')}*"
                                    )

                                    st.markdown("**A. Download PDF for ASTE/DSTE Signing**")
                                    carried_pdf_a, carried_fname_a, _ = vc_fetch_workflow_pdf(active_pw)
                                    if carried_pdf_a:
                                        st.caption(
                                            f"📎 Received SSE signed PDF: `{carried_fname_a}`. "
                                            "Apply your USB DSC inside `Sig_ASTE` (preserves SSE's signature) or sign manually."
                                        )
                                        st.download_button(
                                            f"Download SSE Signed PDF ({active_pw.get('target_rev', '')})",
                                            data=carried_pdf_a,
                                            file_name=carried_fname_a,
                                            mime="application/pdf",
                                            width="stretch",
                                            key=f"vc_dl_aste_carried_{cur_stamp['drg_key']}",
                                        )
                                    else:
                                        c_pdf_a, c_fname_a = _build_clean_signing_pdf_bytes()
                                        st.caption("No SSE PDF attached yet — download the clean A3 PDF with clickable DSC boxes below.")
                                        st.download_button(
                                            f"Download A3 Signing PDF ({active_pw.get('target_rev', '')})",
                                            data=c_pdf_a,
                                            file_name=c_fname_a,
                                            mime="application/pdf",
                                            width="stretch",
                                            key=f"vc_dl_aste_reprint_{cur_stamp['drg_key']}",
                                        )

                                    st.markdown("**B. Upload ASTE/DSTE Signed PDF & Forward to Dy.CSTE/Sr.DSTE**")
                                    aste_rev_t = str(active_pw.get("target_rev", "") or cur_stamp.get("rev", ""))
                                    aste_hash_t = str(active_pw.get("draft_short_hash", "") or cur_stamp.get("short_hash", ""))
                                    aste_signed_up = st.file_uploader(
                                        "Upload ASTE/DSTE Signed PDF (USB DSC or Scanned Manual Sign — Optional if sending physical hard copy)",
                                        type=["pdf"],
                                        key=f"vc_aste_wf_pdf_{cur_stamp['drg_key']}_{aste_rev_t}",
                                    )
                                    aste_pdf_ok, aste_scan_conf = _render_pdf_upload_guard(
                                        aste_signed_up,
                                        exp_dkey=cur_stamp["drg_key"],
                                        exp_hashes=[aste_hash_t],
                                        exp_rev=aste_rev_t,
                                        exp_stn=cur_stamp.get("station", ""),
                                        exp_loc=cur_stamp.get("location", ""),
                                        exp_sh=cur_stamp.get("sheet", ""),
                                        guard_key=f"vc_aste_grd_{cur_stamp['drg_key']}_{aste_rev_t}",
                                        role_stage="ASTE",
                                    )
                                    aste_grd_k = f"vc_aste_grd_{cur_stamp['drg_key']}_{aste_rev_t}"
                                    a1, a2 = st.columns(2)
                                    off_pref = str(live_meta_vc.get("APPROVED_BY", "") or "DY.CSTE/C/BBS")
                                    fwd_officer = _pick_designation(a1, "Forward To (Dy.CSTE/Sr.DSTE)", "APPROVER", off_pref, f"vc_fwd_off_{ver}_{selected_idx}")
                                    aste_rem = a2.text_input(
                                        "Remarks (Required if returning to SSE)",
                                        placeholder="e.g., Checked & signed copy forwarded to Dy.CSTE/Sr.DSTE",
                                        key="vc_aste_rem",
                                    )
                                    ab1, ab2 = st.columns([1.6, 1.0])
                                    if ab1.button(
                                        f"Forward to {fwd_officer or 'Dy.CSTE/Sr.DSTE'}",
                                        type="primary",
                                        disabled=(aste_signed_up is not None and not aste_pdf_ok),
                                        width="stretch",
                                        key="vc_btn_aste_fwd",
                                    ):
                                        if aste_signed_up is not None and st.session_state.get(f"{aste_grd_k}_is_multi"):
                                            ok_v, msg_v, _ = vc_attach_workflow_pdf_package(
                                                role="ASTE",
                                                entered_pin=my_pin,
                                                signer_name=my_desig,
                                                pdf_bytes=aste_signed_up.getvalue(),
                                                orig_filename=aste_signed_up.name,
                                                manual_page_hashes=st.session_state.get(f"{aste_grd_k}_scan_map"),
                                                forward_to_officer=fwd_officer,
                                                aste_remarks=aste_rem,
                                            )
                                        else:
                                            ok_v, msg_v, _ = vc_aste_verify_and_forward(
                                                entered_pin=my_pin,
                                                station=cur_stamp.get("station", ""),
                                                location=cur_stamp.get("location", ""),
                                                sheet_no=cur_stamp.get("sheet", ""),
                                                aste_name=my_desig,
                                                aste_remarks=aste_rem,
                                                forward_to_officer=fwd_officer,
                                                workflow_pdf_bytes=(aste_signed_up.getvalue() if aste_signed_up is not None else None),
                                                workflow_pdf_name=(aste_signed_up.name if aste_signed_up is not None else ""),
                                                manual_confirm_hash=aste_scan_conf,
                                            )
                                        if ok_v:
                                            st.session_state["_vc_show_action_workspace"] = False
                                            st.session_state["_vc_inbox_expanded"] = True
                                            st.success(msg_v)
                                            st.toast(f"Forwarded to {fwd_officer or 'Dy.CSTE/Sr.DSTE'}.", icon="✅")
                                            st.rerun()
                                        else:
                                            st.error(msg_v)
                                    if ab2.button(f"↩ Return to {active_pw.get('sse_checked_by', 'SSE')}", width="stretch", key="vc_btn_aste_ret"):
                                        ok_r, msg_r, _ = vc_workflow_return(
                                            role="ASTE",
                                            entered_pin=my_pin,
                                            station=cur_stamp.get("station", ""),
                                            location=cur_stamp.get("location", ""),
                                            sheet_no=cur_stamp.get("sheet", ""),
                                            returned_by=my_desig,
                                            return_remarks=aste_rem,
                                        )
                                        if ok_r:
                                            st.session_state["_vc_show_action_workspace"] = False
                                            st.session_state["_vc_inbox_expanded"] = True
                                            st.warning(msg_r)
                                            st.toast("Returned to SSE with remarks.", icon="↩️")
                                            st.rerun()
                                        else:
                                            st.error(msg_r)

                            # =======================================================
                            # CASE 3: DY.CSTE/SR.DSTE — LEVEL 3 DOWNLOAD, SIGN & PUBLISH
                            # =======================================================
                            elif my_role == "APPROVER":
                                if active_pw_stage == "PENDING_APPROVAL":
                                    st.caption(
                                        f"SSE: **{active_pw.get('sse_checked_by', '—')}** → ASTE/DSTE: **{active_pw.get('aste_verified_by', '—')}** · "
                                        f"Particulars: *{active_pw.get('particulars', '—')}*"
                                    )

                                    st.markdown("**A. Download PDF for Final Approval Signature**")
                                    carried_pdf_o, carried_fname_o, _ = vc_fetch_workflow_pdf(active_pw)
                                    if carried_pdf_o:
                                        st.caption(
                                            f"📎 Received signed PDF from {active_pw.get('workflow_pdf_by', 'ASTE/DSTE')}: `{carried_fname_o}`. "
                                            "Apply your final USB DSC inside `Sig_APPROVER` and upload below."
                                        )
                                        st.download_button(
                                            f"Download Carried Signed PDF ({active_pw.get('target_rev', '')})",
                                            data=carried_pdf_o,
                                            file_name=carried_fname_o,
                                            mime="application/pdf",
                                            width="stretch",
                                            key=f"vc_dl_off_carried_{cur_stamp['drg_key']}",
                                        )
                                    else:
                                        c_pdf_o, c_fname_o = _build_clean_signing_pdf_bytes()
                                        st.caption("Download the clean A3 PDF with clickable DSC boxes below (or sign the physical hard copy).")
                                        st.download_button(
                                            f"Download A3 Signing PDF ({active_pw.get('target_rev', '')})",
                                            data=c_pdf_o,
                                            file_name=c_fname_o,
                                            mime="application/pdf",
                                            width="stretch",
                                            key=f"vc_dl_off_dsc_{cur_stamp['drg_key']}",
                                        )

                                    st.markdown("**B. Upload Final Signed PDF & Approve**")
                                    off_rev_t = str(active_pw.get("target_rev", "") or cur_stamp.get("rev", ""))
                                    off_hash_t = str(active_pw.get("draft_short_hash", "") or cur_stamp.get("short_hash", ""))
                                    pub_signed_pdf = st.file_uploader(
                                        "Upload Final Signed PDF (USB DSC / Scanned Hard Copy — Optional now, can also upload later from Pending Signed PDF Upload)",
                                        type=["pdf"],
                                        key=f"vc_pub_signed_pdf_{cur_stamp['drg_key']}_{off_rev_t}",
                                    )
                                    off_pdf_ok, off_scan_conf = _render_pdf_upload_guard(
                                        pub_signed_pdf,
                                        exp_dkey=cur_stamp["drg_key"],
                                        exp_hashes=[off_hash_t],
                                        exp_rev=off_rev_t,
                                        exp_stn=cur_stamp.get("station", ""),
                                        exp_loc=cur_stamp.get("location", ""),
                                        exp_sh=cur_stamp.get("sheet", ""),
                                        guard_key=f"vc_off_grd_{cur_stamp['drg_key']}_{off_rev_t}",
                                        role_stage="APPROVER_PENDING",
                                    )
                                    off_grd_k = f"vc_off_grd_{cur_stamp['drg_key']}_{off_rev_t}"
                                    off_rem = st.text_input(
                                        "Remarks (Required if returning to SSE)",
                                        placeholder="e.g., Signed & approved for site execution",
                                        key="vc_off_rem",
                                    )
                                    ob1, ob2 = st.columns([1.6, 1.0])
                                    app_btn_lbl = (
                                        "Approve & Archive Signed PDF"
                                        if pub_signed_pdf is not None
                                        else "Approve & Publish (Upload Signed PDF Later)"
                                    )
                                    if ob1.button(
                                        app_btn_lbl,
                                        type="primary",
                                        disabled=(pub_signed_pdf is not None and not off_pdf_ok),
                                        width="stretch",
                                        key="vc_btn_publish",
                                    ):
                                        pdf_payload = pub_signed_pdf.getvalue() if pub_signed_pdf is not None else None
                                        pub_render_syms = prepare_symbols_for_render(
                                            all_symbols, st.session_state.get("symbol_ink_mode", "dark_crisp")
                                        )
                                        if pdf_payload is not None and st.session_state.get(f"{off_grd_k}_is_multi"):
                                            ok_p, msg_p, _ = vc_approve_pdf_package(
                                                entered_pin=my_pin,
                                                officer_name=my_desig,
                                                pdf_bytes=pdf_payload,
                                                orig_filename=pub_signed_pdf.name,
                                                manual_page_hashes=st.session_state.get(f"{off_grd_k}_scan_map"),
                                                officer_remarks=off_rem,
                                                is_attach_only=False,
                                                symbol_library=pub_render_syms,
                                                auto_match_keys=custom_symbol_keys,
                                            )
                                            new_rec, app_payload = {"rev": "PKG", "short_hash": ""}, None
                                        else:
                                            ok_p, msg_p, new_rec, app_payload = vc_officer_approve_pending(
                                                entered_pin=my_pin,
                                                station=cur_stamp.get("station", ""),
                                                location=cur_stamp.get("location", ""),
                                                sheet_no=cur_stamp.get("sheet", ""),
                                                officer_name=my_desig,
                                                officer_remarks=off_rem,
                                                signed_pdf_bytes=pdf_payload,
                                                symbol_library=pub_render_syms,
                                                auto_match_keys=custom_symbol_keys,
                                                use_in_app_esign=False,
                                                signed_pdf_filename=(pub_signed_pdf.name if pub_signed_pdf is not None else ""),
                                                manual_confirm_hash=off_scan_conf,
                                            )
                                        if ok_p:
                                            if app_payload:
                                                _push_global_undo()
                                                _vc_apply_render_settings_to_session(selected_idx, app_payload.get("render_settings"))
                                                _commit_df_mutation(selected_idx, app_payload["meta"], app_payload["df"], record_undo=False)
                                                alt_df_new = normalize_alterations_df(app_payload["alterations"])
                                                st.session_state["base_alterations"] = alt_df_new.copy()
                                                st.session_state["alterations"] = alt_df_new.copy()
                                                st.session_state["data_version"] += 1
                                                st.session_state["undo_version"] = int(st.session_state.get("undo_version", 0)) + 1
                                                _refresh_undo_checkpoint()
                                            st.session_state["_vc_show_action_workspace"] = False
                                            st.session_state["_vc_inbox_expanded"] = True
                                            st.success(msg_p)
                                            st.toast(f"Approved & Published {new_rec['rev']} ({new_rec['short_hash']}).", icon="✅")
                                            st.rerun()
                                        else:
                                            st.error(msg_p)
                                    if ob2.button(f"↩ Return to {active_pw.get('sse_checked_by', 'SSE')}", width="stretch", key="vc_btn_off_ret"):
                                        ok_r, msg_r, _ = vc_workflow_return(
                                            role="APPROVER",
                                            entered_pin=my_pin,
                                            station=cur_stamp.get("station", ""),
                                            location=cur_stamp.get("location", ""),
                                            sheet_no=cur_stamp.get("sheet", ""),
                                            returned_by=my_desig,
                                            return_remarks=off_rem,
                                        )
                                        if ok_r:
                                            st.session_state["_vc_show_action_workspace"] = False
                                            st.session_state["_vc_inbox_expanded"] = True
                                            st.warning(msg_r)
                                            st.toast("Returned to SSE with remarks.", icon="↩️")
                                            st.rerun()
                                        else:
                                            st.error(msg_r)

                                elif latest_approved_cur:
                                    att_rev = str(latest_approved_cur.get("rev", ""))
                                    is_already_signed = bool(
                                        latest_approved_cur.get("drive_signed_file_id") or latest_approved_cur.get("signed_pdf_path")
                                    )
                                    sign_note = "Signed PDF already uploaded (re-upload only if replacing)" if is_already_signed else "Pending Signed PDF upload to Drive"
                                    st.caption(
                                        f"Approved Revision: **`{att_rev}`** (`{latest_approved_cur.get('short_hash', '')}`) · *{sign_note}*."
                                    )
                                    u1, u2 = st.columns([1.2, 2.2], vertical_alignment="bottom")
                                    att_mode = u1.selectbox("Signed Copy Type", options=SIGNATURE_MODE_OPTIONS, index=0, key="vc_att_mode")
                                    att_pdf = u2.file_uploader(
                                        "Signed PDF (USB DSC / Scanned Hard Copy)",
                                        type=["pdf"],
                                        key=f"vc_att_pdf_{cur_stamp['drg_key']}_{att_rev}",
                                    )
                                    att_pdf_ok, att_scan_conf = _render_pdf_upload_guard(
                                        att_pdf,
                                        exp_dkey=cur_stamp["drg_key"],
                                        exp_hashes=[
                                            latest_approved_cur.get("short_hash", ""),
                                            latest_approved_cur.get("signing_short_hash", ""),
                                        ],
                                        exp_rev=att_rev,
                                        exp_stn=cur_stamp.get("station", ""),
                                        exp_loc=cur_stamp.get("location", ""),
                                        exp_sh=cur_stamp.get("sheet", ""),
                                        guard_key=f"vc_att_grd_{cur_stamp['drg_key']}_{att_rev}",
                                        role_stage="APPROVER_SIGNED",
                                    )
                                    att_grd_k = f"vc_att_grd_{cur_stamp['drg_key']}_{att_rev}"
                                    if st.button(
                                        "Upload Signed PDF to Drive",
                                        type="primary",
                                        disabled=(att_pdf is not None and not att_pdf_ok),
                                        width="stretch",
                                        key="vc_btn_attach_pdf",
                                    ):
                                        if att_pdf is None:
                                            st.warning("Please select a signed PDF file before uploading.")
                                        elif st.session_state.get(f"{att_grd_k}_is_multi"):
                                            ok_a, msg_a, _ = vc_approve_pdf_package(
                                                entered_pin=my_pin,
                                                officer_name=my_desig,
                                                pdf_bytes=att_pdf.getvalue(),
                                                orig_filename=att_pdf.name,
                                                manual_page_hashes=st.session_state.get(f"{att_grd_k}_scan_map"),
                                                signature_mode=att_mode,
                                                is_attach_only=True,
                                            )
                                        else:
                                            ok_a, msg_a = vc_attach_signed_pdf(
                                                entered_pin=my_pin,
                                                drg_no=cur_stamp["drg_no"],
                                                sheet_no=cur_stamp["sheet"],
                                                rev_code=att_rev,
                                                signed_pdf_bytes=att_pdf.getvalue(),
                                                signature_mode=att_mode,
                                                meta=live_meta_vc,
                                                station=cur_stamp.get("station", ""),
                                                location=cur_stamp.get("location", ""),
                                                officer_name=my_desig,
                                                signed_pdf_filename=att_pdf.name,
                                                manual_confirm_hash=att_scan_conf,
                                            )
                                            if ok_a:
                                                st.session_state.pop("_vc_rev_pdf_cache", None)
                                                st.session_state["_vc_show_action_workspace"] = False
                                                st.session_state["_vc_inbox_expanded"] = True
                                                st.success(msg_a)
                                                st.toast(f"Signed PDF uploaded for {att_rev}.", icon="✅")
                                                st.rerun()
                                            else:
                                                st.error(msg_a)
                                else:
                                    st.info(
                                        f"This sheet is currently **{st_lbl_now}**. Select a pending drawing from **Step 1 · Pending Desk** above."
                                    )

            # ===============================================================
            # SECTION 1: VERIFY & DOWNLOAD (OPEN · NO LOGIN · IN-APP ONLY)
            # ===============================================================
            else:
                def _get_in_app_pdf_cached(
                    d_entry_arg: Dict,
                    rev_arg: Optional[Dict] = None,
                    pw_arg: Optional[Dict] = None,
                ) -> Tuple[Optional[bytes], str, str]:
                    dk_c = _vc_drawing_key(
                        d_entry_arg.get("station", ""),
                        d_entry_arg.get("location", ""),
                        d_entry_arg.get("sheet", ""),
                    )
                    if rev_arg:
                        sig_c = (
                            f"rev|{dk_c}|{rev_arg.get('rev', '')}|{rev_arg.get('short_hash', '')}|"
                            f"{rev_arg.get('drive_signed_file_id', '')}|{rev_arg.get('signed_pdf_path', '')}|"
                            f"{rev_arg.get('drive_approved_file_id', '')}|{rev_arg.get('approved_pdf_path', '')}"
                        )
                    elif pw_arg:
                        sig_c = f"pw|{dk_c}|{pw_arg.get('target_rev', '')}|{pw_arg.get('draft_short_hash', '')}"
                    else:
                        return None, "", "No revision selected."
                    memo = st.session_state.setdefault("_vc_verified_pdf_memo", {})
                    if sig_c in memo:
                        return memo[sig_c]
                    v_syms_local = prepare_symbols_for_render(
                        all_symbols, st.session_state.get("symbol_ink_mode", "dark_crisp")
                    )
                    res_t = _vc_get_verified_pdf_bytes(
                        d_entry_arg,
                        rev_rec=rev_arg,
                        pending_wf=pw_arg,
                        symbol_library=v_syms_local,
                        auto_match_keys=custom_symbol_keys,
                    )
                    if res_t[0]:
                        if len(memo) >= 8:
                            memo.pop(next(iter(memo)))
                        memo[sig_c] = res_t
                    return res_t

                def _render_version_history_window_body(
                    dkey_win: str,
                    entry_win: Dict,
                    revs_win: List[Dict],
                    pw_win: Optional[Dict],
                ):
                    v_disp_w = _vc_display_sheet_id(
                        entry_win.get("station", ""),
                        entry_win.get("location", ""),
                        entry_win.get("sheet", ""),
                        entry_win.get("drg_no", ""),
                    )
                    st.markdown(f"**{v_disp_w}**")
                    if pw_win and pw_win.get("stage"):
                        st.info(
                            f"Active in-progress submission: **{pw_win.get('target_rev', '')}** "
                            f"(`{pw_win.get('draft_short_hash', '')}`) — "
                            f"{vc_format_stage_label(pw_win.get('stage', ''))}"
                        )

                    if not revs_win:
                        st.caption("No approved revisions recorded yet for this drawing.")
                        return

                    hist_rows_w = [
                        {
                            "Rev": r.get("rev", ""),
                            "Status": r.get("status", ""),
                            "Hash": r.get("short_hash", ""),
                            "PDF": (
                                "Signed" if (r.get("drive_signed_file_id") or r.get("signed_pdf_path"))
                                else ("Approved" if (r.get("drive_approved_file_id") or r.get("approved_pdf_path")) else "Snapshot")
                            ),
                            "SSE": r.get("checked_by", "") or "—",
                            "ASTE/DSTE": r.get("verified_by", "") or "—",
                            "Dy.CSTE/Sr.DSTE": r.get("approved_by", "") or "—",
                            "Date": r.get("approved_date", "") or str(r.get("approved_at", ""))[:10],
                            "Particulars": r.get("particulars", ""),
                        }
                        for r in reversed(revs_win)
                    ]
                    st.dataframe(
                        pd.DataFrame(hist_rows_w),
                        hide_index=True,
                        width="stretch",
                        height=min(250, 42 + 35 * len(hist_rows_w)),
                    )

                    rev_names_w = [r.get("rev", "") for r in reversed(revs_win)]
                    hc_sel, hc_dl = st.columns([1.2, 2.2], vertical_alignment="bottom")
                    picked_rev_w = hc_sel.selectbox(
                        "Select Revision to Download",
                        options=rev_names_w,
                        index=0,
                        key=f"vc_vhist_pick_{dkey_win}",
                    )
                    sel_rec_w = next((r for r in revs_win if r.get("rev") == picked_rev_w), None)
                    if sel_rec_w:
                        sel_pdf_w, sel_fname_w, sel_src_w = _get_in_app_pdf_cached(entry_win, rev_arg=sel_rec_w)
                        with hc_dl:
                            if sel_pdf_w:
                                st.download_button(
                                    f"Download {picked_rev_w} PDF ({sel_rec_w.get('short_hash', '')} · {sel_rec_w.get('status', '')})",
                                    data=sel_pdf_w,
                                    file_name=sel_fname_w,
                                    mime="application/pdf",
                                    width="stretch",
                                    key=f"vc_vhist_dl_{dkey_win}_{picked_rev_w}",
                                )
                            else:
                                st.warning(sel_src_w or "PDF unavailable for this revision.")

                    if len(rev_names_w) >= 2:
                        st.markdown('<div style="border-top:1px solid #E2E8F0;margin:10px 0 8px 0;"></div>', unsafe_allow_html=True)
                        st.caption("**Compare Two Revisions**")
                        dc1, dc2 = st.columns(2)
                        cmp_old_r = dc1.selectbox("Older Revision", options=rev_names_w, index=1, key=f"vc_cmp_old_{dkey_win}")
                        cmp_new_r = dc2.selectbox("Newer Revision", options=rev_names_w, index=0, key=f"vc_cmp_new_{dkey_win}")
                        if cmp_old_r == cmp_new_r:
                            st.caption("Select two different revisions to view changes.")
                        else:
                            rec_old = next((r for r in revs_win if r.get("rev") == cmp_old_r), None)
                            rec_new = next((r for r in revs_win if r.get("rev") == cmp_new_r), None)
                            if st.button("Check Changes", width="stretch", key=f"vc_cmp_btn_{dkey_win}"):
                                old_snap, old_err = vc_load_snapshot(
                                    (rec_old or {}).get("snapshot_path", ""),
                                    (rec_old or {}).get("snapshot_file_id", ""),
                                )
                                new_snap, new_err = vc_load_snapshot(
                                    (rec_new or {}).get("snapshot_path", ""),
                                    (rec_new or {}).get("snapshot_file_id", ""),
                                )
                                if not old_snap or not new_snap:
                                    st.warning(old_err or new_err or "Snapshot unavailable for comparison.")
                                else:
                                    diff_df_w = vc_compute_snapshot_diff(old_snap, new_snap)
                                    st.session_state[f"_vc_cmp_df_{dkey_win}"] = (cmp_old_r, cmp_new_r, diff_df_w)
                            cmp_saved = st.session_state.get(f"_vc_cmp_df_{dkey_win}")
                            if cmp_saved and cmp_saved[0] == cmp_old_r and cmp_saved[1] == cmp_new_r:
                                if cmp_saved[2].empty:
                                    st.info("No differences found between these two snapshots.")
                                else:
                                    st.dataframe(
                                        cmp_saved[2],
                                        hide_index=True,
                                        width="stretch",
                                        height=min(260, 42 + 35 * len(cmp_saved[2])),
                                    )

                if hasattr(st, "dialog"):
                    @st.dialog("Version History & Revision Check", width="large")
                    def _open_version_history_dialog(
                        dkey_d: str,
                        entry_d: Dict,
                        revs_d: List[Dict],
                        pw_d: Optional[Dict],
                    ):
                        _render_version_history_window_body(dkey_d, entry_d, revs_d, pw_d)
                else:
                    _open_version_history_dialog = None

                with st.container(border=True):
                    st.markdown('<div class="nav-eyebrow">Verify Drawing, Version History &amp; Download</div>', unsafe_allow_html=True)
                    st.caption(
                        "Search using either the **8-character Hash Code** or **Station, Location / CTR & Sheet No.** "
                        "Verify authenticity, open the in-app Version History window, and download PDFs directly here."
                    )

                    search_mode = st.radio(
                        "Search Method",
                        options=["Hash Code", "Station, Location / CTR & Sheet No."],
                        horizontal=True,
                        key="vc_verify_search_mode",
                    )

                    if search_mode == "Hash Code":
                        with st.form("vc_verify_hash_form", border=False):
                            hc1, hc2 = st.columns([3.0, 1.0], vertical_alignment="bottom")
                            v_hash_in = hc1.text_input(
                                "8-Character Hash Code (or REV-HASH)",
                                placeholder="e.g., 78F26515 or R00-78F26515",
                                key="vc_verify_code_input",
                            )
                            do_hash_search = hc2.form_submit_button("Verify & Search", type="primary", width="stretch")
                        if do_hash_search:
                            parsed_q = vc_parse_verify_string(v_hash_in)
                            use_hash = parsed_q["HASH"]
                            if not use_hash:
                                st.warning("Please enter an 8-character hash code (e.g., 78F26515 or R00-78F26515).")
                            else:
                                st.session_state["_vc_registry_err"] = ""
                                st.session_state["_vc_last_verify_result"] = vc_verify_lookup(
                                    drg_no=parsed_q["DRG"],
                                    sheet_no=parsed_q["SH"],
                                    short_hash=use_hash,
                                    rev_hint=parsed_q["REV"],
                                    registry=(None if gas_active else vc_registry),
                                    force_remote=bool(gas_active),
                                    station=parsed_q["STN"],
                                    location=parsed_q["LOC"],
                                    dkey_hint=parsed_q["ID"],
                                )
                                st.session_state["_vc_show_vhist_inline"] = False
                                if st.session_state.get("_vc_registry_err"):
                                    st.error(f"Registry lookup error: {st.session_state['_vc_registry_err']}")
                    else:
                        with st.form("vc_verify_sls_form", border=False):
                            sc1, sc2, sc3, sc4 = st.columns([1.3, 1.45, 0.7, 1.0], vertical_alignment="bottom")
                            s_stn = sc1.text_input(
                                "Station Name",
                                value=cur_stamp.get("station", ""),
                                placeholder="e.g., MERAMANDALI",
                                key="vc_v_stn",
                            )
                            s_loc = sc2.text_input(
                                "Location / CTR Name",
                                value=cur_stamp.get("location", ""),
                                placeholder="e.g., RELAY ROOM CTR-3",
                                key="vc_v_loc",
                            )
                            s_sh = sc3.text_input(
                                "Sheet No.",
                                value=cur_stamp.get("sheet", ""),
                                placeholder="e.g., 005",
                                key="vc_v_sh",
                            )
                            do_sls_search = sc4.form_submit_button("Search Drawing", type="primary", width="stretch")
                        if do_sls_search:
                            if not (s_stn.strip() and s_loc.strip() and s_sh.strip()):
                                st.warning("Please enter Station Name, Location / CTR Name, and Sheet No.")
                            else:
                                st.session_state["_vc_registry_err"] = ""
                                st.session_state["_vc_last_verify_result"] = vc_verify_lookup(
                                    station=s_stn.strip(),
                                    location=s_loc.strip(),
                                    sheet_no=s_sh.strip(),
                                    short_hash="",
                                    registry=(None if gas_active else vc_registry),
                                    force_remote=bool(gas_active),
                                )
                                st.session_state["_vc_show_vhist_inline"] = False
                                if st.session_state.get("_vc_registry_err"):
                                    st.error(f"Registry lookup error: {st.session_state['_vc_registry_err']}")

                # ---- RESULT: STATUS + IN-APP DOWNLOAD/PREVIEW + IN-APP VERSION HISTORY WINDOW ----
                last_vres = st.session_state.get("_vc_last_verify_result")
                if last_vres:
                    vd = last_vres["verdict"]
                    v_dkey = last_vres.get("dkey", "")
                    v_entry = last_vres.get("entry") or {}
                    v_latest = last_vres.get("latest_rev")
                    v_pw = v_entry.get("pending_workflow") if isinstance(v_entry.get("pending_workflow"), dict) else None
                    v_revs = list(v_entry.get("revisions") or [])

                    with st.container(border=True):
                        if vd in ("VALID_LATEST", "LATEST_FOUND"):
                            st.success(f"**✅ {last_vres['title']}**  \n{last_vres['detail']}")
                        elif vd == "SUPERSEDED":
                            st.error(f"**⛔ {last_vres['title']}**  \n{last_vres['detail']}")
                        else:
                            st.warning(f"**⚠️ {last_vres['title']}**  \n{last_vres['detail']}")

                        cur_pdf, cur_fname, cur_lbl, cur_err, cur_is_primary = None, "", "", "", True
                        if v_latest:
                            cur_pdf, cur_fname, cur_err = _get_in_app_pdf_cached(v_entry, rev_arg=v_latest)
                            cur_lbl = f"Download Current Approved PDF ({v_latest.get('rev', '')} · {v_latest.get('short_hash', '')})"
                        elif vd == "PENDING_WORKFLOW" and v_pw:
                            cur_pdf, cur_fname, cur_err = _get_in_app_pdf_cached(v_entry, pw_arg=v_pw)
                            cur_lbl = f"Download In-Progress PDF — Not Approved ({v_pw.get('target_rev', '')} · {v_pw.get('draft_short_hash', '')})"
                            cur_is_primary = False

                        if cur_pdf:
                            dcol1, dcol2, dcol3 = st.columns([2.1, 1.0, 1.15], vertical_alignment="center")
                            dcol1.download_button(
                                cur_lbl,
                                data=cur_pdf,
                                file_name=cur_fname,
                                mime="application/pdf",
                                type=("primary" if cur_is_primary else "secondary"),
                                width="stretch",
                                key=f"vc_verify_dl_cur_{v_dkey}_{vd}",
                            )
                            show_v_prev = dcol2.toggle(
                                "Preview Drawing",
                                value=False,
                                key=f"vc_verify_prev_tog_{v_dkey}",
                            )
                            if v_revs or v_pw:
                                vh_btn_lbl = f"Version History ({len(v_revs)})"
                                if dcol3.button(vh_btn_lbl, width="stretch", key=f"vc_btn_open_vhist_{v_dkey}"):
                                    if _open_version_history_dialog is not None:
                                        _open_version_history_dialog(v_dkey, v_entry, v_revs, v_pw)
                                    else:
                                        st.session_state["_vc_show_vhist_inline"] = not bool(
                                            st.session_state.get("_vc_show_vhist_inline", False)
                                        )
                            if show_v_prev:
                                if HAS_PYPDFIUM2:
                                    v_z = st.select_slider(
                                        "Preview Zoom",
                                        options=["100%", "150%", "200%", "250%"],
                                        value="100%",
                                        key=f"vc_verify_zoom_{v_dkey}",
                                    )
                                    vz_pct = int(v_z.rstrip("%"))
                                    v_scale = 1.4 if vz_pct <= 100 else (2.2 if vz_pct <= 150 else 2.8)
                                    v_prev_imgs = _get_cached_artifact(
                                        "verify_prev_imgs",
                                        f"{v_dkey}|{v_latest.get('rev', '') if v_latest else 'PW'}|{vz_pct}",
                                        lambda: render_pdf_preview_bytes(cur_pdf, scale=v_scale),
                                    )
                                    for vp_i, vp_img in enumerate(v_prev_imgs):
                                        _render_zoomable_preview_image(vp_img, zoom_pct=vz_pct, caption=f"Page {vp_i + 1}")
                                else:
                                    st.caption("Preview unavailable — use the Download button above.")
                        else:
                            if v_latest or (vd == "PENDING_WORKFLOW" and v_pw):
                                st.warning(
                                    f"Could not fetch PDF from storage: {cur_err or 'No archived PDF or snapshot found.'}"
                                )
                            if v_revs or v_pw:
                                if st.button(
                                    f"Open Version History ({len(v_revs)})",
                                    width="stretch",
                                    key=f"vc_btn_open_vhist_nopdf_{v_dkey}",
                                ):
                                    if _open_version_history_dialog is not None:
                                        _open_version_history_dialog(v_dkey, v_entry, v_revs, v_pw)
                                    else:
                                        st.session_state["_vc_show_vhist_inline"] = not bool(
                                            st.session_state.get("_vc_show_vhist_inline", False)
                                        )

                    if _open_version_history_dialog is None and st.session_state.get("_vc_show_vhist_inline") and (v_revs or v_pw):
                        with st.container(border=True):
                            _render_version_history_window_body(v_dkey, v_entry, v_revs, v_pw)

    # =======================================================================
    # 3. LIVE-SYNCED TOP COMMAND STRIP EXPORTS (Always Up-to-Date)
    # =======================================================================
    final_alt_records = extract_clean_alterations(st.session_state["alterations"])

    # Populate top command strip export buttons using freshly edited state & content-hash cache
    final_adj_fp = _adjustments_fingerprint(st.session_state["symbol_adjustments"])
    final_sym_scale = float(st.session_state["symbol_scale"])
    final_show_pins = bool(st.session_state["show_symbol_pin_nums"])
    final_ink_mode = st.session_state.get("symbol_ink_mode", "dark_crisp")
    final_render_symbols = prepare_symbols_for_render(all_symbols, final_ink_mode)
    all_sheet_ids = list(range(len(st.session_state["sheets"])))

    vc_show_qr = bool(st.session_state.get("vc_show_qr_stamp", True))
    vc_show_wm = bool(st.session_state.get("vc_show_draft_watermark", True))
    can_reuse_hdr_stamp = (
        header_stamp is not None
        and active_view in ("03 · Symbol Repository", "04 · Version Control & Verify")
    )
    all_vc_stamps = [
        (
            header_stamp
            if (can_reuse_hdr_stamp and s_i == selected_idx)
            else vc_get_sheet_stamp(
                meta=sm,
                df=sdf,
                alterations=final_alt_records,
                symbol_placement=st.session_state["symbol_placement"],
                group_style=st.session_state["group_style"],
                symbol_scale=final_sym_scale,
                show_symbol_pin_nums=final_show_pins,
                symbol_adjustments=st.session_state["symbol_adjustments"],
                sheet_id=s_i,
                registry=vc_registry,
                show_stamp=vc_show_qr,
                show_draft_watermark=vc_show_wm,
                include_pending=show_pending_on_wb,
            )
        )
        for s_i, (sm, sdf) in enumerate(st.session_state["sheets"])
    ]
    all_vc_fp = tuple(
        (stmp["status"], stmp["rev"], stmp["short_hash"], stmp["approved_at"], stmp["show_stamp"], stmp["show_draft_watermark"], stmp["qr_payload"])
        for stmp in all_vc_stamps
    )

    # Compute sheets+alterations fingerprint ONCE per rerun and derive all 4 export keys in O(1)
    base_sheets_fp = _sheets_fingerprint(st.session_state["sheets"], alterations=final_alt_records)
    def _derive_fp(*parts) -> str:
        return hashlib.sha256(repr((base_sheets_fp,) + parts).encode("utf-8")).hexdigest()

    xlsx_key = _derive_fp("xlsx", tuple(all_symbol_keys))
    final_cont_mode = str(st.session_state.get("cable_continuity_mode", "star_ref"))
    common_key = _derive_fp(
        "dxf",
        tuple(all_symbol_keys),
        tuple(custom_symbol_keys),
        st.session_state["symbol_placement"],
        st.session_state["group_style"],
        round(final_sym_scale, 3),
        final_show_pins,
        final_adj_fp,
        all_vc_fp,
        final_cont_mode,
    )
    pdf_key = _derive_fp(
        "pdf",
        _symbols_fingerprint(all_symbols),
        final_ink_mode,
        tuple(custom_symbol_keys),
        st.session_state["symbol_placement"],
        st.session_state["group_style"],
        round(final_sym_scale, 3),
        final_show_pins,
        final_adj_fp,
        all_vc_fp,
        final_cont_mode,
    )
    dwg_key = _derive_fp(
        "dwg",
        tuple(all_symbol_keys),
        tuple(custom_symbol_keys),
        st.session_state["symbol_placement"],
        st.session_state["group_style"],
        round(final_sym_scale, 3),
        final_show_pins,
        final_adj_fp,
        st.session_state["dwg_version"],
        st.session_state["odafc_path"],
        all_vc_fp,
        final_cont_mode,
    )

    # Pure local snapshots for zero-session-state deferred export callables on Streamlit >= 1.52
    lazy_dl = _supports_lazy_download()
    snap_sheets = [(dict(m), df.copy()) for m, df in st.session_state["sheets"]]
    snap_alts = [dict(a) for a in final_alt_records]
    snap_sym_keys = list(all_symbol_keys)
    snap_custom_keys = list(custom_symbol_keys)
    snap_placement = str(st.session_state["symbol_placement"])
    snap_group_style = str(st.session_state["group_style"])
    snap_adjs = {k: dict(v) for k, v in st.session_state["symbol_adjustments"].items()}
    snap_dwg_ver = str(st.session_state["dwg_version"])
    snap_odafc = str(st.session_state["odafc_path"])
    snap_vc_stamps = [dict(stmp) for stmp in all_vc_stamps]
    snap_cont_mode = str(st.session_state.get("cable_continuity_mode", "star_ref"))

    # Sync direct edits (Excel sheet cells, Tuner sliders, Title Block, Alterations, Drafting) into Global Undo
    _sync_global_undo_checkpoint()

    with exp_col_slot:
        e1, e2, e3, e4, e5, e6, e7 = st.columns([0.95, 0.95, 0.95, 0.78, 0.78, 0.78, 1.20], vertical_alignment="center")
        with e1:
            undo_cnt = _get_global_undo_count()
            undo_lbl = f"↩ Undo ({undo_cnt})" if undo_cnt > 0 else "↩ Undo"
            if st.button(
                undo_lbl,
                disabled=(undo_cnt == 0),
                width="stretch",
                key="top_global_undo_btn",
                help=f"Undo last change ({undo_cnt} step(s) saved — covers Excel edits, Quick-Add, Rows, Sheets, Symbol Tuner & Title Block)",
            ):
                if _undo_global():
                    st.rerun()
        with e2:
            tpl_bytes = _get_cached_artifact(
                "template_xlsx",
                repr(tuple(all_symbol_keys)),
                lambda: create_excel_template(symbol_keys=snap_sym_keys),
            )
            st.download_button(
                "Template",
                data=tpl_bytes,
                file_name="CTR3_MRDL_Template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                help="Download pre-filled Excel input template",
            )
        with e3:
            edited_xlsx = _get_cached_artifact(
                "workbook_xlsx",
                xlsx_key,
                lambda: build_excel_workbook_bytes(
                    snap_sheets,
                    alterations=snap_alts,
                    symbol_keys=snap_sym_keys,
                ),
            )
            st.download_button(
                "Save .xlsx",
                data=edited_xlsx,
                file_name="CTR_Edited_Workbook.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                help="Export edited workbook back to Excel",
            )
        with e4:
            if st.button("Reset", width="stretch", help="Reset to sample MRDL CTR-3 sheet"):
                meta_s, df_s, alts_s = get_sample_mrdl_data()
                _load_sheets_into_state([(meta_s, df_s)], alts_s, record_undo=True)
                st.session_state["last_upload_sig"] = None
                st.session_state["active_row_id"] = "ALL"
                st.rerun()
        with e5:
            if HAS_EZDXF:
                if lazy_dl:
                    dxf_payload = lambda: generate_ctr_dxf_bytes(
                        snap_sheets,
                        snap_sym_keys,
                        alterations=snap_alts,
                        symbol_placement=snap_placement,
                        group_style=snap_group_style,
                        auto_match_keys=snap_custom_keys,
                        symbol_scale=final_sym_scale,
                        show_symbol_pin_nums=final_show_pins,
                        symbol_adjustments=snap_adjs,
                        sheet_ids=all_sheet_ids,
                        vc_stamps=snap_vc_stamps,
                        cable_continuity_mode=snap_cont_mode,
                    )
                else:
                    dxf_payload = _get_cached_artifact(
                        "all_dxf",
                        common_key,
                        lambda: generate_ctr_dxf_bytes(
                            snap_sheets,
                            snap_sym_keys,
                            alterations=snap_alts,
                            symbol_placement=snap_placement,
                            group_style=snap_group_style,
                            auto_match_keys=snap_custom_keys,
                            symbol_scale=final_sym_scale,
                            show_symbol_pin_nums=final_show_pins,
                            symbol_adjustments=snap_adjs,
                            sheet_ids=all_sheet_ids,
                            vc_stamps=snap_vc_stamps,
                            cable_continuity_mode=snap_cont_mode,
                        ),
                    )
                st.download_button(
                    "DXF",
                    data=dxf_payload,
                    file_name="CTR_Drawings_A3.dxf",
                    mime="application/dxf",
                    width="stretch",
                    help="Export 1:1 mm AutoCAD / LibreCAD DXF",
                )
            else:
                st.button("DXF", disabled=True, width="stretch")
        with e6:
            backend_dwg, dwg_info = detect_dwg_backend(snap_odafc)
            if backend_dwg is not None:
                if lazy_dl:
                    st.download_button(
                        "DWG",
                        data=lambda: (
                            generate_ctr_dwg_bytes(
                                snap_sheets,
                                snap_sym_keys,
                                alterations=snap_alts,
                                symbol_placement=snap_placement,
                                dwg_version=snap_dwg_ver,
                                custom_odafc_path=snap_odafc,
                                group_style=snap_group_style,
                                auto_match_keys=snap_custom_keys,
                                symbol_scale=final_sym_scale,
                                show_symbol_pin_nums=final_show_pins,
                                symbol_adjustments=snap_adjs,
                                sheet_ids=all_sheet_ids,
                                vc_stamps=snap_vc_stamps,
                                pre_detected_backend=(backend_dwg, dwg_info),
                                cable_continuity_mode=snap_cont_mode,
                            )[0]
                            or b""
                        ),
                        file_name="CTR_Drawings_A3.dwg",
                        mime="application/acad",
                        width="stretch",
                        help=f"Export binary DWG ({snap_dwg_ver}) via {dwg_info}",
                    )
                else:
                    dwg_bytes, dwg_msg = _get_cached_artifact(
                        "all_dwg",
                        dwg_key,
                        lambda: generate_ctr_dwg_bytes(
                            snap_sheets,
                            snap_sym_keys,
                            alterations=snap_alts,
                            symbol_placement=snap_placement,
                            dwg_version=snap_dwg_ver,
                            custom_odafc_path=snap_odafc,
                            group_style=snap_group_style,
                            auto_match_keys=snap_custom_keys,
                            symbol_scale=final_sym_scale,
                            show_symbol_pin_nums=final_show_pins,
                            symbol_adjustments=snap_adjs,
                            sheet_ids=all_sheet_ids,
                            vc_stamps=snap_vc_stamps,
                            cable_continuity_mode=snap_cont_mode,
                        ),
                    )
                    if dwg_bytes:
                        st.download_button(
                            "DWG",
                            data=dwg_bytes,
                            file_name="CTR_Drawings_A3.dwg",
                            mime="application/acad",
                            width="stretch",
                            help=dwg_msg,
                        )
                    else:
                        st.button("DWG", disabled=True, width="stretch", help=dwg_msg)
            else:
                st.button(
                    "DWG",
                    disabled=True,
                    width="stretch",
                    help="Add `ezdwg` to requirements.txt and redeploy to enable native binary .DWG export.",
                )
        with e7:
            # Reuse the single-sheet preview PDF when workbook has 1 sheet (avoids duplicate render)
            single_cache = st.session_state.get("_artifact_cache", {}).get("single_pdf")
            if len(snap_sheets) == 1 and single_cache is not None and single_cache[1]:
                expected_single_key = _sheets_fingerprint(
                    [snap_sheets[0]],
                    alterations=snap_alts,
                    extra_parts=(
                        _symbols_fingerprint(all_symbols),
                        final_ink_mode,
                        tuple(snap_custom_keys),
                        snap_placement,
                        snap_group_style,
                        round(final_sym_scale, 3),
                        final_show_pins,
                        final_adj_fp,
                        0,
                        all_vc_fp[0],
                        snap_cont_mode,
                    ),
                )
                if single_cache[0] == expected_single_key:
                    pdf_all = single_cache[1]
                else:
                    pdf_all = _get_cached_artifact(
                        "all_pdf",
                        pdf_key,
                        lambda: generate_ctr_pdf(
                            snap_sheets,
                            final_render_symbols,
                            alterations=snap_alts,
                            symbol_placement=snap_placement,
                            group_style=snap_group_style,
                            auto_match_keys=snap_custom_keys,
                            symbol_scale=final_sym_scale,
                            show_symbol_pin_nums=final_show_pins,
                            symbol_adjustments=snap_adjs,
                            sheet_ids=all_sheet_ids,
                            vc_stamps=snap_vc_stamps,
                            cable_continuity_mode=snap_cont_mode,
                        ),
                    )
            else:
                pdf_all = _get_cached_artifact(
                    "all_pdf",
                    pdf_key,
                    lambda: generate_ctr_pdf(
                        snap_sheets,
                        final_render_symbols,
                        alterations=snap_alts,
                        symbol_placement=snap_placement,
                        group_style=snap_group_style,
                        auto_match_keys=snap_custom_keys,
                        symbol_scale=final_sym_scale,
                        show_symbol_pin_nums=final_show_pins,
                        symbol_adjustments=snap_adjs,
                        sheet_ids=all_sheet_ids,
                        vc_stamps=snap_vc_stamps,
                        cable_continuity_mode=snap_cont_mode,
                    ),
                )
            st.download_button(
                "Export A3 PDF",
                data=pdf_all,
                file_name="CTR_Drawings_A3.pdf",
                mime="application/pdf",
                type="primary",
                width="stretch",
                help="Download print-ready multi-sheet A3 Landscape PDF",
            )


if __name__ == "__main__":
    main()
