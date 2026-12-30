import datetime
import io
import math
import os
import random
import re
import sys
import time
from difflib import SequenceMatcher

import networkx as nx
import pandas as pd
import streamlit as st

# Ensure ExamAutomationSuite project root is importable when run standalone or via app.py
_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
_SUITE_ROOT = os.path.dirname(os.path.dirname(_THIS_DIR))
if _SUITE_ROOT not in sys.path and os.path.isdir(os.path.join(_SUITE_ROOT, "Modules")):
    sys.path.insert(0, _SUITE_ROOT)

try:
    from ortools.sat.python import cp_model
    HAS_ORTOOLS = True
except ImportError:
    cp_model = None
    HAS_ORTOOLS = False

# Connect to ExamAutomationSuite's existing Firebase Cloud Firestore / SQLite persistence layer
try:
    from Modules.Auth.db import (
        format_ist_full as _suite_format_ist_full,
        get_backend as _suite_get_backend,
        get_backend_name as _suite_get_backend_name,
        is_cloud_persistent as _suite_is_cloud_persistent,
        utc_now_iso as _suite_utc_now_iso,
    )
    from Modules.Auth.auth import get_current_user as _suite_get_current_user
    HAS_SUITE_DB = True
except Exception:
    try:
        from Auth.db import (
            format_ist_full as _suite_format_ist_full,
            get_backend as _suite_get_backend,
            get_backend_name as _suite_get_backend_name,
            is_cloud_persistent as _suite_is_cloud_persistent,
            utc_now_iso as _suite_utc_now_iso,
        )
        from Auth.auth import get_current_user as _suite_get_current_user
        HAS_SUITE_DB = True
    except Exception:
        _suite_format_ist_full = None
        _suite_get_backend = None
        _suite_get_backend_name = None
        _suite_is_cloud_persistent = None
        _suite_utc_now_iso = None
        _suite_get_current_user = None
        HAS_SUITE_DB = False

# Single-document settings key in app_settings (1 read / 1 write on Firebase Free Spark Plan)
COMMON_MAPPINGS_SETTING_KEY = "timetable_common_module_mappings"
DEFAULT_FUZZY_PCT = 85

# Priority Mode constants for the UI dropdown and solver
PRIORITY_STUDENTS = "High Student Count First"
PRIORITY_BALANCED = "Balanced Daily Load"
PRIORITY_DURATION = "Longest Duration / Credits First"
PRIORITY_OPTIONS = [PRIORITY_STUDENTS, PRIORITY_BALANCED, PRIORITY_DURATION]

# 36 distinct soft pastel hex colors for common-module groups (dark-text readable)
PALETTE_HEX = [
    "6ECDDB",  # Pastel Ocean
    "FFB347",  # Pastel Orange
    "EBCCFF",  # Pastel Mauve
    "B1C086",  # Pastel Avocado
    "E99FAA",  # Pastel Rouge
    "CFAC94",  # Pastel Cinnamon
    "AFC0EA",  # Pastel Denim
    "D1FEB8",  # Pastel Lime
    "FFFFA6",  # Pastel Lemon
    "E8A7A1",  # Pastel Terracotta
    "F3C6FA",  # Pastel Orchid
    "B2F0D0",  # Pastel Mint
    "FFD6A5",  # Soft Apricot
    "A0C4FF",  # Sky Blue
    "CAFFBF",  # Spring Mint
    "FDFFB6",  # Butter Cream
    "FFADAD",  # Blush Coral
    "BDB2FF",  # Periwinkle
    "9BF6FF",  # Ice Cyan
    "FFC6FF",  # Cotton Pink
    "E6CCB2",  # Warm Sand
    "DDE5B6",  # Soft Sage
    "FDE2E4",  # Petal Pink
    "BEE1E6",  # Mist Teal
    "FCD5CE",  # Peach Cream
    "CDB4DB",  # Lavender Mist
    "B7E4C7",  # Seafoam
    "FFE599",  # Honey Glow
    "C9ADA7",  # Dusty Rose
    "A8DADC",  # Soft Aqua
    "F4D58D",  # Warm Gold
    "D0E1F9",  # Powder Blue
    "E2ECE9",  # Pale Eucalyptus
    "F7CAD0",  # Rose Quartz
    "C7CEEA",  # Iris Pastel
    "EAD2AC",  # Light Ochre
]

# Fixed-date Indian / Maharashtra public holidays used for schedule reminders
FIXED_PUBLIC_HOLIDAYS = {
    (1, 26): "Republic Day",
    (5, 1): "Maharashtra Day / Labour Day",
    (8, 15): "Independence Day",
    (10, 2): "Gandhi Jayanti",
    (12, 25): "Christmas Day",
}

# Maps recognizable fragments of a full college/school name (lower-cased) to short codes
_COLLEGE_SHORT_NAME_MAP = {
    "narsee monjee": "NMC",
    "mithibai": "MBC",
    "upg": "UPG",
}

# Preferred left-to-right ordering of college-specific sheets
_COLLEGE_SHEET_ORDER = ["NMC", "MBC", "UPG"]

# Shared Timetable layout dimensions (identical across Combined_TimeTable and college-wise sheets)
TIMETABLE_DATE_COL_WIDTH = 16
TIMETABLE_TIME_COL_WIDTH = 25
TIMETABLE_PROG_COL_WIDTH = 32
TIMETABLE_FONT_NAME = "Times New Roman"
TIMETABLE_FONT_SIZE = 11

# Sentinel prefix for modules with missing/blank credit (keeps same exact module together
# without falsely merging unrelated blank-credit modules as common)
_BLANK_CREDIT_NODE_PREFIX = "__BLANK_CRED__"


# ===================== HELPER FUNCTIONS =====================

def clean_text(val) -> str:
    """Strips invisible spaces (such as non-breaking/zero-width spaces) and collapses whitespace."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    s = str(val).replace("\xa0", " ").replace("\u200b", " ")
    s = re.sub(r"\s+", " ", s)
    return s.strip()


def clean_id(val) -> str:
    """Cleans ID/code cells while preventing whole numbers from appearing as '12345.0'."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(val, int) and not isinstance(val, bool):
        return str(val)
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = clean_text(val)
    if re.fullmatch(r"\d+\.0", s):
        return s[:-2]
    return s


def parse_credit_value(val):
    """Parses a Credit cell into a float, returning None if unparseable or blank."""
    s = clean_text(val)
    if not s:
        return None
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def normalize_credit_key(val) -> str:
    """Normalises Credit values for exact matching ('4', '4.0', ' 4 ' -> '4'; blank -> '')."""
    num = parse_credit_value(val)
    if num is not None:
        return str(int(num)) if num.is_integer() else f"{num:g}"
    return clean_text(val).upper()


def compact_alnum_key(s: str) -> str:
    """Normalises text by ignoring case, all special characters, brackets (keeping words
    inside brackets), and all spaces — while preserving Roman numerals for exact manual lookup."""
    raw_clean = clean_text(s).upper()
    if not raw_clean:
        return ""
    t = raw_clean.replace("&", " AND ")
    t = re.sub(r"[^A-Z0-9\s]", " ", t)
    return re.sub(r"\s+", "", t)


def canonical_subject(s: str) -> str:
    """Normalises module descriptions for common-module matching:
    - Ignores case (UPPER / lower / Sentence)
    - Converts '&' to 'AND'
    - Ignores all special characters & brackets while keeping the words inside brackets
      (e.g. 'Taxation (Direct)' -> 'TAXATIONDIRECT')
    - Removes language qualifier phrases ('IN ENGLISH', 'ENGLISH') on word boundaries
    - Trims trailing Roman numerals I, II, III on word boundaries
    - Removes ALL spaces so 'GST-I', 'GST - I', 'GST(I)', 'g.s.t. i' all match identically
    """
    raw_clean = clean_text(s).upper()
    if not raw_clean:
        return ""

    t = raw_clean.replace("&", " AND ")
    # Replace brackets and all non-alphanumeric characters with spaces (preserving inner words)
    t = re.sub(r"[^A-Z0-9\s]", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    no_punct_fallback = re.sub(r"\s+", "", t)

    # Remove language qualifiers on word boundaries before stripping spaces
    t = re.sub(r"\bIN ENGLISH\b", " ", t)
    t = re.sub(r"\bENGLISH\b", " ", t)
    t = re.sub(r"\s+", " ", t).strip()

    # Trim trailing Roman numerals (I, II, III) on word boundaries before stripping spaces
    while t.endswith(" I") or t.endswith(" II") or t.endswith(" III"):
        t = t.rsplit(" ", 1)[0].strip()

    compact = re.sub(r"\s+", "", t)
    return compact if compact else no_punct_fallback


def symmetric_similarity(a: str, b: str) -> float:
    """Symmetric SequenceMatcher similarity to avoid order-dependent false positives."""
    return min(SequenceMatcher(None, a, b).ratio(), SequenceMatcher(None, b, a).ratio())


# ===================== FIREBASE / SQLITE PERSISTENCE FOR MANUAL MAPPINGS =====================

def _sanitize_mapping_records(records) -> list:
    """Cleans and deduplicates manual common-module mapping records (2 columns only)."""
    cleaned = []
    seen_order = []
    by_key = {}

    if not records:
        return []

    for rec in records:
        if not isinstance(rec, dict):
            continue
        desc = clean_text(
            rec.get("module_description", rec.get("Module Description (as in file)", ""))
        )
        grp = clean_text(
            rec.get("common_group_name", rec.get("Common Group Name", ""))
        )
        if not desc or desc.lower() == "nan" or not grp or grp.lower() == "nan":
            continue
        dedup_key = compact_alnum_key(desc) or desc.upper()
        if dedup_key not in by_key:
            seen_order.append(dedup_key)
        by_key[dedup_key] = {
            "module_description": desc,
            "common_group_name": grp,
        }

    for k in seen_order:
        cleaned.append(by_key[k])
    return cleaned


@st.cache_data(ttl=60, show_spinner=False)
def _load_saved_common_mappings_cached() -> dict:
    """Loads saved manual common-module mappings from ExamAutomationSuite's storage backend
    (Firebase Cloud Firestore on Streamlit Cloud, or local SQLite fallback).
    Cached for 60s to keep Firebase Spark Plan reads minimal (1 doc read per refresh)."""
    if not HAS_SUITE_DB or _suite_get_backend is None:
        return {
            "mappings": [],
            "updated_by": "",
            "updated_by_name": "",
            "updated_at": "",
            "backend_name": "Session-only (Standalone)",
            "is_cloud": False,
            "available": False,
        }
    try:
        backend = _suite_get_backend()
        data = backend.get_setting(COMMON_MAPPINGS_SETTING_KEY) or {}
        return {
            "mappings": _sanitize_mapping_records(data.get("mappings", [])),
            "updated_by": clean_text(data.get("updated_by", "")),
            "updated_by_name": clean_text(data.get("updated_by_name", "")),
            "updated_at": clean_text(data.get("updated_at", "")),
            "backend_name": _suite_get_backend_name() if _suite_get_backend_name else "Database",
            "is_cloud": bool(_suite_is_cloud_persistent()) if _suite_is_cloud_persistent else False,
            "available": True,
        }
    except Exception as exc:
        return {
            "mappings": [],
            "updated_by": "",
            "updated_by_name": "",
            "updated_at": "",
            "backend_name": f"Unavailable ({exc})",
            "is_cloud": False,
            "available": False,
        }


def clear_common_mappings_cache() -> None:
    try:
        _load_saved_common_mappings_cached.clear()
    except Exception:
        pass


def load_saved_common_mappings() -> dict:
    """Returns dict with keys: mappings (list of dicts), updated_by, updated_by_name,
    updated_at, backend_name, is_cloud, available."""
    return _load_saved_common_mappings_cached()


def save_common_module_mappings(records: list, updated_by: str = "", updated_by_name: str = ""):
    """Persists the complete list of 2-column manual common-module mappings to the
    app_settings single document in Firebase Cloud Firestore (or SQLite fallback).
    Returns (success: bool, message: str, saved_records: list)."""
    cleaned = _sanitize_mapping_records(records)
    if not HAS_SUITE_DB or _suite_get_backend is None:
        return False, "Persistent database backend is not available in standalone mode.", cleaned

    try:
        backend = _suite_get_backend()
        now_iso = _suite_utc_now_iso() if _suite_utc_now_iso else datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds")
        payload = {
            "mappings": cleaned,
            "updated_by": clean_text(updated_by),
            "updated_by_name": clean_text(updated_by_name),
            "updated_at": now_iso,
        }
        backend.set_setting(COMMON_MAPPINGS_SETTING_KEY, payload)
        clear_common_mappings_cache()
        bname = _suite_get_backend_name() if _suite_get_backend_name else "Database"
        return True, f"Saved {len(cleaned)} mapping(s) to {bname}.", cleaned
    except Exception as exc:
        return False, f"Failed to save mappings: {exc}", cleaned


def _mappings_list_to_editor_df(records: list) -> pd.DataFrame:
    """Converts saved mapping records into the 2-column DataFrame for st.data_editor."""
    if not records:
        return pd.DataFrame(
            {
                "Module Description (as in file)": pd.Series([], dtype="object"),
                "Common Group Name": pd.Series([], dtype="object"),
            }
        )
    return pd.DataFrame(
        {
            "Module Description (as in file)": [str(r.get("module_description", "")) for r in records],
            "Common Group Name": [str(r.get("common_group_name", "")) for r in records],
        }
    )


def _editor_df_to_records_and_map(mapping_df: pd.DataFrame):
    """Extracts sanitized 2-column records list and {desc: group} dict from st.data_editor."""
    if mapping_df is None or mapping_df.empty:
        return [], {}
    raw_records = []
    for _, m_row in mapping_df.iterrows():
        raw_records.append({
            "module_description": m_row.get("Module Description (as in file)", ""),
            "common_group_name": m_row.get("Common Group Name", ""),
        })
    cleaned = _sanitize_mapping_records(raw_records)
    manual_map = {r["module_description"]: r["common_group_name"] for r in cleaned}
    return cleaned, manual_map


def _get_logged_in_user_identity():
    """Returns (email, display_name) for the active ExamAutomationSuite user."""
    if HAS_SUITE_DB and _suite_get_current_user is not None:
        try:
            u = _suite_get_current_user() or {}
            email = clean_text(u.get("email", ""))
            name = clean_text(u.get("name", "")) or email
            return email, name
        except Exception:
            pass
    email = clean_text(st.session_state.get("user_email", ""))
    name = clean_text(st.session_state.get("user_name", "")) or email
    return email, name


# ===================== FUZZY CLUSTERING =====================

def cluster_canonical_subjects_by_bucket(
    bucket_to_canons: dict,
    threshold: float,
    bucket_canon_students: dict = None,
    bucket_canon_label: dict = None,
):
    """Clusters similar canonical subject names strictly inside each
    (Current Session, normalized Credit, normalized Exam Duration) bucket.

    Two modules sharing even one enrolled student are NEVER merged together,
    regardless of similarity score, preventing same-day exam clashes.

    Returns:
        (mapping, auto_merges, blocked_merges)
    where `mapping` maps (bucket, canon_sub) -> representative canon_sub.
    """
    bucket_canon_students = bucket_canon_students or {}
    bucket_canon_label = bucket_canon_label or {}
    mapping = {}
    auto_merges = []
    blocked_merges = []

    for bucket, canon_set in sorted(bucket_to_canons.items()):
        sem_val, cred_key, dur_fmt = bucket
        canons_sorted = sorted(canon_set)

        # Skip fuzzy matching if threshold is 100% or Credit is blank/missing
        if threshold >= 1.0 or not cred_key:
            for c in canons_sorted:
                mapping[(bucket, c)] = c
            continue

        representatives = []
        rep_students = {}

        for subj in canons_sorted:
            subj_students = bucket_canon_students.get((bucket, subj), set())
            best_ratio = 0.0
            best_rep = None

            for rep in representatives:
                ratio = symmetric_similarity(subj, rep)
                if ratio < threshold:
                    continue

                shared_studs = (
                    (subj_students & rep_students.get(rep, set()))
                    if (subj_students and rep_students.get(rep))
                    else set()
                )
                if shared_studs:
                    blocked_merges.append({
                        "Session": sem_val,
                        "Credit": cred_key,
                        "Exam Duration": dur_fmt,
                        "Subject 1": bucket_canon_label.get((bucket, rep), rep),
                        "Subject 2": bucket_canon_label.get((bucket, subj), subj),
                        "Similarity %": round(ratio * 100, 1),
                        "Shared Students": len(shared_studs),
                        "Sample Student ID(s)": ", ".join(sorted(shared_studs)[:3]),
                    })
                    continue

                if ratio > best_ratio:
                    best_ratio = ratio
                    best_rep = rep

            if best_rep is not None:
                mapping[(bucket, subj)] = best_rep
                rep_students.setdefault(best_rep, set()).update(subj_students)
                auto_merges.append({
                    "Session": sem_val,
                    "Credit": cred_key,
                    "Exam Duration": dur_fmt,
                    "Matched Group": best_rep,
                    "Merged Subject": subj,
                    "Similarity %": round(best_ratio * 100, 1),
                })
            else:
                representatives.append(subj)
                mapping[(bucket, subj)] = subj
                rep_students[subj] = set(subj_students)

    return mapping, auto_merges, blocked_merges


def short_year(y) -> str:
    """Formats academic year string to short format (e.g. '2024-2025' -> '24-25')."""
    y_str = clean_id(y)
    if "-" in y_str:
        parts = y_str.split("-")
        if len(parts) == 2 and len(parts[0]) >= 2 and len(parts[1]) >= 2:
            return f"{parts[0][-2:]}-{parts[1][-2:]}"
    return y_str


def parse_duration_to_seconds(dur_val) -> int:
    """Parses duration string (HH:MM or HH:MM:SS), timedelta, time, or numeric hours into seconds."""
    if dur_val is None or str(dur_val).strip() == "":
        return 0
    try:
        if pd.isna(dur_val):
            return 0
    except (TypeError, ValueError):
        pass

    if isinstance(dur_val, datetime.timedelta):
        return int(dur_val.total_seconds())
    if isinstance(dur_val, datetime.time):
        return dur_val.hour * 3600 + dur_val.minute * 60 + dur_val.second

    dur_str = clean_text(dur_val)
    parts = dur_str.split(":")
    try:
        if len(parts) >= 2:
            hrs = int(parts[0])
            mins = int(parts[1])
            secs = int(float(parts[2])) if len(parts) >= 3 else 0
            return hrs * 3600 + mins * 60 + secs
        return int(round(float(dur_str) * 3600))
    except ValueError:
        return 0


def format_duration(seconds: int) -> str:
    """Formats total seconds into 'HH:MM:SS' string format."""
    hrs = seconds // 3600
    mins = (seconds % 3600) // 60
    return f"{hrs:02d}:{mins:02d}:00"


def _time_start_sort_key(t_str) -> datetime.datetime:
    """Parses the start time of a formatted range like '10:00 AM - 12:00 PM' for sorting."""
    try:
        return datetime.datetime.strptime(str(t_str).split(" - ")[0].strip(), "%I:%M %p")
    except Exception:
        return datetime.datetime.min


def format_time_range(start_time_str: str, duration_seconds: int) -> str:
    """Calculates end time and returns a formatted range '10:00 AM - 12:00 PM'."""
    start_dt = datetime.datetime.strptime(start_time_str, "%I:%M %p")
    end_dt = start_dt + datetime.timedelta(seconds=duration_seconds)
    return f"{start_dt.strftime('%I:%M %p')} - {end_dt.strftime('%I:%M %p')}"


def format_time_for_timetable(time_str: str) -> str:
    """Formats a time range for Timetable sheets ('10:00 am to 12:00 noon')."""
    if not isinstance(time_str, str) or not time_str.strip():
        return str(time_str) if time_str is not None else ""

    s = time_str.replace(" - ", " to ")
    s = s.replace("AM", "am").replace("PM", "pm")

    if " to " in s:
        start_part, end_part = s.split(" to ", 1)
        if start_part.strip() == "12:00 pm":
            start_part = "12:00 noon"
        if end_part.strip() == "12:00 pm":
            end_part = "12:00 noon"
        s = f"{start_part} to {end_part}"
    elif s.strip() == "12:00 pm":
        s = "12:00 noon"

    return s


def map_colors_to_dates(color_dict: dict, start_date: datetime.date, excluded_dates=None) -> dict:
    """Maps slot integers (1, 2, 3...) to actual date objects, skipping Sundays and excluded_dates."""
    excluded_set = set(excluded_dates) if excluded_dates else set()
    max_slot = max(color_dict.values()) if color_dict else 0
    day_date_map = {}
    current_date = start_date
    slot = 1

    while slot <= max_slot:
        if current_date.weekday() != 6 and current_date not in excluded_set:
            day_date_map[slot] = current_date
            slot += 1
        current_date += datetime.timedelta(days=1)

    return day_date_map


def find_public_holiday_hits(dates) -> list:
    """Returns list of (date, holiday_name) for any scheduled dates hitting fixed public holidays."""
    hits = []
    seen = set()
    for d in dates:
        if not isinstance(d, (datetime.date, datetime.datetime)):
            continue
        dd = d.date() if isinstance(d, datetime.datetime) else d
        key = (dd.month, dd.day)
        if key in FIXED_PUBLIC_HOLIDAYS and dd not in seen:
            seen.add(dd)
            hits.append((dd, FIXED_PUBLIC_HOLIDAYS[key]))
    return sorted(hits, key=lambda item: item[0])


def generate_time_options():
    """Generates time options from 07:00 AM to 03:00 PM with 30-minute intervals."""
    times = []
    current = datetime.datetime.strptime("07:00 AM", "%I:%M %p")
    end = datetime.datetime.strptime("03:00 PM", "%I:%M %p")
    while current <= end:
        times.append(current.strftime("%I:%M %p"))
        current += datetime.timedelta(minutes=30)
    return times


def _get_college_short_name(school_name) -> str:
    """Resolves a full School Name to its short code (e.g. NMC, MBC, UPG)."""
    s = clean_text(school_name)
    s_lower = s.lower()
    for fragment, short_name in _COLLEGE_SHORT_NAME_MAP.items():
        if fragment in s_lower:
            return short_name
    return s


def _safe_sheet_name(name: str) -> str:
    """Sanitizes and truncates an Excel worksheet name to meet Excel's 31-character limit."""
    cleaned = re.sub(r"[:\\/?*\[\]]", "-", str(name)).strip()
    if len(cleaned) > 31:
        cleaned = cleaned[:31].rstrip()
    return cleaned or "Sheet"


def _format_cell_value_for_excel(val):
    """Converts pandas missing values to empty string for clean openpyxl export."""
    if val is None:
        return ""
    if isinstance(val, (datetime.date, datetime.datetime, pd.Timestamp)):
        if pd.isna(val):
            return ""
        if isinstance(val, pd.Timestamp):
            return val.to_pydatetime()
        return val
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    return val


def _estimate_weighted_char_len(text: str, is_bold: bool = False) -> float:
    """Estimates horizontal display width in Excel column-width units for Times New Roman 11pt."""
    total = 0.0
    for ch in text:
        if ch in "MW":
            total += 1.42
        elif ch in "iljtfI.,:;!'|`()[]":
            total += 0.50
        elif ch == " ":
            total += 0.45
        elif ch.isupper():
            total += 1.12
        elif ch.isdigit():
            total += 0.92
        else:
            total += 0.86
    if is_bold:
        total *= 1.10
    return total


def _estimate_wrapped_lines(text, effective_col_width: float, is_bold: bool = False) -> int:
    """Estimates how many lines a text string will occupy when wrapped inside an Excel column."""
    if text is None:
        return 1
    s = str(text)
    if not s.strip():
        return 1

    capacity = max(4.0, (effective_col_width - 2.2) * 0.95)
    total_lines = 0

    for paragraph in s.split("\n"):
        para = paragraph.strip()
        if not para:
            total_lines += 1
            continue
        words = para.split(" ")
        cur_width = 0.0
        space_w = _estimate_weighted_char_len(" ", is_bold=is_bold)
        lines_in_para = 1

        for word in words:
            ww = _estimate_weighted_char_len(word, is_bold=is_bold)
            if ww > capacity:
                if cur_width > 0:
                    lines_in_para += 1
                extra = max(1, math.ceil(ww / capacity))
                lines_in_para += extra - 1
                cur_width = ww - (extra - 1) * capacity
            elif cur_width == 0:
                cur_width = ww
            elif cur_width + space_w + ww <= capacity:
                cur_width += space_w + ww
            else:
                lines_in_para += 1
                cur_width = ww

        total_lines += lines_in_para

    return max(1, total_lines)


def _auto_fit_flat_sheet(ws, num_rows: int, num_cols: int, max_width: int = 50, min_width: int = 12):
    """Auto-fits column widths on a flat data sheet with sensible min/max caps."""
    from openpyxl.utils import get_column_letter

    for col_num in range(1, num_cols + 1):
        col_letter = get_column_letter(col_num)
        max_len = 0
        for row_num in range(1, num_rows + 1):
            val = ws.cell(row=row_num, column=col_num).value
            if val is not None and str(val) != "":
                for line in str(val).split("\n"):
                    max_len = max(max_len, len(line))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, min_width), max_width)


# ===================== RE-EXAMINATION: DATA MERGE =====================

def _normalize_header(h) -> str:
    s = str(h).strip().lower()
    s = re.sub(r"[^a-z0-9]+", "", s)
    return s


def _find_column(columns, exact_candidates, prefix_candidates=None):
    norm_map = {}
    for c in columns:
        norm_map.setdefault(_normalize_header(c), c)

    for cand in exact_candidates:
        if cand in norm_map:
            return norm_map[cand]

    if prefix_candidates:
        for norm, orig in norm_map.items():
            for prefix in prefix_candidates:
                if norm.startswith(prefix):
                    return orig
    return None


def normalize_reexam_acad_year(val) -> str:
    match = re.search(r"(\d{4})", str(val))
    return match.group(1) if match else clean_id(val)


def _clean_acad_report_year(val) -> str:
    try:
        return str(int(float(val))).strip()
    except (ValueError, TypeError):
        return clean_id(val).upper()


def build_reexam_merged_dataset(reexam_df: pd.DataFrame, acad_df: pd.DataFrame):
    """Merges ZREEXAM_REPORT with ZACAD_REPORT and tracks every uploaded ZREEXAM_REPORT row.

    Returns:
        (merged_df, excluded_raw_df, raw_reexam_with_idx, error_msg)
    """
    r_prog_code = _find_column(reexam_df.columns, ["progcode"])
    r_prog_name = _find_column(reexam_df.columns, ["progname"])
    r_module_code = _find_column(reexam_df.columns, ["modulecode"])
    r_module_name = _find_column(reexam_df.columns, ["modulename"])
    r_student_number = _find_column(reexam_df.columns, ["studentnumber"])
    r_roll_number = _find_column(reexam_df.columns, ["rollnumber"])
    r_student_name = _find_column(reexam_df.columns, ["studentname"])
    r_acad_year = _find_column(reexam_df.columns, ["acadyear"])
    r_acad_session = _find_column(reexam_df.columns, ["acadsession"])
    r_gr_applicable = _find_column(reexam_df.columns, ["grapplicable"])
    r_appraisal_desc = _find_column(
        reexam_df.columns, ["appraisaldescription"], prefix_candidates=["appraisaldescri"]
    )

    missing_reexam = []
    for label, col in [
        ("Prog. Code", r_prog_code), ("Prog. Name", r_prog_name),
        ("Module code", r_module_code), ("Module name", r_module_name),
        ("Student number", r_student_number), ("Roll number", r_roll_number),
        ("Student name", r_student_name), ("Acad. Year", r_acad_year),
        ("Acad. Session", r_acad_session), ("GR Applicable", r_gr_applicable),
        ("Appraisal Description", r_appraisal_desc),
    ]:
        if not col:
            missing_reexam.append(label)

    a_school = _find_column(acad_df.columns, ["schoolname"])
    a_prog_abbr = _find_column(acad_df.columns, ["programabbreviation"])
    a_ay = _find_column(acad_df.columns, ["currentacademicyear"])
    a_session = _find_column(acad_df.columns, ["currentsession"])
    a_mod_abbr = _find_column(acad_df.columns, ["moduleabbreviation"])
    a_credit = _find_column(acad_df.columns, ["credit"])
    a_gr_applicable = _find_column(acad_df.columns, ["isgrapplicable"])
    a_exam_mode = _find_column(acad_df.columns, ["exammode"])
    a_exam_duration = _find_column(acad_df.columns, ["examduration"])

    missing_acad = []
    for label, col in [
        ("School Name", a_school), ("Program Abbreviation", a_prog_abbr),
        ("Current Academic Year", a_ay), ("Current Session", a_session),
        ("Module Abbreviation", a_mod_abbr), ("Credit", a_credit),
        ("Is GR Applicable?", a_gr_applicable), ("Exam Mode", a_exam_mode),
        ("Exam Duration", a_exam_duration),
    ]:
        if not col:
            missing_acad.append(label)

    if missing_reexam or missing_acad:
        parts = []
        if missing_reexam:
            parts.append(f"Re-exam Applications List is missing: {', '.join(missing_reexam)}")
        if missing_acad:
            parts.append(f"Academic Report is missing: {', '.join(missing_acad)}")
        return None, None, None, " | ".join(parts)

    raw_indexed = reexam_df.reset_index(drop=True).copy()
    raw_indexed["_orig_idx"] = raw_indexed.index

    acad_f = acad_df[
        (acad_df[a_exam_mode].apply(lambda v: clean_text(v).upper()) == "WRIT") &
        (acad_df[a_gr_applicable].apply(lambda v: clean_text(v).upper()) == "Y")
    ].copy()

    acad_f["_lookup_key"] = (
        acad_f[a_prog_abbr].apply(lambda v: clean_id(v).upper()) + "|" +
        acad_f[a_mod_abbr].apply(lambda v: clean_id(v).upper()) + "|" +
        acad_f[a_session].apply(lambda v: clean_text(v).upper()) + "|" +
        acad_f[a_ay].apply(_clean_acad_report_year)
    )
    acad_lookup = acad_f.drop_duplicates(subset="_lookup_key", keep="first").set_index("_lookup_key")

    merged_rows = []
    excluded_rows = []
    orig_cols = [c for c in reexam_df.columns]

    for _, r in raw_indexed.iterrows():
        orig_idx = int(r["_orig_idx"])
        gr_val = clean_text(r[r_gr_applicable])
        ap_val = clean_text(r[r_appraisal_desc])

        filter_reasons = []
        if gr_val.upper() != "YES":
            filter_reasons.append(f"GR Applicable is not YES (value: {gr_val or 'Blank'})")
        if ap_val.upper() != "SEM ACTUAL":
            filter_reasons.append(f"Appraisal Description is not Sem Actual (value: {ap_val or 'Blank'})")

        if filter_reasons:
            ex_rec = {c: r[c] for c in orig_cols}
            ex_rec["Exclusion Reason"] = "; ".join(filter_reasons)
            excluded_rows.append(ex_rec)
            continue

        norm_ay = normalize_reexam_acad_year(r[r_acad_year])
        prog_code = clean_id(r[r_prog_code])
        mod_code = clean_id(r[r_module_code])
        acad_sess = clean_text(r[r_acad_session])
        key = f"{prog_code.upper()}|{mod_code.upper()}|{acad_sess.upper()}|{norm_ay}"

        match = acad_lookup.loc[key] if key in acad_lookup.index else None
        incomplete = match is None

        mod_name = clean_text(r[r_module_name])
        stud_num = clean_id(r[r_student_number])

        if incomplete:
            ex_rec = {c: r[c] for c in orig_cols}
            ex_rec["Exclusion Reason"] = (
                "Incomplete Data — No matching WRIT / GR=Y record in Academic Report [ZACAD_REPORT]"
            )
            excluded_rows.append(ex_rec)
        elif not mod_name or not stud_num:
            miss = []
            if not mod_name:
                miss.append("Module name")
            if not stud_num:
                miss.append("Student number")
            ex_rec = {c: r[c] for c in orig_cols}
            ex_rec["Exclusion Reason"] = f"Missing required field(s): {', '.join(miss)}"
            excluded_rows.append(ex_rec)
            continue

        merged_rows.append({
            "_orig_idx": orig_idx,
            "School Name": clean_text(match[a_school]) if match is not None else "",
            "Program Abbreviation": prog_code,
            "Program Name": clean_text(r[r_prog_name]),
            "Current Academic Year": norm_ay,
            "Current Session": acad_sess,
            "Module Abbreviation": mod_code,
            "Module Description": mod_name,
            "Credit": match[a_credit] if match is not None else "",
            "Student Number": stud_num,
            "Student Roll Number": clean_id(r[r_roll_number]),
            "Student Name": clean_text(r[r_student_name]),
            "Exam Mode": clean_text(match[a_exam_mode]) if match is not None else "",
            "Exam Duration": clean_text(match[a_exam_duration]) if match is not None else "",
            "Incomplete Data": "Yes" if incomplete else "No",
        })

    merged_df = pd.DataFrame(merged_rows)
    excluded_raw_df = (
        pd.DataFrame(excluded_rows, columns=orig_cols + ["Exclusion Reason"])
        if excluded_rows
        else pd.DataFrame(columns=orig_cols + ["Exclusion Reason"])
    )
    return merged_df, excluded_raw_df, raw_indexed, None


# ===================== SOLVER ENGINE (OR-TOOLS CP-SAT + NETWORKX FALLBACK) =====================

def _find_greedy_clique(G: nx.Graph) -> list:
    """Finds a strong clique quickly to establish a lower bound and break Stage-1 symmetry."""
    if G.number_of_nodes() == 0:
        return []

    best_clique = []
    nodes_by_deg = sorted(G.nodes(), key=lambda n: G.degree(n), reverse=True)
    for start in nodes_by_deg[:min(40, len(nodes_by_deg))]:
        clique = [start]
        candidates = sorted(G.neighbors(start), key=lambda n: G.degree(n), reverse=True)
        for cand in candidates:
            if all(G.has_edge(cand, member) for member in clique):
                clique.append(cand)
        if len(clique) > len(best_clique):
            best_clique = clique

    if G.number_of_nodes() <= 180 and G.number_of_edges() <= 3500:
        try:
            for idx, clique in enumerate(nx.find_cliques(G)):
                if len(clique) > len(best_clique):
                    best_clique = list(clique)
                if idx >= 5000:
                    break
        except Exception:
            pass

    return best_clique


def _run_networkx_multistrategy(G: nx.Graph) -> dict:
    """Runs multiple NetworkX coloring strategies and returns the fewest-day 1-indexed map."""
    if G.number_of_nodes() == 0:
        return {}

    strategies = [
        "DSATUR",
        "largest_first",
        "smallest_last",
        "independent_set",
        "connected_sequential_bfs",
        "connected_sequential_dfs",
    ]
    best_col = None
    best_k = G.number_of_nodes() + 1

    for strat in strategies:
        try:
            col = nx.coloring.greedy_color(G, strategy=strat)
            k = (max(col.values()) + 1) if col else 0
            if k < best_k:
                best_k = k
                best_col = col
        except Exception:
            continue

    rng = random.Random(42)
    nodes_list = list(G.nodes())
    for _ in range(3):
        perm = nodes_list[:]
        rng.shuffle(perm)
        try:
            col = {}
            for node in perm:
                nbr_colors = {col[nbr] for nbr in G.neighbors(node) if nbr in col}
                c = 0
                while c in nbr_colors:
                    c += 1
                col[node] = c
            k = (max(col.values()) + 1) if col else 0
            if k < best_k:
                best_k = k
                best_col = col
        except Exception:
            continue

    return {node: c + 1 for node, c in best_col.items()}


def _rerank_and_compact_networkx(
    G: nx.Graph,
    color_map: dict,
    node_students_count: dict,
    node_dur_sec: dict,
    node_avg_credit: dict,
    node_max_credit: dict,
    priority_mode: str,
) -> dict:
    """Re-ranks NetworkX partitions and performs pull-forward compaction or load balancing."""
    if not color_map:
        return {}

    partition_nodes = {}
    for nk, slot in color_map.items():
        partition_nodes.setdefault(slot, []).append(nk)

    def _partition_weight(slot):
        nodes = partition_nodes[slot]
        total_studs = sum(node_students_count.get(n, 0) for n in nodes)
        num_nodes = len(nodes)
        durs = [node_dur_sec.get(n, 0) for n in nodes]
        max_dur = max(durs) if durs else 0
        avg_dur = (sum(durs) / len(durs)) if durs else 0
        creds = [node_avg_credit.get(n) for n in nodes if node_avg_credit.get(n) is not None]
        max_cred = max((node_max_credit.get(n, 0.0) for n in nodes), default=0.0)
        avg_cred = (sum(creds) / len(creds)) if creds else 0.0

        if priority_mode == PRIORITY_DURATION:
            return (max_dur, avg_dur, max_cred, avg_cred, total_studs)
        return (total_studs, num_nodes, max_dur, max_cred)

    ranked_slots = sorted(partition_nodes.keys(), key=_partition_weight, reverse=True)
    slot_rank_map = {old_s: new_s for new_s, old_s in enumerate(ranked_slots, start=1)}
    cur = {n: slot_rank_map[s] for n, s in color_map.items()}

    if priority_mode == PRIORITY_BALANCED:
        num_days = max(cur.values())
        for _ in range(4):
            day_load = {d: 0 for d in range(1, num_days + 1)}
            for n, d in cur.items():
                day_load[d] += node_students_count.get(n, 0)
            improved = False
            nodes_sorted = sorted(
                G.nodes(), key=lambda n: (node_students_count.get(n, 0), G.degree(n)), reverse=True
            )
            for n in nodes_sorted:
                d_cur = cur[n]
                w_n = node_students_count.get(n, 0)
                nbr_days = {cur[nbr] for nbr in G.neighbors(n)}
                best_d = d_cur
                best_peak = day_load[d_cur]
                for d_try in range(1, num_days + 1):
                    if d_try == d_cur or d_try in nbr_days:
                        continue
                    if day_load[d_try] + w_n < best_peak:
                        best_peak = day_load[d_try] + w_n
                        best_d = d_try
                if best_d != d_cur:
                    day_load[d_cur] -= w_n
                    day_load[best_d] += w_n
                    cur[n] = best_d
                    improved = True
            if not improved:
                break
        final_parts = {}
        for n, d in cur.items():
            final_parts.setdefault(d, []).append(n)
        final_order = sorted(
            final_parts.keys(),
            key=lambda d: sum(node_students_count.get(n, 0) for n in final_parts[d]),
            reverse=True,
        )
        remap = {old_d: new_d for new_d, old_d in enumerate(final_order, start=1)}
        return {n: remap[d] for n, d in cur.items()}

    if priority_mode == PRIORITY_DURATION:
        order_key = lambda n: (
            node_dur_sec.get(n, 0),
            node_avg_credit.get(n, 0.0) or 0.0,
            node_students_count.get(n, 0),
            G.degree(n),
        )
    else:
        order_key = lambda n: (
            node_students_count.get(n, 0),
            G.degree(n),
            node_dur_sec.get(n, 0),
        )

    nodes_sorted = sorted(G.nodes(), key=order_key, reverse=True)
    for _ in range(3):
        changed = False
        for n in nodes_sorted:
            cur_d = cur[n]
            nbr_days = {cur[nbr] for nbr in G.neighbors(n)}
            for target_d in range(1, cur_d):
                if target_d not in nbr_days:
                    cur[n] = target_d
                    changed = True
                    break
        if not changed:
            break

    used_days = sorted(set(cur.values()))
    compact_map = {old_d: new_d for new_d, old_d in enumerate(used_days, start=1)}
    return {n: compact_map[d] for n, d in cur.items()}


def solve_schedule_slots(
    G: nx.Graph,
    node_students_count: dict,
    node_dur_sec: dict,
    node_avg_credit: dict,
    node_max_credit: dict,
    priority_mode: str = PRIORITY_STUDENTS,
    max_time_sec: float = 20.0,
    force_fallback: bool = False,
):
    """Assigns every graph node to a 1-indexed Day slot with zero clashes.

    Uses OR-Tools CP-SAT (Stage 1: minimum possible days, Stage 2: optimize day placement
    for the chosen Priority Mode), falling back automatically to multi-strategy NetworkX
    if OR-Tools is unavailable, graph exceeds 500 nodes, or the time limit is reached.
    """
    t_start = time.time()
    if G.number_of_nodes() == 0:
        return {}, {
            "engine": "None",
            "status": "Empty graph",
            "days_used": 0,
            "lower_bound": 0,
            "solve_seconds": 0.0,
        }

    best_clique = _find_greedy_clique(G)
    lb = max(1, len(best_clique))

    nx_raw_sol = _run_networkx_multistrategy(G)
    nx_compacted_sol = _rerank_and_compact_networkx(
        G, nx_raw_sol, node_students_count, node_dur_sec, node_avg_credit, node_max_credit, priority_mode
    )
    ub = max(nx_compacted_sol.values())

    nodes = list(G.nodes())
    n_idx = {n: i for i, n in enumerate(nodes)}
    num_nodes = len(nodes)
    edges = [(n_idx[u], n_idx[v]) for u, v in G.edges()]

    use_cpsat = HAS_ORTOOLS and (not force_fallback) and num_nodes <= 500
    if use_cpsat:
        try:
            opt_D = ub
            stage1_budget = max_time_sec * 0.45
            stage1_start = time.time()

            if lb < ub:
                for D_try in range(lb, ub):
                    rem = stage1_budget - (time.time() - stage1_start)
                    if rem <= 0.5:
                        break
                    m1 = cp_model.CpModel()
                    x1 = {(i, d): m1.NewBoolVar(f"x_{i}_{d}") for i in range(num_nodes) for d in range(D_try)}
                    for i in range(num_nodes):
                        m1.AddExactlyOne(x1[i, d] for d in range(D_try))
                    for iu, iv in edges:
                        for d in range(D_try):
                            m1.Add(x1[iu, d] + x1[iv, d] <= 1)
                    for c_idx, c_node in enumerate(best_clique):
                        if c_idx < D_try:
                            m1.Add(x1[n_idx[c_node], c_idx] == 1)

                    s1 = cp_model.CpSolver()
                    s1.parameters.max_time_in_seconds = min(8.0, rem)
                    st1 = s1.Solve(m1)
                    if st1 in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                        opt_D = D_try
                        break

            stage2_rem = max(4.0, max_time_sec - (time.time() - t_start))
            m2 = cp_model.CpModel()
            x2 = {(i, d): m2.NewBoolVar(f"y_{i}_{d}") for i in range(num_nodes) for d in range(opt_D)}
            for i in range(num_nodes):
                m2.AddExactlyOne(x2[i, d] for d in range(opt_D))
            for iu, iv in edges:
                for d in range(opt_D):
                    m2.Add(x2[iu, d] + x2[iv, d] <= 1)

            if ub == opt_D:
                for i, node in enumerate(nodes):
                    hint_d = nx_compacted_sol[node] - 1
                    for d in range(opt_D):
                        m2.AddHint(x2[i, d], 1 if d == hint_d else 0)

            solver2 = cp_model.CpSolver()

            if priority_mode == PRIORITY_BALANCED:
                total_studs = sum(node_students_count.get(n, 0) for n in nodes)
                peak = m2.NewIntVar(0, total_studs, "peak_students")
                for d in range(opt_D):
                    m2.Add(sum(node_students_count.get(nodes[i], 0) * x2[i, d] for i in range(num_nodes)) <= peak)
                m2.Minimize(peak)
                solver2.parameters.max_time_in_seconds = stage2_rem * 0.55
                st2a = solver2.Solve(m2)
                if st2a in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                    best_peak = int(round(solver2.ObjectiveValue()))
                    m2.Add(peak <= best_peak)
                    m2.Maximize(
                        sum(
                            (node_students_count.get(nodes[i], 0) * 10 + 1) * (opt_D - d) * x2[i, d]
                            for i in range(num_nodes)
                            for d in range(opt_D)
                        )
                    )
                    solver2b = cp_model.CpSolver()
                    solver2b.parameters.max_time_in_seconds = max(2.0, stage2_rem * 0.45)
                    st2b = solver2b.Solve(m2)
                    chosen_solver = solver2b if st2b in (cp_model.OPTIMAL, cp_model.FEASIBLE) else solver2
                    chosen_status = st2b if st2b in (cp_model.OPTIMAL, cp_model.FEASIBLE) else st2a
                    sol = {
                        nodes[i]: next(d + 1 for d in range(opt_D) if chosen_solver.Value(x2[i, d]) == 1)
                        for i in range(num_nodes)
                    }
                    return sol, {
                        "engine": "OR-Tools CP-SAT",
                        "status": f"Balanced (peak {best_peak} students/day; {chosen_solver.StatusName(chosen_status).title()})",
                        "days_used": opt_D,
                        "lower_bound": lb,
                        "solve_seconds": round(time.time() - t_start, 2),
                    }
            else:
                if priority_mode == PRIORITY_DURATION:
                    weights = [
                        (node_dur_sec.get(nodes[i], 0) // 60) * 1000
                        + int(round((node_avg_credit.get(nodes[i], 0.0) or 0.0) * 10)) * 50
                        + min(node_students_count.get(nodes[i], 0), 49)
                        for i in range(num_nodes)
                    ]
                else:
                    mult = max(100, num_nodes + 1)
                    weights = [node_students_count.get(nodes[i], 0) * mult + 1 for i in range(num_nodes)]

                m2.Maximize(
                    sum(weights[i] * (opt_D - d) * x2[i, d] for i in range(num_nodes) for d in range(opt_D))
                )
                solver2.parameters.max_time_in_seconds = stage2_rem
                st2 = solver2.Solve(m2)
                if st2 in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                    sol = {
                        nodes[i]: next(d + 1 for d in range(opt_D) if solver2.Value(x2[i, d]) == 1)
                        for i in range(num_nodes)
                    }
                    used_days = sorted(set(sol.values()))
                    compact_map = {old_d: new_d for new_d, old_d in enumerate(used_days, start=1)}
                    sol = {n: compact_map[d] for n, d in sol.items()}
                    return sol, {
                        "engine": "OR-Tools CP-SAT",
                        "status": solver2.StatusName(st2).title(),
                        "days_used": max(sol.values()),
                        "lower_bound": lb,
                        "solve_seconds": round(time.time() - t_start, 2),
                    }
        except Exception:
            pass

    if force_fallback:
        reason = "Fallback mode requested"
    elif not HAS_ORTOOLS:
        reason = "OR-Tools not installed"
    elif num_nodes > 500:
        reason = "Large graph (>500 subject groups)"
    else:
        reason = "Time limit reached"

    return nx_compacted_sol, {
        "engine": "NetworkX fallback",
        "status": f"Completed ({reason})",
        "days_used": max(nx_compacted_sol.values()),
        "lower_bound": lb,
        "solve_seconds": round(time.time() - t_start, 2),
    }


# ===================== CORE SCHEDULING ALGORITHM =====================

def generate_timetable(
    df: pd.DataFrame,
    is_reexam: bool,
    start_date: datetime.date,
    start_time_str: str,
    fuzzy_threshold: float = 0.85,
    manual_module_map: dict = None,
    excluded_dates=None,
    priority_mode: str = PRIORITY_STUDENTS,
    raw_source_df: pd.DataFrame = None,
    pre_excluded_df: pd.DataFrame = None,
    force_fallback: bool = False,
):
    """Generates clash-free timetable (split by Academic Year for both modes).

    Common-module rule (applies to exact, fuzzy, AND manual matching):
      1. Exact match on (Current Session, normalized Credit, normalized Exam Duration)
      2. Matching normalized subject name — ignoring case, spaces, special characters,
         brackets (keeping words inside brackets), and Module Codes
      3. Never merges two modules that share an enrolled student (prevents clashes)
      4. Counts & color-highlights as 'Common' ONLY when spanning 2+ programs or colleges
    """
    col_map = {str(col).strip().lower().replace(" ", ""): col for col in df.columns}

    c_sub = col_map.get("moduledescription", col_map.get("subjectname"))
    c_stud = col_map.get("studentnumber")
    c_prog = col_map.get("programname", col_map.get("programmename"))
    c_college = col_map.get("schoolname", col_map.get("collegename"))
    c_ay = col_map.get("currentacademicyear", col_map.get("academicyear"))
    c_sem = col_map.get("currentsession", col_map.get("semester"))
    c_dur = col_map.get("examduration", col_map.get("duration"))

    c_prog_abbr = col_map.get("programabbreviation")
    c_mod_abbr = col_map.get("moduleabbreviation")
    c_credit = col_map.get("credit")
    c_student_na = col_map.get("studentna")

    missing = []
    if not c_sub: missing.append("Module Description")
    if not c_stud: missing.append("Student Number")
    if not c_prog: missing.append("Program Name")
    if not c_college: missing.append("School Name")
    if not c_ay: missing.append("Current Academic Year")
    if not c_sem: missing.append("Current Session")
    if not c_dur: missing.append("Exam Duration")

    if missing:
        st.error(f"Missing required columns in uploaded Excel file(s): {', '.join(missing)}")
        return None, {}, {}, pd.DataFrame(), pd.DataFrame()

    if "_orig_idx" not in df.columns:
        work_df = df.reset_index(drop=True).copy()
        work_df["_orig_idx"] = work_df.index
        if raw_source_df is None:
            raw_source_df = work_df.copy()
    else:
        work_df = df.copy()
        if raw_source_df is None:
            raw_source_df = work_df.copy()

    orig_raw_cols = [c for c in raw_source_df.columns if c != "_orig_idx"]
    regular_excluded_records = []

    if not is_reexam:
        keep_mask = []
        for _, row in work_df.iterrows():
            reasons = []
            if c_student_na and c_student_na in work_df.columns:
                na_val = clean_text(row[c_student_na])
                if na_val.upper() != "WRIT":
                    reasons.append(f"Student NA is not WRIT (value: {na_val or 'Blank'})")
            sub_val = clean_text(row[c_sub])
            stud_val = clean_id(row[c_stud])
            if not sub_val:
                reasons.append("Missing Module Description")
            if not stud_val:
                reasons.append("Missing Student Number")

            if reasons:
                keep_mask.append(False)
                ex_rec = {c: row[c] for c in orig_raw_cols if c in row.index}
                ex_rec["Exclusion Reason"] = "; ".join(reasons)
                regular_excluded_records.append(ex_rec)
            else:
                keep_mask.append(True)
        work_df = work_df[pd.Series(keep_mask, index=work_df.index)].copy()
    else:
        keep_mask = [
            bool(clean_text(row[c_sub]) and clean_id(row[c_stud]))
            for _, row in work_df.iterrows()
        ]
        work_df = work_df[pd.Series(keep_mask, index=work_df.index)].copy()

    if work_df.empty:
        st.warning("No valid rows remained after filtering blank or ineligible records.")
        excluded_out = (
            pre_excluded_df.copy()
            if pre_excluded_df is not None
            else pd.DataFrame(regular_excluded_records, columns=orig_raw_cols + ["Exclusion Reason"])
        )
        return pd.DataFrame(), {}, {}, pd.DataFrame(), excluded_out

    # Build space/bracket/special-char/case-insensitive manual lookup tables
    manual_exact_compact = {}  # compact_alnum_key(desc) -> display_group_name
    manual_canon_fallback = {}  # canonical_subject(desc) -> display_group_name
    manual_group_display = {}   # canonical_subject(group_name) -> display_group_name
    if manual_module_map:
        for k, v in manual_module_map.items():
            k_clean = clean_text(k)
            v_clean = clean_text(v)
            if not k_clean or not v_clean:
                continue
            ck = compact_alnum_key(k_clean)
            cn = canonical_subject(k_clean)
            g_canon = canonical_subject(v_clean)
            if ck:
                manual_exact_compact[ck] = v_clean
            if cn:
                manual_canon_fallback[cn] = v_clean
            if g_canon:
                manual_group_display.setdefault(g_canon, v_clean)

    def lookup_manual_group(subject_text: str):
        """Matches manual entries ignoring case, spaces, special characters, and brackets."""
        ck = compact_alnum_key(subject_text)
        if ck and ck in manual_exact_compact:
            return manual_exact_compact[ck]
        cn = canonical_subject(subject_text)
        if cn and cn in manual_canon_fallback:
            return manual_canon_fallback[cn]
        return None

    # Step 1: Collect canonical names & student sets scoped inside (Session, Credit, Duration) buckets
    bucket_to_canons = {}
    bucket_canon_students = {}
    bucket_canon_label = {}
    manual_group_buckets = {}
    manual_bucket_students = {}

    for _, row in work_df.iterrows():
        subject_raw = clean_text(row[c_sub])
        stud_val = clean_id(row[c_stud])
        if not subject_raw or not stud_val:
            continue

        sem = clean_text(row[c_sem])
        dur_sec = parse_duration_to_seconds(row[c_dur])
        dur_fmt = format_duration(dur_sec)
        credit_clean = row[c_credit] if c_credit else ""
        credit_key = normalize_credit_key(credit_clean)
        bucket = (sem, credit_key, dur_fmt)

        man_grp_raw = lookup_manual_group(subject_raw)
        if man_grp_raw is not None:
            grp_canon = canonical_subject(man_grp_raw)
            grp_disp = manual_group_display.get(grp_canon, man_grp_raw)
            manual_group_buckets.setdefault((grp_canon, grp_disp), set()).add(
                (sem, credit_key or "Blank", dur_fmt, subject_raw)
            )
            manual_bucket_students.setdefault((grp_canon, grp_disp, bucket), {}).setdefault(
                subject_raw.upper(), set()
            ).add(stud_val)
            continue

        if credit_key:
            base_canon = canonical_subject(subject_raw)
            bucket_to_canons.setdefault(bucket, set()).add(base_canon)
            bucket_canon_students.setdefault((bucket, base_canon), set()).add(stud_val)
            bucket_canon_label.setdefault((bucket, base_canon), subject_raw)

    # Detect manual mappings whose entries differ in Session / Credit / Duration (kept separate!)
    manual_mapping_mismatches = []
    for (grp_canon, grp_disp), entries in sorted(manual_group_buckets.items()):
        distinct_scds = {(s, cr, d) for s, cr, d, _ in entries}
        if len(distinct_scds) > 1:
            for s, cr, d, raw_d in sorted(entries):
                manual_mapping_mismatches.append({
                    "Common Group Name": grp_disp,
                    "Module Description": raw_d,
                    "Session": s,
                    "Credit": cr,
                    "Exam Duration": d,
                    "Action Taken": "Kept separate (Session / Credit / Duration mismatch)",
                })

    # Detect manual mappings that merge two different raw modules taken by the SAME student
    manual_clash_warnings = []
    for (grp_canon, grp_disp, bucket), raw_to_studs in sorted(manual_bucket_students.items()):
        raws = sorted(raw_to_studs.keys())
        for i in range(len(raws)):
            for j in range(i + 1, len(raws)):
                ov = raw_to_studs[raws[i]] & raw_to_studs[raws[j]]
                if ov:
                    manual_clash_warnings.append({
                        "Common Group Name": grp_disp,
                        "Session": bucket[0],
                        "Credit": bucket[1] or "Blank",
                        "Exam Duration": bucket[2],
                        "Subject 1": raws[i],
                        "Subject 2": raws[j],
                        "Shared Students": len(ov),
                    })

    # Step 2: Fuzzy-cluster canonical names strictly within each (Session, Credit, Duration) bucket
    fuzzy_bucket_map, auto_fuzzy_merges, blocked_fuzzy_merges = cluster_canonical_subjects_by_bucket(
        bucket_to_canons, fuzzy_threshold, bucket_canon_students, bucket_canon_label
    )

    def resolve_node_key(subject_text: str, sem: str, credit_key: str, dur_fmt: str,
                         college: str, prog_abbr: str, mod_abbr: str):
        # Blank credit rows never auto-merge with other blank-credit programs/codes
        if not credit_key:
            return (
                f"{_BLANK_CREDIT_NODE_PREFIX}|{college}|{prog_abbr}|{mod_abbr}|{compact_alnum_key(subject_text)}",
                sem,
                "",
                dur_fmt,
            )
        bucket = (sem, credit_key, dur_fmt)
        man_grp_raw = lookup_manual_group(subject_text)
        if man_grp_raw is not None:
            eff = canonical_subject(man_grp_raw)
        else:
            base_c = canonical_subject(subject_text)
            eff = fuzzy_bucket_map.get((bucket, base_c), base_c)
        return (eff, sem, credit_key, dur_fmt)

    # Step 3: Populate graph nodes & row groups (split by Academic Year for BOTH modes)
    node_students = {}
    node_dur_sec = {}
    node_credits_map = {}

    row_students = {}
    student_to_nodes = {}
    student_meta = {}
    orig_idx_to_node = {}

    for _, row in work_df.iterrows():
        subject = clean_text(row[c_sub])
        stud = clean_id(row[c_stud])
        if not subject or not stud:
            continue

        sem = clean_text(row[c_sem])
        ay = short_year(row[c_ay])
        dur_sec = parse_duration_to_seconds(row[c_dur])
        dur_fmt = format_duration(dur_sec)
        college = clean_text(row[c_college])
        prog = clean_text(row[c_prog])
        prog_abbr = clean_id(row[c_prog_abbr]) if c_prog_abbr else ""
        mod_abbr = clean_id(row[c_mod_abbr]) if c_mod_abbr else ""
        credit_clean = row[c_credit] if c_credit else ""
        credit_num = parse_credit_value(credit_clean)
        credit_key = normalize_credit_key(credit_clean)

        node_key = resolve_node_key(subject, sem, credit_key, dur_fmt, college, prog_abbr, mod_abbr)

        if node_key not in node_students:
            node_students[node_key] = set()
            node_dur_sec[node_key] = dur_sec
            node_credits_map[node_key] = {}

        node_students[node_key].add(stud)

        if credit_num is not None:
            mod_credit_key = (college, prog_abbr, mod_abbr, subject, sem)
            node_credits_map[node_key].setdefault(mod_credit_key, credit_num)

        row_key = (college, prog_abbr, prog, sem, ay, mod_abbr, subject, credit_key, dur_fmt, node_key)
        row_students.setdefault(row_key, set()).add(stud)

        student_to_nodes.setdefault(stud, set()).add(node_key)
        student_meta.setdefault(stud, (prog_abbr, prog, college))

        orig_idx_to_node[int(row["_orig_idx"])] = (node_key, dur_sec)

    # Step 4: Build conflict graph with exact per-node student counts
    node_students_count = {nk: len(studs) for nk, studs in node_students.items()}
    node_avg_credit = {
        nk: (sum(cmap.values()) / len(cmap)) if cmap else None
        for nk, cmap in node_credits_map.items()
    }
    node_max_credit = {
        nk: max(cmap.values()) if cmap else 0.0
        for nk, cmap in node_credits_map.items()
    }

    G = nx.Graph()
    for nk, cnt in node_students_count.items():
        G.add_node(nk, weight=cnt)

    for stud, nodes in student_to_nodes.items():
        node_list = list(nodes)
        for i in range(len(node_list)):
            for j in range(i + 1, len(node_list)):
                G.add_edge(node_list[i], node_list[j])

    # Step 5: Solve optimal clash-free schedule
    color_assignment, solver_info = solve_schedule_slots(
        G=G,
        node_students_count=node_students_count,
        node_dur_sec=node_dur_sec,
        node_avg_credit=node_avg_credit,
        node_max_credit=node_max_credit,
        priority_mode=priority_mode,
        force_fallback=force_fallback,
    )

    day_date_map = map_colors_to_dates(color_assignment, start_date, excluded_dates=excluded_dates)

    # Step 6: Build main schedule DataFrame (split by Academic Year; ascending duration per day)
    output_rows = []
    for row_key, stud_set in row_students.items():
        college, p_abbr, prog_val, sem_val, ay_val, m_abbr, sub_val, cred_key, dur_fmt, nk = row_key
        assigned_slot = color_assignment.get(nk, 1)
        dur_sec = node_dur_sec.get(nk, parse_duration_to_seconds(dur_fmt))
        cred_num = parse_credit_value(cred_key)
        if cred_num is None:
            cred_display = cred_key
        else:
            cred_display = int(cred_num) if cred_num.is_integer() else cred_num

        output_rows.append({
            "School Name": college,
            "Program Abbreviation": p_abbr,
            "Program Name": prog_val,
            "Current Session": sem_val,
            "Module Abbreviation": m_abbr,
            "Module Description": sub_val,
            "Current Academic Year": ay_val,
            "Credit": cred_display,
            "Students": len(stud_set),
            "Exam Duration": dur_fmt,
            "Exam Date": day_date_map.get(assigned_slot, ""),
            "Time": format_time_range(start_time_str, dur_sec),
            "Day": f"Day {assigned_slot}",
            "_node_key": nk,
            "_cred_key": cred_key,
        })

    target_columns = [
        "School Name", "Program Abbreviation", "Program Name", "Current Session",
        "Module Abbreviation", "Module Description", "Current Academic Year",
        "Credit", "Students", "Exam Duration", "Exam Date", "Time", "Day",
    ]
    out_full = pd.DataFrame(output_rows)
    out_full["_time_sort"] = out_full["Time"].apply(_time_start_sort_key)
    out_full["_dur_sort"] = out_full["Exam Duration"].apply(parse_duration_to_seconds)
    out_full = (
        out_full.sort_values(
            ["Exam Date", "_time_sort", "_dur_sort", "School Name", "Program Abbreviation", "Module Abbreviation", "Current Academic Year"],
            ascending=[True, True, True, True, True, True, True],
        )
        .drop(columns=["_time_sort", "_dur_sort"])
        .reset_index(drop=True)
    )

    # Step 7: Identify TRUE Common Modules strictly per node_key (same Session + Credit + Duration)
    # and ONLY when spanning 2+ different programs OR 2+ different colleges!
    common_module_color_map = {}  # (clean_desc, session, credit_key, dur_fmt) -> hex
    common_group_summary = []
    color_index = 0

    for nk, group_df in sorted(out_full.groupby("_node_key", sort=True), key=lambda kv: str(kv[0])):
        is_common = (
            len(group_df["Program Name"].unique()) > 1
            or len(group_df["Program Abbreviation"].unique()) > 1
            or len(group_df["School Name"].unique()) > 1
        )
        if not is_common:
            continue

        chosen_hex = PALETTE_HEX[color_index % len(PALETTE_HEX)]
        color_index += 1

        for _, gr in group_df.iterrows():
            ck = (
                clean_text(gr["Module Description"]),
                clean_text(gr["Current Session"]),
                str(gr["_cred_key"]),
                clean_text(gr["Exam Duration"]),
            )
            common_module_color_map[ck] = chosen_hex

        raw_names = sorted(set(group_df["Module Description"].astype(str)))
        group_label = manual_group_display.get(nk[0], raw_names[0] if raw_names else nk[0])

        common_group_summary.append({
            "Group": group_label,
            "Session": nk[1],
            "Credit": nk[2] or "Blank",
            "Exam Duration": nk[3],
            "Day": group_df["Day"].iloc[0],
            "Time": group_df["Time"].iloc[0],
            "Programs": ", ".join(sorted(set(group_df["Program Abbreviation"].astype(str)))),
            "Module Codes": ", ".join(sorted(set(group_df["Module Abbreviation"].astype(str)))),
            "Module Names": " | ".join(raw_names),
            "Students": int(group_df["Students"].sum()),
        })

    out_df = out_full[target_columns].copy()

    # Step 8: Enrich auto_fuzzy_merges for UI clarity
    if auto_fuzzy_merges:
        enriched_auto = []
        for rec in auto_fuzzy_merges:
            sub_match = out_full[
                (out_full["Current Session"] == rec["Session"])
                & (out_full["_cred_key"] == rec["Credit"])
                & (out_full["Exam Duration"] == rec["Exam Duration"])
                & (out_full["_node_key"].apply(lambda nk: nk[0]) == rec["Matched Group"])
            ]
            enriched_auto.append({
                "Session": rec["Session"],
                "Credit": rec["Credit"],
                "Exam Duration": rec["Exam Duration"],
                "Similarity %": rec["Similarity %"],
                "Matched Names": " | ".join(sorted(set(sub_match["Module Description"].astype(str)))),
                "Module Codes": ", ".join(sorted(set(sub_match["Module Abbreviation"].astype(str)))),
                "Programs": ", ".join(sorted(set(sub_match["Program Abbreviation"].astype(str)))),
                "Day Assigned": sub_match["Day"].iloc[0] if not sub_match.empty else "",
            })
        auto_fuzzy_df = pd.DataFrame(enriched_auto).drop_duplicates().reset_index(drop=True)
    else:
        auto_fuzzy_df = pd.DataFrame()

    # Step 9: Build reconciled Included Data & Excluded Data audit tables (ascending duration per day)
    included_mask = raw_source_df["_orig_idx"].isin(orig_idx_to_node.keys())
    included_raw_df = raw_source_df[included_mask].copy()

    sched_dates, sched_times, sched_days, sched_durs, sched_dur_secs = [], [], [], [], []
    for o_idx in included_raw_df["_orig_idx"]:
        nk, dur_sec = orig_idx_to_node[int(o_idx)]
        slot = color_assignment.get(nk, 1)
        sched_dates.append(day_date_map.get(slot, ""))
        sched_times.append(format_time_range(start_time_str, dur_sec))
        sched_days.append(f"Day {slot}")
        sched_durs.append(format_duration(dur_sec))
        sched_dur_secs.append(dur_sec)

    included_raw_df = included_raw_df.drop(columns=["_orig_idx"]).reset_index(drop=True)
    included_raw_df["Scheduled Exam Date"] = sched_dates
    included_raw_df["Scheduled Exam Time"] = sched_times
    included_raw_df["Scheduled Day"] = sched_days
    included_raw_df["Scheduled Exam Duration"] = sched_durs

    raw_c_prog = _find_column(included_raw_df.columns, ["progcode", "programabbreviation"])
    raw_c_mod = _find_column(included_raw_df.columns, ["modulecode", "moduleabbreviation"])
    raw_c_stud = _find_column(included_raw_df.columns, ["studentnumber"])

    included_raw_df["_time_sort"] = included_raw_df["Scheduled Exam Time"].apply(_time_start_sort_key)
    included_raw_df["_dur_sort"] = sched_dur_secs
    sort_cols = ["Scheduled Exam Date", "_time_sort", "_dur_sort"]
    for c_cand in [raw_c_prog, raw_c_mod, raw_c_stud]:
        if c_cand and c_cand in included_raw_df.columns and c_cand not in sort_cols:
            sort_cols.append(c_cand)
    included_raw_df = (
        included_raw_df.sort_values(sort_cols, ascending=True, kind="stable")
        .drop(columns=["_time_sort", "_dur_sort"])
        .reset_index(drop=True)
    )

    if is_reexam:
        excluded_out_df = (
            pre_excluded_df.copy().reset_index(drop=True)
            if pre_excluded_df is not None
            else pd.DataFrame(columns=orig_raw_cols + ["Exclusion Reason"])
        )
    else:
        excluded_out_df = (
            pd.DataFrame(regular_excluded_records, columns=orig_raw_cols + ["Exclusion Reason"])
            if regular_excluded_records
            else pd.DataFrame(columns=orig_raw_cols + ["Exclusion Reason"])
        )

    # Step 10: Build solver & matching diagnostics
    max_papers_per_student = max((len(ns) for ns in student_to_nodes.values()), default=0)
    bottleneck_students = []
    if max_papers_per_student > 0:
        for stud, ns in sorted(student_to_nodes.items()):
            if len(ns) == max_papers_per_student:
                p_abbr, p_name, sch = student_meta.get(stud, ("", "", ""))
                bottleneck_students.append({
                    "Student Number": stud,
                    "School": _get_college_short_name(sch),
                    "Program Code": p_abbr,
                    "Program Name": p_name,
                    "Papers Count": len(ns),
                })

    tmp_d = out_df.copy()
    tmp_d["_day_num"] = tmp_d["Day"].str.extract(r"(\d+)").astype(int)
    daily_rows = []
    for d_num in sorted(tmp_d["_day_num"].unique()):
        sub_d = tmp_d[tmp_d["_day_num"] == d_num]
        mod_codes = {
            clean_id(m).upper() or clean_text(desc).upper()
            for m, desc in zip(sub_d["Module Abbreviation"], sub_d["Module Description"])
        }
        daily_rows.append({
            "Day": f"Day {d_num}",
            "Exam Date": sub_d["Exam Date"].iloc[0],
            "Total Students": int(sub_d["Students"].sum()),
            "Unique Module Codes": len(mod_codes),
            "Exam Rows": int(len(sub_d)),
            "1-Student Rows": int((sub_d["Students"] == 1).sum()),
        })
    daily_summary_df = pd.DataFrame(daily_rows)

    solver_info["max_papers_per_student"] = max_papers_per_student
    solver_info["bottleneck_students"] = bottleneck_students
    solver_info["common_module_groups"] = color_index
    solver_info["common_groups_df"] = pd.DataFrame(common_group_summary)
    solver_info["auto_fuzzy_df"] = auto_fuzzy_df
    solver_info["blocked_fuzzy_df"] = pd.DataFrame(blocked_fuzzy_merges)
    solver_info["manual_mismatches_df"] = pd.DataFrame(manual_mapping_mismatches)
    solver_info["manual_clash_warnings_df"] = pd.DataFrame(manual_clash_warnings)
    solver_info["fuzzy_threshold_pct"] = int(round(fuzzy_threshold * 100))
    solver_info["total_raw_rows"] = int(len(raw_source_df))
    solver_info["included_rows"] = int(len(included_raw_df))
    solver_info["excluded_rows"] = int(len(excluded_out_df))
    solver_info["daily_summary_df"] = daily_summary_df
    solver_info["holiday_hits"] = find_public_holiday_hits(out_df["Exam Date"].tolist())
    solver_info["priority_mode"] = priority_mode

    return out_df, common_module_color_map, solver_info, included_raw_df, excluded_out_df


# ===================== TIMETABLE SHEETS (Combined_TimeTable + COLLEGE-WISE) =====================

def _populate_timetable_worksheet(
    ws,
    df_subset: pd.DataFrame,
    common_module_color_map: dict = None,
    exam_type: str = "",
    exam_start_date: datetime.date = None,
    show_academic_years: bool = True,
    show_student_count: bool = True,
):
    """Populates a Timetable worksheet with uniform widths, wrapped text, auto-sized row
    heights, year-separated counts, exact 4-tuple common-module colors, ascending duration
    rows per day, thick borders between colleges/days, and landscape print setup."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    HEADER_ROWS = 4
    DATE_COL = 1
    TIME_COL = 2
    DATA_COL_START = 3

    thin = Side(style="thin", color="000000")
    thick = Side(style="thick", color="000000")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    font_bold = Font(name=TIMETABLE_FONT_NAME, size=TIMETABLE_FONT_SIZE, bold=True)
    font_normal = Font(name=TIMETABLE_FONT_NAME, size=TIMETABLE_FONT_SIZE, bold=False)
    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")

    if df_subset is None or df_subset.empty:
        ws.sheet_view.showGridLines = False
        return ws

    col_df = df_subset[["School Name", "Current Session", "Program Abbreviation", "Program Name"]].astype(str)
    col_df = col_df.sort_values(["School Name", "Current Session", "Program Abbreviation", "Program Name"])
    col_keys = []
    seen_cols = set()
    for _, r in col_df.iterrows():
        key = (r["School Name"], r["Current Session"], r["Program Abbreviation"], r["Program Name"])
        if key not in seen_cols:
            seen_cols.add(key)
            col_keys.append(key)

    # Sort each day's rows by Start Time ASC, then Exam Duration ASC (shorter papers first)
    row_df = df_subset[["Exam Date", "Time", "Exam Duration"]].copy()
    row_df["_time_sort"] = row_df["Time"].apply(_time_start_sort_key)
    row_df["_dur_sort"] = row_df["Exam Duration"].apply(parse_duration_to_seconds)
    row_df = row_df.sort_values(
        ["Exam Date", "_time_sort", "_dur_sort"],
        ascending=[True, True, True],
    )
    row_keys = []
    seen_rows = set()
    for _, r in row_df.iterrows():
        key = (r["Exam Date"], r["Time"])
        if key not in seen_rows:
            seen_rows.add(key)
            row_keys.append(key)

    # Key cell entries by (mod_desc, session, credit_key, dur_fmt) so same-name different-credit papers stay distinct
    cell_map = {}
    for _, r in df_subset.iterrows():
        session_str = clean_text(r["Current Session"])
        mk = (
            r["Exam Date"], r["Time"],
            str(r["School Name"]), str(r["Current Session"]),
            str(r["Program Abbreviation"]), str(r["Program Name"]),
        )
        mod_desc = clean_text(r["Module Description"])
        if not mod_desc:
            continue
        dur_seconds = parse_duration_to_seconds(r.get("Exam Duration", ""))
        dur_fmt = format_duration(dur_seconds)
        cred_key = normalize_credit_key(r.get("Credit", ""))
        try:
            students_val = int(r.get("Students", 0) or 0)
        except (ValueError, TypeError):
            students_val = 0
        ay_val = clean_text(r.get("Current Academic Year", ""))

        entry_key = (mod_desc, session_str, cred_key, dur_fmt)
        cell_map.setdefault(mk, {})
        if entry_key not in cell_map[mk]:
            cell_map[mk][entry_key] = {
                "desc": mod_desc,
                "dur": dur_seconds,
                "color_key": entry_key,
                "ay_counts": {},
                "total_students": 0,
            }
        cell_map[mk][entry_key]["ay_counts"][ay_val] = (
            cell_map[mk][entry_key]["ay_counts"].get(ay_val, 0) + students_val
        )
        cell_map[mk][entry_key]["total_students"] += students_val

    ws.cell(row=1, column=DATE_COL, value="Exam Date")
    ws.cell(row=1, column=TIME_COL, value="Time")
    ws.merge_cells(start_row=1, start_column=DATE_COL, end_row=HEADER_ROWS, end_column=DATE_COL)
    ws.merge_cells(start_row=1, start_column=TIME_COL, end_row=HEADER_ROWS, end_column=TIME_COL)

    session_suffix_parts = [
        p for p in [exam_type, exam_start_date.strftime("%B %Y") if exam_start_date else ""] if p
    ]
    session_suffix = " - " + " - ".join(session_suffix_parts) if session_suffix_parts else ""

    for idx, (school, session, prog_abbr, prog_name) in enumerate(col_keys):
        col_num = DATA_COL_START + idx
        ws.cell(row=2, column=col_num, value=f"{session}{session_suffix}")
        ws.cell(row=3, column=col_num, value=prog_abbr)
        ws.cell(row=4, column=col_num, value=prog_name)

    college_right_border_cols = {TIME_COL}
    school_merges = []
    session_merges = []

    if col_keys:
        start_idx = 0
        current_school = col_keys[0][0]
        for i in range(1, len(col_keys) + 1):
            if i == len(col_keys) or col_keys[i][0] != current_school:
                start_col = DATA_COL_START + start_idx
                end_col = DATA_COL_START + (i - 1)
                ws.cell(row=1, column=start_col, value=current_school)
                if end_col > start_col:
                    ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
                school_merges.append((start_col, end_col, current_school))
                college_right_border_cols.add(end_col)
                if i < len(col_keys):
                    current_school = col_keys[i][0]
                    start_idx = i

        start_idx = 0
        current_session = (col_keys[0][0], col_keys[0][1])
        for i in range(1, len(col_keys) + 1):
            key_session = (col_keys[i][0], col_keys[i][1]) if i < len(col_keys) else None
            if i == len(col_keys) or key_session != current_session:
                start_col = DATA_COL_START + start_idx
                end_col = DATA_COL_START + (i - 1)
                if end_col > start_col:
                    ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col)
                session_merges.append((start_col, end_col, f"{current_session[1]}{session_suffix}"))
                if i < len(col_keys):
                    current_session = key_session
                    start_idx = i

    date_groups = []
    if row_keys:
        start_idx = 0
        current_date = row_keys[0][0]
        for i in range(1, len(row_keys) + 1):
            if i == len(row_keys) or row_keys[i][0] != current_date:
                date_groups.append((current_date, start_idx, i - 1))
                if i < len(row_keys):
                    current_date = row_keys[i][0]
                    start_idx = i

    date_group_start = {g[1]: g[0] for g in date_groups}
    date_merge_ranges = [
        (HEADER_ROWS + 1 + g[1], HEADER_ROWS + 1 + g[2], g[0]) for g in date_groups
    ]
    day_separator_rows = {HEADER_ROWS + 1 + g[2] for g in date_groups}

    cell_fill_map = {}
    for r_idx, (exam_date, time_val) in enumerate(row_keys):
        row_num = HEADER_ROWS + 1 + r_idx

        if r_idx in date_group_start:
            if isinstance(exam_date, (datetime.date, datetime.datetime)):
                date_text = f"{exam_date.strftime('%A,')}\n{exam_date.strftime('%d.%m.%Y')}"
            else:
                date_text = str(exam_date)
            ws.cell(row=row_num, column=DATE_COL, value=date_text)

        ws.cell(row=row_num, column=TIME_COL, value=format_time_for_timetable(time_val))

        for c_idx, (school, session, prog_abbr, prog_name) in enumerate(col_keys):
            col_num = DATA_COL_START + c_idx
            mods = cell_map.get((exam_date, time_val, school, session, prog_abbr, prog_name), {})

            if mods:
                sorted_mods = sorted(mods.values(), key=lambda info: (info["dur"], info["desc"].upper()))
                blocks = []
                for info in sorted_mods:
                    display_desc = info["desc"].upper()
                    ay_items = sorted(info["ay_counts"].items(), key=lambda kv: kv[0])

                    if show_academic_years and show_student_count:
                        detail_lines = [
                            (f"({ay_k} | {cnt})" if ay_k else f"({cnt})")
                            for ay_k, cnt in ay_items
                        ]
                        block = "\n".join([display_desc] + detail_lines)
                    elif show_academic_years:
                        non_empty_ays = [ay_k for ay_k, _ in ay_items if ay_k]
                        block = (
                            f"{display_desc}\n({', '.join(non_empty_ays)})"
                            if non_empty_ays
                            else display_desc
                        )
                    elif show_student_count:
                        block = f"{display_desc}\n({info['total_students']})"
                    else:
                        block = display_desc

                    blocks.append(block)

                value = " /\n".join(blocks)

                if common_module_color_map:
                    for info in sorted_mods:
                        ck = info["color_key"]
                        if ck in common_module_color_map:
                            cell_fill_map[(row_num, col_num)] = common_module_color_map[ck]
                            break
            else:
                value = "--"

            ws.cell(row=row_num, column=col_num, value=value)

    for start_row, end_row, _ in date_merge_ranges:
        if end_row > start_row:
            ws.merge_cells(start_row=start_row, start_column=DATE_COL, end_row=end_row, end_column=DATE_COL)

    total_rows = HEADER_ROWS + len(row_keys)
    total_cols = DATA_COL_START + len(col_keys) - 1 if col_keys else DATA_COL_START - 1

    ws.column_dimensions[get_column_letter(DATE_COL)].width = TIMETABLE_DATE_COL_WIDTH
    ws.column_dimensions[get_column_letter(TIME_COL)].width = TIMETABLE_TIME_COL_WIDTH
    for col_num in range(DATA_COL_START, total_cols + 1):
        ws.column_dimensions[get_column_letter(col_num)].width = TIMETABLE_PROG_COL_WIDTH

    LINE_HEIGHT = 14.0
    V_PAD = 8.0
    MAX_HEIGHT = 409.0

    r1_lines = max(
        (_estimate_wrapped_lines(text, (ec - sc + 1) * TIMETABLE_PROG_COL_WIDTH, is_bold=True) for sc, ec, text in school_merges),
        default=1,
    )
    ws.row_dimensions[1].height = min(MAX_HEIGHT, max(28.0, r1_lines * LINE_HEIGHT + V_PAD))

    r2_lines = max(
        (_estimate_wrapped_lines(text, (ec - sc + 1) * TIMETABLE_PROG_COL_WIDTH, is_bold=True) for sc, ec, text in session_merges),
        default=1,
    )
    ws.row_dimensions[2].height = min(MAX_HEIGHT, max(26.0, r2_lines * LINE_HEIGHT + V_PAD))

    r3_lines = max(
        (_estimate_wrapped_lines(ws.cell(row=3, column=cn).value, TIMETABLE_PROG_COL_WIDTH, is_bold=True) for cn in range(DATA_COL_START, total_cols + 1)),
        default=1,
    )
    ws.row_dimensions[3].height = min(MAX_HEIGHT, max(24.0, r3_lines * LINE_HEIGHT + V_PAD))

    r4_lines = max(
        (_estimate_wrapped_lines(ws.cell(row=4, column=cn).value, TIMETABLE_PROG_COL_WIDTH, is_bold=True) for cn in range(DATA_COL_START, total_cols + 1)),
        default=1,
    )
    ws.row_dimensions[4].height = min(MAX_HEIGHT, max(34.0, r4_lines * LINE_HEIGHT + V_PAD))

    row_heights = {}
    for row_num in range(HEADER_ROWS + 1, total_rows + 1):
        max_lines = _estimate_wrapped_lines(
            ws.cell(row=row_num, column=TIME_COL).value, TIMETABLE_TIME_COL_WIDTH, is_bold=True
        )
        for col_num in range(DATA_COL_START, total_cols + 1):
            max_lines = max(
                max_lines,
                _estimate_wrapped_lines(ws.cell(row=row_num, column=col_num).value, TIMETABLE_PROG_COL_WIDTH, is_bold=False),
            )
        row_heights[row_num] = min(MAX_HEIGHT, max(32.0, max_lines * LINE_HEIGHT + V_PAD))

    for start_row, end_row, _ in date_merge_ranges:
        d_val = ws.cell(row=start_row, column=DATE_COL).value
        req_h = _estimate_wrapped_lines(d_val, TIMETABLE_DATE_COL_WIDTH, is_bold=True) * LINE_HEIGHT + V_PAD
        span_h = sum(row_heights[rn] for rn in range(start_row, end_row + 1))
        if span_h < req_h:
            row_heights[end_row] = min(MAX_HEIGHT, row_heights[end_row] + (req_h - span_h))

    for row_num, h in row_heights.items():
        ws.row_dimensions[row_num].height = h

    for row_num in range(1, total_rows + 1):
        for col_num in range(1, total_cols + 1):
            left_s = thick if (col_num == 1 or (col_num - 1) in college_right_border_cols) else thin
            right_s = thick if (col_num == total_cols or col_num in college_right_border_cols) else thin
            top_s = thick if (row_num == 1 or row_num == HEADER_ROWS + 1 or (row_num - 1) in day_separator_rows) else thin
            bottom_s = thick if (row_num == HEADER_ROWS or row_num in day_separator_rows or row_num == total_rows) else thin

            cell = ws.cell(row=row_num, column=col_num)
            cell.alignment = center_align
            cell.border = Border(left=left_s, right=right_s, top=top_s, bottom=bottom_s)

            is_header_row = row_num <= HEADER_ROWS
            is_date_time_col = col_num in (DATE_COL, TIME_COL)
            cell.font = font_bold if (is_header_row or is_date_time_col) else font_normal

            if is_header_row:
                cell.fill = header_fill
            elif (row_num, col_num) in cell_fill_map:
                fill_hex = cell_fill_map[(row_num, col_num)]
                cell.fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "C5"

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:4"
    ws.print_title_cols = "A:B"

    return ws


def build_timetable_sheets(
    workbook,
    result_df: pd.DataFrame,
    common_module_color_map: dict = None,
    exam_type: str = "",
    exam_start_date: datetime.date = None,
    show_academic_years: bool = True,
    show_student_count: bool = True,
):
    """Creates 'Combined_TimeTable' plus college-wise 'Timetable (<CODE>)' sheets
    (hiding dates/time slots where a college has no exam)."""
    ws_all = workbook.create_sheet("Combined_TimeTable")
    _populate_timetable_worksheet(
        ws_all, result_df, common_module_color_map,
        exam_type=exam_type, exam_start_date=exam_start_date,
        show_academic_years=show_academic_years,
        show_student_count=show_student_count,
    )

    created = [ws_all]
    if result_df is None or result_df.empty:
        return created

    tmp = result_df.copy()
    tmp["_College Short"] = tmp["School Name"].apply(_get_college_short_name)
    college_codes = sorted(
        tmp["_College Short"].dropna().unique().tolist(),
        key=lambda c: (_COLLEGE_SHEET_ORDER.index(c) if c in _COLLEGE_SHEET_ORDER else len(_COLLEGE_SHEET_ORDER), c),
    )

    for code in college_codes:
        college_df = tmp[tmp["_College Short"] == code].drop(columns=["_College Short"]).copy()
        ws_col = workbook.create_sheet(_safe_sheet_name(f"Timetable ({code})"))
        _populate_timetable_worksheet(
            ws_col, college_df, common_module_color_map,
            exam_type=exam_type, exam_start_date=exam_start_date,
            show_academic_years=show_academic_years,
            show_student_count=show_student_count,
        )
        created.append(ws_col)

    return created


# ===================== ANALYSIS SHEET =====================

def build_analysis_sheet(workbook, result_df: pd.DataFrame):
    """Creates the 'Analysis' sheet with 3-row headers:
        Row 1: School Name (merged across college block)
        Row 2: Session (plus 'All Sessions Total' when a college has 2+ sessions)
        Row 3: 'Modules (Rows)' | 'Total Students'
    Rows per exam date are sorted in ascending duration order (matching Combined_TimeTable).
    Each Modules cell shows '<Unique Module Codes> (<Total Exam Rows>)', plus a bold
    Grand Total summary row at the bottom."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    ws = workbook.create_sheet("Analysis")

    HEADER_ROWS = 3
    DATE_COL = 1
    TIME_COL = 2
    DATA_COL_START = 3

    thin = Side(style="thin", color="000000")
    thick = Side(style="thick", color="000000")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    font_bold = Font(name=TIMETABLE_FONT_NAME, size=TIMETABLE_FONT_SIZE, bold=True)
    font_normal = Font(name=TIMETABLE_FONT_NAME, size=TIMETABLE_FONT_SIZE, bold=False)
    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    total_fill = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")

    if result_df is None or result_df.empty:
        ws.sheet_view.showGridLines = False
        return ws

    def _mod_code_id(r):
        mc = clean_id(r.get("Module Abbreviation", "")).upper()
        return mc if mc else clean_text(r.get("Module Description", "")).upper()

    col_df = result_df[["School Name", "Current Session"]].astype(str).sort_values(["School Name", "Current Session"])
    school_sessions = {}
    school_order = []
    for _, r in col_df.iterrows():
        sch = r["School Name"]
        sess = r["Current Session"]
        if sch not in school_sessions:
            school_sessions[sch] = []
            school_order.append(sch)
        if sess not in school_sessions[sch]:
            school_sessions[sch].append(sess)

    col_groups = []
    for sch in school_order:
        sessions = school_sessions[sch]
        for sess in sessions:
            col_groups.append(("session", sch, sess))
        if len(sessions) > 1:
            col_groups.append(("total", sch, None))

    # Ascending duration per exam date (matches Combined_TimeTable)
    row_df = result_df[["Exam Date", "Time", "Exam Duration"]].copy()
    row_df["_time_sort"] = row_df["Time"].apply(_time_start_sort_key)
    row_df["_dur_sort"] = row_df["Exam Duration"].apply(parse_duration_to_seconds)
    row_df = row_df.sort_values(["Exam Date", "_time_sort", "_dur_sort"], ascending=[True, True, True])
    row_keys = []
    seen_rows = set()
    for _, r in row_df.iterrows():
        key = (r["Exam Date"], r["Time"])
        if key not in seen_rows:
            seen_rows.add(key)
            row_keys.append(key)

    slot_mods, slot_rows, slot_studs = {}, {}, {}
    grand_mods, grand_rows, grand_studs = {}, {}, {}

    for _, r in result_df.iterrows():
        d_val, t_val = r["Exam Date"], r["Time"]
        sch, sess = str(r["School Name"]), str(r["Current Session"])
        mc = _mod_code_id(r)
        try:
            st_val = int(r.get("Students", 0) or 0)
        except (ValueError, TypeError):
            st_val = 0

        k = (d_val, t_val, sch, sess)
        slot_mods.setdefault(k, set()).add(mc)
        slot_rows[k] = slot_rows.get(k, 0) + 1
        slot_studs[k] = slot_studs.get(k, 0) + st_val

        gk_s = ("session", sch, sess)
        grand_mods.setdefault(gk_s, set()).add(mc)
        grand_rows[gk_s] = grand_rows.get(gk_s, 0) + 1
        grand_studs[gk_s] = grand_studs.get(gk_s, 0) + st_val

        if len(school_sessions[sch]) > 1:
            gk_t = ("total", sch, None)
            grand_mods.setdefault(gk_t, set()).add(mc)
            grand_rows[gk_t] = grand_rows.get(gk_t, 0) + 1
            grand_studs[gk_t] = grand_studs.get(gk_t, 0) + st_val

    ws.cell(row=1, column=DATE_COL, value="Exam Date")
    ws.cell(row=1, column=TIME_COL, value="Time")
    ws.merge_cells(start_row=1, start_column=DATE_COL, end_row=HEADER_ROWS, end_column=DATE_COL)
    ws.merge_cells(start_row=1, start_column=TIME_COL, end_row=HEADER_ROWS, end_column=TIME_COL)

    college_right_border_cols = {TIME_COL}
    total_cols_set = set()
    cur_col = DATA_COL_START
    school_spans = {}

    for kind, sch, sess in col_groups:
        c_mod, c_stu = cur_col, cur_col + 1
        ws.cell(row=2, column=c_mod, value=("All Sessions Total" if kind == "total" else sess))
        ws.merge_cells(start_row=2, start_column=c_mod, end_row=2, end_column=c_stu)
        ws.cell(row=3, column=c_mod, value="Modules\n(Rows)")
        ws.cell(row=3, column=c_stu, value="Total\nStudents")
        if kind == "total":
            total_cols_set.update([c_mod, c_stu])
        if sch not in school_spans:
            school_spans[sch] = [c_mod, c_stu]
        else:
            school_spans[sch][1] = c_stu
        cur_col += 2

    for sch, (sc, ec) in school_spans.items():
        ws.cell(row=1, column=sc, value=sch)
        if ec > sc:
            ws.merge_cells(start_row=1, start_column=sc, end_row=1, end_column=ec)
        college_right_border_cols.add(ec)

    date_groups = []
    if row_keys:
        start_idx = 0
        current_date = row_keys[0][0]
        for i in range(1, len(row_keys) + 1):
            if i == len(row_keys) or row_keys[i][0] != current_date:
                date_groups.append((current_date, start_idx, i - 1))
                if i < len(row_keys):
                    current_date = row_keys[i][0]
                    start_idx = i

    date_group_start = {g[1]: g[0] for g in date_groups}
    date_merge_ranges = [
        (HEADER_ROWS + 1 + g[1], HEADER_ROWS + 1 + g[2]) for g in date_groups if g[2] > g[1]
    ]
    day_separator_rows = {HEADER_ROWS + 1 + g[2] for g in date_groups}

    for r_idx, (exam_date, time_val) in enumerate(row_keys):
        row_num = HEADER_ROWS + 1 + r_idx
        if r_idx in date_group_start:
            if isinstance(exam_date, (datetime.date, datetime.datetime)):
                date_text = f"{exam_date.strftime('%A,')}\n{exam_date.strftime('%d.%m.%Y')}"
            else:
                date_text = str(exam_date)
            ws.cell(row=row_num, column=DATE_COL, value=date_text)
        ws.cell(row=row_num, column=TIME_COL, value=format_time_for_timetable(time_val))

        cur_col = DATA_COL_START
        for kind, sch, sess in col_groups:
            if kind == "total":
                m_set, r_cnt, s_cnt = set(), 0, 0
                for s_name in school_sessions[sch]:
                    k = (exam_date, time_val, sch, s_name)
                    m_set.update(slot_mods.get(k, set()))
                    r_cnt += slot_rows.get(k, 0)
                    s_cnt += slot_studs.get(k, 0)
            else:
                k = (exam_date, time_val, sch, sess)
                m_set = slot_mods.get(k, set())
                r_cnt = slot_rows.get(k, 0)
                s_cnt = slot_studs.get(k, 0)

            ws.cell(row=row_num, column=cur_col, value=(f"{len(m_set)} ({r_cnt})" if r_cnt > 0 else "--"))
            ws.cell(row=row_num, column=cur_col + 1, value=(s_cnt if s_cnt > 0 else "--"))
            cur_col += 2

    for start_row, end_row in date_merge_ranges:
        ws.merge_cells(start_row=start_row, start_column=DATE_COL, end_row=end_row, end_column=DATE_COL)

    grand_row_num = HEADER_ROWS + len(row_keys) + 1
    ws.cell(row=grand_row_num, column=DATE_COL, value="Grand Total\n(Unique Codes / Rows / Seats)")
    ws.merge_cells(start_row=grand_row_num, start_column=DATE_COL, end_row=grand_row_num, end_column=TIME_COL)

    cur_col = DATA_COL_START
    for kind, sch, sess in col_groups:
        gk = (kind, sch, sess)
        ws.cell(row=grand_row_num, column=cur_col, value=f"{len(grand_mods.get(gk, set()))} ({grand_rows.get(gk, 0)})")
        ws.cell(row=grand_row_num, column=cur_col + 1, value=grand_studs.get(gk, 0))
        cur_col += 2

    total_rows = grand_row_num
    total_cols = cur_col - 1

    for row_num in range(1, total_rows + 1):
        ws.row_dimensions[row_num].height = 36 if row_num in (3, grand_row_num) else 30

    for row_num in range(1, total_rows + 1):
        is_header_row = row_num <= HEADER_ROWS
        is_grand_row = row_num == grand_row_num
        for col_num in range(1, total_cols + 1):
            left_s = thick if (col_num == 1 or (col_num - 1) in college_right_border_cols) else thin
            right_s = thick if (col_num == total_cols or col_num in college_right_border_cols) else thin
            top_s = thick if (
                row_num == 1 or row_num == HEADER_ROWS + 1 or (row_num - 1) in day_separator_rows or is_grand_row
            ) else thin
            bottom_s = thick if (
                row_num == HEADER_ROWS or row_num in day_separator_rows or row_num == total_rows
            ) else thin

            cell = ws.cell(row=row_num, column=col_num)
            cell.alignment = center_align
            cell.border = Border(left=left_s, right=right_s, top=top_s, bottom=bottom_s)
            is_dt_col = col_num in (DATE_COL, TIME_COL)
            is_tot_col = col_num in total_cols_set
            cell.font = font_bold if (is_header_row or is_dt_col or is_tot_col or is_grand_row) else font_normal
            if is_header_row:
                cell.fill = header_fill
            elif is_grand_row or is_tot_col:
                cell.fill = total_fill

    ws.column_dimensions[get_column_letter(DATE_COL)].width = 18
    ws.column_dimensions[get_column_letter(TIME_COL)].width = 25
    for col_num in range(DATA_COL_START, total_cols + 1):
        ws.column_dimensions[get_column_letter(col_num)].width = 15

    for sch, (sc, ec) in school_spans.items():
        needed = len(sch) + 6
        cur_w = sum(ws.column_dimensions[get_column_letter(c)].width for c in range(sc, ec + 1))
        if cur_w < needed:
            add_each = math.ceil((needed - cur_w) / (ec - sc + 1))
            for c in range(sc, ec + 1):
                ws.column_dimensions[get_column_letter(c)].width += add_each

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "C4"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    return ws


# ===================== OSM TT FORMAT SHEETS (PER COLLEGE) =====================

def build_osm_tt_format_sheet(workbook, result_df: pd.DataFrame):
    """Adds one 'OSM TT (<CODE>)' worksheet per college — one row per Academic Year
    (matching the main sheet row-for-row), sorted by Exam Date -> Exam Time ->
    Duration (ASC, shorter first) -> Prog. Code -> Module code -> Acad. Year."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    if result_df is None or result_df.empty:
        return []

    osm_columns = [
        ("College", "School Name"),
        ("Date of Exam", "Exam Date"),
        ("Exam Time", "Time"),
        ("Prog. Code", "Program Abbreviation"),
        ("Prog. Name", "Program Name"),
        ("Acad. Session", "Current Session"),
        ("Acad. Year", "Current Academic Year"),
        ("Module code", "Module Abbreviation"),
        ("Module name", "Module Description"),
        ("Student Count", "Students"),
    ]
    center_cols = {"Date of Exam", "Exam Time", "Prog. Code", "Acad. Session", "Acad. Year", "Student Count"}
    num_cols = len(osm_columns)

    header_font = Font(bold=True)
    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")

    thin = Side(style="thin", color="000000")
    thick = Side(style="thick", color="000000")
    normal_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    date_change_border = Border(left=thin, right=thin, top=thick, bottom=thin)

    df = result_df.copy()
    df["_College Short"] = df["School Name"].apply(_get_college_short_name)
    df["_time_sort"] = df["Time"].apply(_time_start_sort_key)
    df["_dur_sort"] = df["Exam Duration"].apply(parse_duration_to_seconds)

    college_codes = sorted(
        df["_College Short"].dropna().unique().tolist(),
        key=lambda c: (_COLLEGE_SHEET_ORDER.index(c) if c in _COLLEGE_SHEET_ORDER else len(_COLLEGE_SHEET_ORDER), c),
    )

    created_sheets = []
    for college_code in college_codes:
        college_df = (
            df[df["_College Short"] == college_code]
            .sort_values(
                ["Exam Date", "_time_sort", "_dur_sort", "Program Abbreviation", "Module Abbreviation", "Current Academic Year"],
                ascending=[True, True, True, True, True, True],
                kind="stable",
            )
            .reset_index(drop=True)
        )

        ws = workbook.create_sheet(_safe_sheet_name(f"OSM TT ({college_code})"))

        for col_num, (header_name, _) in enumerate(osm_columns, start=1):
            cell = ws.cell(row=1, column=col_num, value=header_name)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = normal_border

        prev_date = None
        row_idx = 2
        for _, r in college_df.iterrows():
            current_date = r["Exam Date"]
            date_changed = prev_date is not None and current_date != prev_date
            prev_date = current_date

            for col_num, (header_name, source_col) in enumerate(osm_columns, start=1):
                value = college_code if header_name == "College" else _format_cell_value_for_excel(r[source_col])
                cell = ws.cell(row=row_idx, column=col_num, value=value)
                if source_col == "Exam Date" and value:
                    cell.number_format = "DD-MM-YYYY"
                cell.alignment = center_align if header_name in center_cols else left_align
                cell.border = date_change_border if date_changed else normal_border

            row_idx += 1

        ws.freeze_panes = "A2"
        _auto_fit_flat_sheet(ws, row_idx - 1, num_cols, max_width=52, min_width=14)
        ws.sheet_view.showGridLines = False
        created_sheets.append(ws)

    return created_sheets


# ===================== AUDIT SHEETS (INCLUDED DATA & EXCLUDED DATA) =====================

def build_audit_sheet(
    workbook,
    sheet_name: str,
    df_audit: pd.DataFrame,
    highlight_cols: set = None,
    highlight_hex: str = "D9EAD3",
    date_cols: set = None,
    empty_message: str = "No records.",
):
    """Writes a clean, formatted audit sheet ('Included Data', 'Excluded Data', or 'Incomplete Data')."""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    ws = workbook.create_sheet(_safe_sheet_name(sheet_name))
    highlight_cols = highlight_cols or set()
    date_cols = date_cols or set()

    header_font = Font(bold=True)
    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    hi_fill = PatternFill(start_color=highlight_hex, end_color=highlight_hex, fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    cols = list(df_audit.columns) if df_audit is not None else []
    if not cols:
        ws.cell(row=1, column=1, value=empty_message)
        ws.sheet_view.showGridLines = False
        return ws

    for c_idx, col_name in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=c_idx, value=str(col_name))
        cell.font = header_font
        cell.fill = hi_fill if col_name in highlight_cols else header_fill
        cell.alignment = center_align
        cell.border = border

    if df_audit.empty:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(cols))
        c_msg = ws.cell(row=2, column=1, value=empty_message)
        c_msg.alignment = center_align
        for c_idx in range(1, len(cols) + 1):
            ws.cell(row=2, column=c_idx).border = border
        ws.freeze_panes = "A2"
        _auto_fit_flat_sheet(ws, 2, len(cols), max_width=45, min_width=14)
        ws.sheet_view.showGridLines = False
        return ws

    center_keywords = ("date", "time", "day", "duration", "year", "count", "credit")
    for r_offset, (_, row) in enumerate(df_audit.iterrows(), start=2):
        for c_idx, col_name in enumerate(cols, start=1):
            val = _format_cell_value_for_excel(row[col_name])
            cell = ws.cell(row=r_offset, column=c_idx, value=val)
            cell.border = border
            if col_name in date_cols and isinstance(val, (datetime.date, datetime.datetime)):
                cell.number_format = "DD-MM-YYYY"
                cell.alignment = center_align
            elif any(kw in str(col_name).lower() for kw in center_keywords):
                cell.alignment = center_align
            else:
                cell.alignment = left_align

    ws.freeze_panes = "A2"
    _auto_fit_flat_sheet(ws, len(df_audit) + 1, len(cols), max_width=45, min_width=12)
    ws.sheet_view.showGridLines = False
    return ws


def export_timetable_workbook_bytes(
    result_df: pd.DataFrame,
    is_reexam: bool,
    common_module_color_map: dict,
    exam_type: str,
    exam_start_date: datetime.date,
    show_academic_years: bool,
    show_student_count: bool,
    included_df: pd.DataFrame,
    excluded_df: pd.DataFrame,
    incomplete_df: pd.DataFrame = None,
) -> bytes:
    """Builds the entire multi-sheet formatted Excel workbook and returns its bytes."""
    output_bytes = io.BytesIO()
    with pd.ExcelWriter(output_bytes, engine="openpyxl") as writer:
        sheet_name = "Re-Examination" if is_reexam else "Regular Examination"
        result_df.to_excel(writer, index=False, sheet_name=sheet_name)

        workbook = writer.book
        worksheet = writer.sheets[sheet_name]

        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

        header_font = Font(bold=True)
        header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
        thin = Side(style="thin", color="000000")
        normal_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        center_align = Alignment(horizontal="center", vertical="center")
        left_align = Alignment(horizontal="left", vertical="center")

        main_center_cols = {
            "Program Abbreviation", "Current Session", "Current Academic Year",
            "Credit", "Students", "Exam Duration", "Exam Date", "Time", "Day",
        }

        for col_num in range(1, len(result_df.columns) + 1):
            cell = worksheet.cell(row=1, column=col_num)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = normal_border

        date_col_idx = result_df.columns.get_loc("Exam Date") + 1
        desc_col_idx = result_df.columns.get_loc("Module Description") + 1
        sem_col_idx = result_df.columns.get_loc("Current Session") + 1
        cred_col_idx = result_df.columns.get_loc("Credit") + 1
        dur_col_idx = result_df.columns.get_loc("Exam Duration") + 1

        for row_num in range(2, len(result_df) + 2):
            for col_num, col_name in enumerate(result_df.columns, start=1):
                cell = worksheet.cell(row=row_num, column=col_num)
                cell.border = normal_border
                cell.alignment = center_align if col_name in main_center_cols else left_align
            date_cell = worksheet.cell(row=row_num, column=date_col_idx)
            if date_cell.value:
                date_cell.number_format = "DD-MM-YYYY"

            if common_module_color_map:
                desc_cell = worksheet.cell(row=row_num, column=desc_col_idx)
                color_key = (
                    clean_text(desc_cell.value),
                    clean_text(worksheet.cell(row=row_num, column=sem_col_idx).value),
                    normalize_credit_key(worksheet.cell(row=row_num, column=cred_col_idx).value),
                    format_duration(parse_duration_to_seconds(worksheet.cell(row=row_num, column=dur_col_idx).value)),
                )
                if color_key in common_module_color_map:
                    fill_hex = common_module_color_map[color_key]
                    desc_cell.fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")

        worksheet.freeze_panes = "A2"
        _auto_fit_flat_sheet(worksheet, len(result_df) + 1, len(result_df.columns), max_width=48, min_width=12)
        worksheet.sheet_view.showGridLines = False

        build_timetable_sheets(
            workbook, result_df, common_module_color_map,
            exam_type=exam_type, exam_start_date=exam_start_date,
            show_academic_years=show_academic_years,
            show_student_count=show_student_count,
        )

        build_analysis_sheet(workbook, result_df)
        build_osm_tt_format_sheet(workbook, result_df)

        build_audit_sheet(
            workbook,
            sheet_name="Included Data",
            df_audit=included_df,
            highlight_cols={
                "Scheduled Exam Date",
                "Scheduled Exam Time",
                "Scheduled Day",
                "Scheduled Exam Duration",
            },
            highlight_hex="D9EAD3",
            date_cols={"Scheduled Exam Date"},
            empty_message="No rows were included.",
        )

        build_audit_sheet(
            workbook,
            sheet_name="Excluded Data",
            df_audit=excluded_df,
            highlight_cols={"Exclusion Reason"},
            highlight_hex="F4CCCC",
            empty_message="No rows were excluded — all uploaded records were included in the timetable.",
        )

        if is_reexam and incomplete_df is not None and not incomplete_df.empty:
            build_audit_sheet(
                workbook,
                sheet_name="Incomplete Data",
                df_audit=incomplete_df,
                highlight_cols={"Incomplete Data"},
                highlight_hex="FFE599",
                empty_message="No incomplete records.",
            )

    return output_bytes.getvalue()


# ===================== STREAMLIT USER INTERFACE =====================

def main():
    try:
        st.set_page_config(page_title="Exam Timetable Generator", layout="wide", page_icon="📅")
    except Exception:
        pass

    st.title("📅 Exam Timetable Generator")
    st.divider()

    with st.container():
        left_col, right_col = st.columns([1, 3])

        with left_col:
            exam_type = st.radio(
                "Select Examination Type:",
                ("Regular Examination", "Re-Examination"),
            )
            is_reexam = (exam_type == "Re-Examination")

            exam_start_date = st.date_input(
                "Exam Start Date:",
                value=datetime.date.today(),
                format="DD/MM/YYYY",
                help="First calendar date on which exams can be scheduled.",
            )

            time_options = generate_time_options()
            default_index = time_options.index("10:00 AM") if "10:00 AM" in time_options else 0
            exam_start_time_str = st.selectbox(
                "Exam Start Time:",
                options=time_options,
                index=default_index,
                help="Common daily start time between 07:00 AM and 03:00 PM (30-minute intervals).",
            )

            priority_mode = st.selectbox(
                "Scheduling Priority Mode:",
                options=PRIORITY_OPTIONS,
                index=0,
                help=(
                    "High Student Count First: packs maximum students & subjects into the earliest days "
                    "(while still using minimum total days). "
                    "Balanced Daily Load: spreads students evenly across all exam days to ease room/invigilation load. "
                    "Longest Duration / Credits First: places longer/higher-credit papers on earlier days."
                ),
                key="priority_mode_select",
            )

            if not is_reexam:
                uploaded_files = st.file_uploader(
                    "Upload All Subjects Students Data files [ZACAD_REPORT] (.xlsx, .xls)",
                    type=["xlsx", "xls"],
                    accept_multiple_files=True,
                    key="regular_uploader",
                )
            else:
                reexam_list_files = st.file_uploader(
                    "Upload Re-exam Applications List Data [ZREEXAM_REPORT] (.xlsx, .xls)",
                    type=["xlsx", "xls"],
                    accept_multiple_files=True,
                    key="reexam_list_uploader",
                )
                acad_report_files = st.file_uploader(
                    "Upload Acad Report of All Colleges and Years [ZACAD_REPORT] (.xlsx, .xls)",
                    type=["xlsx", "xls"],
                    accept_multiple_files=True,
                    key="reexam_acad_uploader",
                )
                uploaded_files = (reexam_list_files or []) + (acad_report_files or [])

        with right_col:
            with st.expander("⚙️ Advanced Scheduling Options (optional)", expanded=True):
                opt_col1, opt_col2 = st.columns(2)

                with opt_col1:
                    st.markdown("**Common Module Matching**")
                    similarity_pct = st.slider(
                        "Treat Module Descriptions as common when similarity is at least:",
                        min_value=50,
                        max_value=100,
                        value=DEFAULT_FUZZY_PCT,
                        step=1,
                        format="%d%%",
                        help=(
                            "Default is 85%. Matches names ONLY among modules with the EXACT SAME "
                            "Semester (Session), Credit, and Exam Duration — ignoring case, spaces, "
                            "special characters, brackets (keeping words inside), and Module Codes. "
                            "Two modules sharing even one student are NEVER merged together."
                        ),
                        key="fuzzy_threshold_pct",
                    )
                    fuzzy_threshold = similarity_pct / 100.0

                with opt_col2:
                    st.markdown("**Additional Non-Working Days**")
                    holiday_text = st.text_area(
                        "Public / institutional holidays (one per line, DD-MM-YYYY):",
                        value="",
                        height=110,
                        help=(
                            "Sundays are always skipped automatically. Dates listed here are also skipped "
                            "when assigning exam days (for example: 26-01-2027)."
                        ),
                        key="holiday_exclusion_text",
                    )

                excluded_dates = []
                invalid_holiday_lines = []
                for line in holiday_text.splitlines():
                    line = line.strip()
                    if not line:
                        continue
                    parsed_date = None
                    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y"):
                        try:
                            parsed_date = datetime.datetime.strptime(line, fmt).date()
                            break
                        except ValueError:
                            continue
                    if parsed_date:
                        excluded_dates.append(parsed_date)
                    else:
                        invalid_holiday_lines.append(line)

                if invalid_holiday_lines:
                    st.warning(
                        "Could not parse the following holiday date(s) — they will be ignored. "
                        f"Please use DD-MM-YYYY format: {', '.join(invalid_holiday_lines)}"
                    )

                st.markdown("**Timetable Sheet Display Options**")
                tt_opt_col1, tt_opt_col2 = st.columns(2)
                with tt_opt_col1:
                    show_academic_years = st.checkbox(
                        "Show Academic Years",
                        value=True,
                        help="Show each module's Academic Year(s) in Timetable sheet cells.",
                        key="show_academic_years_chk",
                    )
                with tt_opt_col2:
                    show_student_count = st.checkbox(
                        "Show Student Count",
                        value=True,
                        help=(
                            "Show student counts in Timetable sheet cells. When both checkboxes are ticked, "
                            "each Academic Year is shown on its own line, e.g. (2025 | 2) and (2026 | 10)."
                        ),
                        key="show_student_count_chk",
                    )

                # --- Persistent Manual Common Module Mapping (Firebase Cloud Firestore / SQLite) ---
                st.markdown("**Manual Common Module Mapping**")
                saved_meta = load_saved_common_mappings()

                if "cmm_editor_version" not in st.session_state:
                    st.session_state["cmm_editor_version"] = 0
                if "cmm_base_df" not in st.session_state:
                    st.session_state["cmm_base_df"] = _mappings_list_to_editor_df(saved_meta["mappings"])

                status_bits = [f"Storage: **{saved_meta['backend_name']}**"]
                status_bits.append(f"**{len(saved_meta['mappings'])}** saved mapping(s)")
                if saved_meta.get("updated_at"):
                    who = saved_meta.get("updated_by_name") or saved_meta.get("updated_by") or "Unknown"
                    when = (
                        _suite_format_ist_full(saved_meta["updated_at"])
                        if _suite_format_ist_full is not None
                        else saved_meta["updated_at"]
                    )
                    status_bits.append(f"Last saved by {who} on {when}")

                st.caption(
                    "Map common modules with different names (e.g. 'GST-I' and 'Indirect Tax-I') to the same "
                    "Common Group Name. Matching ignores case, spaces, special characters, and brackets, and "
                    "strictly enforces exact Semester, Credit, and Exam Duration.  \n"
                    + " · ".join(status_bits)
                )

                flash = st.session_state.pop("cmm_flash_msg", None)
                if flash:
                    f_ok, f_text = flash
                    if f_ok:
                        st.success(f_text)
                    else:
                        st.error(f_text)

                editor_key = f"common_module_mapping_editor_v{st.session_state['cmm_editor_version']}"
                mapping_df = st.data_editor(
                    st.session_state["cmm_base_df"],
                    num_rows="dynamic",
                    use_container_width=True,
                    column_config={
                        "Module Description (as in file)": st.column_config.TextColumn(
                            "Module Description (as in file)",
                            help="Module name (case, spaces, special characters, and brackets are ignored during matching).",
                            width="large",
                        ),
                        "Common Group Name": st.column_config.TextColumn(
                            "Common Group Name",
                            help="Shared group label — paired ONLY when Semester, Credit & Exam Duration are exact matches.",
                            width="medium",
                        ),
                    },
                    key=editor_key,
                )

                current_records, manual_module_map = _editor_df_to_records_and_map(mapping_df)

                btn_col1, btn_col2, btn_col3 = st.columns([1.4, 1.4, 2.2])
                with btn_col1:
                    if st.button(
                        "💾 Save Mappings to Database",
                        key="save_cmm_db_btn",
                        disabled=not saved_meta.get("available", False),
                        use_container_width=True,
                        help="Save the current table to Firebase (shared across all ExamAutomationSuite users).",
                    ):
                        u_email, u_name = _get_logged_in_user_identity()
                        ok, msg, saved_recs = save_common_module_mappings(
                            current_records, updated_by=u_email, updated_by_name=u_name
                        )
                        st.session_state["cmm_base_df"] = _mappings_list_to_editor_df(saved_recs)
                        st.session_state["cmm_editor_version"] += 1
                        st.session_state["cmm_flash_msg"] = (ok, msg)
                        st.rerun()

                with btn_col2:
                    if st.button(
                        "🔄 Reload Saved Mappings",
                        key="reload_cmm_db_btn",
                        disabled=not saved_meta.get("available", False),
                        use_container_width=True,
                        help="Discard unsaved edits and reload the latest mappings from the database.",
                    ):
                        clear_common_mappings_cache()
                        fresh = load_saved_common_mappings()
                        st.session_state["cmm_base_df"] = _mappings_list_to_editor_df(fresh["mappings"])
                        st.session_state["cmm_editor_version"] += 1
                        st.session_state["cmm_flash_msg"] = (
                            True,
                            f"Reloaded {len(fresh['mappings'])} saved mapping(s) from {fresh['backend_name']}.",
                        )
                        st.rerun()

                with btn_col3:
                    if current_records != saved_meta["mappings"]:
                        st.info("Unsaved edits in table — applied to this run; click Save to keep permanently.")

    st.divider()

    if uploaded_files:
        try:
            incomplete_df = None
            pre_excluded_df = None
            raw_source_df = None

            if not is_reexam:
                df_list = [pd.read_excel(file) for file in uploaded_files]
                raw_reg = pd.concat(df_list, ignore_index=True)
                raw_reg["_orig_idx"] = raw_reg.index
                df_input = raw_reg.copy()
                raw_source_df = raw_reg.copy()
                st.success(f"Successfully loaded {len(uploaded_files)} file(s) with a total of {len(df_input)} rows.")
            else:
                if not reexam_list_files or not acad_report_files:
                    st.warning(
                        "Please upload both the Re-exam Applications List [ZREEXAM_REPORT] and the "
                        "Academic Report [ZACAD_REPORT] to proceed."
                    )
                    df_input = pd.DataFrame()
                else:
                    reexam_raw_df = pd.concat(
                        [pd.read_excel(f) for f in reexam_list_files], ignore_index=True
                    )
                    acad_raw_df = pd.concat(
                        [pd.read_excel(f) for f in acad_report_files], ignore_index=True
                    )

                    merged_df, pre_excluded_df, raw_source_df, merge_error = build_reexam_merged_dataset(
                        reexam_raw_df, acad_raw_df
                    )

                    if merge_error:
                        st.error(f"Could not process the uploaded files: {merge_error}")
                        df_input = pd.DataFrame()
                    elif merged_df.empty:
                        st.warning(
                            "No records matched the required filters (GR Applicable = YES and "
                            "Appraisal Description = Sem Actual in the Re-exam Applications List)."
                        )
                        df_input = pd.DataFrame()
                    else:
                        incomplete_df = (
                            merged_df[merged_df["Incomplete Data"] == "Yes"]
                            .drop(columns=["_orig_idx"], errors="ignore")
                            .reset_index(drop=True)
                        )
                        df_input = (
                            merged_df[merged_df["Incomplete Data"] == "No"]
                            .drop(columns=["Incomplete Data"])
                            .reset_index(drop=True)
                        )

                        summary_msg = (
                            f"Processed {len(reexam_list_files)} Re-exam Applications List file(s) "
                            f"({len(reexam_raw_df)} total rows) and {len(acad_report_files)} Academic Report file(s): "
                            f"**{len(df_input)} included**, **{len(pre_excluded_df)} excluded**"
                        )
                        if not incomplete_df.empty:
                            summary_msg += f" (including {len(incomplete_df)} Incomplete Data)."
                        else:
                            summary_msg += "."
                        st.success(summary_msg)

                        if not incomplete_df.empty:
                            st.warning(
                                f"⚠️ {len(incomplete_df)} record(s) from the Re-exam Applications List could "
                                "not be matched with a corresponding Academic Report record (missing or "
                                "unmatched Prog. Code + Module code + Acad. Session + Acad. Year key). "
                                "These records are listed in both **Incomplete Data** and **Excluded Data** "
                                "in the downloaded Excel workbook."
                            )
                            with st.expander(f"⚠️ View Incomplete Data ({len(incomplete_df)} record(s))"):
                                st.dataframe(incomplete_df, use_container_width=True)

            if not df_input.empty:
                with st.expander("Preview Combined Data"):
                    st.dataframe(df_input.drop(columns=["_orig_idx"], errors="ignore").head(10), use_container_width=True)

                if st.button("🚀 Generate Timetable", type="primary"):
                    with st.spinner("Optimizing minimum exam days and building all Excel sheets..."):
                        result_df, common_module_color_map, solver_info, included_df, excluded_df = (
                            generate_timetable(
                                df=df_input,
                                is_reexam=is_reexam,
                                start_date=exam_start_date,
                                start_time_str=exam_start_time_str,
                                fuzzy_threshold=fuzzy_threshold,
                                manual_module_map=manual_module_map,
                                excluded_dates=excluded_dates,
                                priority_mode=priority_mode,
                                raw_source_df=raw_source_df,
                                pre_excluded_df=pre_excluded_df,
                            )
                        )

                    if result_df is not None and not result_df.empty:
                        st.success(
                            f"Timetable generated in **{solver_info['days_used']} day(s)** "
                            f"({solver_info['engine']} — {solver_info['status']}, "
                            f"{solver_info['solve_seconds']}s)."
                        )

                        holiday_hits = solver_info.get("holiday_hits", [])
                        if holiday_hits:
                            hit_str = ", ".join(f"{d.strftime('%d-%m-%Y')} ({name})" for d, name in holiday_hits)
                            st.warning(
                                f"📅 **Holiday Check:** The schedule falls on: **{hit_str}**. "
                                "If your college is closed on any of these dates, add them under "
                                "*Additional Non-Working Days* (DD-MM-YYYY) and regenerate."
                            )

                        k1, k2, k3, k4 = st.columns(4)
                        k1.metric("Total Exam Days", solver_info["days_used"])
                        k2.metric("Min Possible (Lower Bound)", solver_info["lower_bound"])
                        k3.metric("Common Groups (2+ Prog/Col)", solver_info["common_module_groups"])
                        k4.metric("Included / Excluded Rows", f"{solver_info['included_rows']} / {solver_info['excluded_rows']}")

                        auto_fdf = solver_info.get("auto_fuzzy_df")
                        blocked_fdf = solver_info.get("blocked_fuzzy_df")
                        man_mis_df = solver_info.get("manual_mismatches_df")
                        man_clash_df = solver_info.get("manual_clash_warnings_df")
                        cg_df = solver_info.get("common_groups_df")

                        has_alerts = any(
                            d is not None and not d.empty
                            for d in (auto_fdf, blocked_fdf, man_mis_df, man_clash_df)
                        )
                        with st.expander(
                            f"🔗 Common Module Matching Report ({solver_info['fuzzy_threshold_pct']}% slider · "
                            f"{solver_info['common_module_groups']} common group(s))",
                            expanded=has_alerts,
                        ):
                            if auto_fdf is not None and not auto_fdf.empty:
                                st.markdown(
                                    f"**Auto-matched by similarity ({solver_info['fuzzy_threshold_pct']}%+ within same Session, Credit & Duration):** "
                                    "Please review these pairs quickly — if any two are actually different subjects, raise the slider."
                                )
                                st.dataframe(auto_fdf, use_container_width=True, hide_index=True)

                            if blocked_fdf is not None and not blocked_fdf.empty:
                                st.warning(
                                    "**Blocked fuzzy matches (Shared Student — Clash Prevented):** "
                                    "These subjects have similar names and identical Session, Credit & Duration, "
                                    "but at least one student takes BOTH papers — so they were kept on different days."
                                )
                                st.dataframe(blocked_fdf, use_container_width=True, hide_index=True)

                            if man_mis_df is not None and not man_mis_df.empty:
                                st.warning(
                                    "**Manual Mapping Split (Session / Credit / Duration Mismatch):** "
                                    "These manual entries shared the same Common Group Name but differed in "
                                    "Session, Credit, or Exam Duration, so they were kept separate."
                                )
                                st.dataframe(man_mis_df, use_container_width=True, hide_index=True)

                            if man_clash_df is not None and not man_clash_df.empty:
                                st.error(
                                    "**Manual Mapping Warning (Shared Student):** "
                                    "A manual group merges two different subjects taken by the same student(s). "
                                    "Please remove that manual entry unless intentional."
                                )
                                st.dataframe(man_clash_df, use_container_width=True, hide_index=True)

                            if cg_df is not None and not cg_df.empty:
                                st.markdown("**All Highlighted Common Module Groups (2+ Programs/Colleges):**")
                                st.dataframe(cg_df, use_container_width=True, hide_index=True)

                        with st.expander(
                            f"🔍 Why {solver_info['days_used']} Days? (Bottlenecks & Daily Summary)",
                            expanded=True,
                        ):
                            max_p = solver_info.get("max_papers_per_student", 0)
                            st.markdown(
                                f"The highest number of papers taken by a single student in this dataset is "
                                f"**{max_p}**. With one exam slot per day, no student can sit two papers on the "
                                f"same day — so **{max_p} day(s)** is the hard minimum."
                            )
                            b_studs = solver_info.get("bottleneck_students", [])
                            if b_studs:
                                st.markdown("**Student(s) setting the minimum day count:**")
                                st.dataframe(pd.DataFrame(b_studs), use_container_width=True, hide_index=True)

                            daily_df = solver_info.get("daily_summary_df")
                            if daily_df is not None and not daily_df.empty:
                                st.markdown("**Daily Load Overview:**")
                                disp_daily = daily_df.copy()
                                disp_daily["Exam Date"] = disp_daily["Exam Date"].apply(
                                    lambda d: d.strftime("%a, %d-%m-%Y") if isinstance(d, (datetime.date, datetime.datetime)) else str(d)
                                )
                                st.dataframe(disp_daily, use_container_width=True, hide_index=True)

                        st.subheader(f"Generated Schedule ({exam_type})")
                        st.dataframe(result_df, use_container_width=True)

                        workbook_bytes = export_timetable_workbook_bytes(
                            result_df=result_df,
                            is_reexam=is_reexam,
                            common_module_color_map=common_module_color_map,
                            exam_type=exam_type,
                            exam_start_date=exam_start_date,
                            show_academic_years=show_academic_years,
                            show_student_count=show_student_count,
                            included_df=included_df,
                            excluded_df=excluded_df,
                            incomplete_df=incomplete_df,
                        )

                        curr_date_str = datetime.date.today().strftime("%d-%m-%Y")
                        file_name = (
                            f"Re-examination Timetable {curr_date_str}.xlsx"
                            if is_reexam
                            else f"Regular Examination Timetable {curr_date_str}.xlsx"
                        )

                        st.download_button(
                            label="📥 Download Timetable Excel",
                            data=workbook_bytes,
                            file_name=file_name,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        )

        except Exception as e:
            st.error(f"Error processing files: {e}")

    st.divider()
    render_help_section()


def render_help_section():
    """Renders an easy-to-read collapsible Help Guide explaining every feature and Excel sheet."""
    with st.expander("ℹ️ Tool Description / Help — click to expand", expanded=False):
        st.markdown(
            """
### 1. What This Tool Does
The **Exam Timetable Generator** creates a **clash-free exam timetable** in the **smallest possible number of days** so that **no student ever has two exams on the same day**. It automatically detects common subjects (shared across 2+ programs or colleges) using **exact Semester, Credit, and Exam Duration**, schedules them on the same date and time, and exports a print-ready Excel workbook.

---
### 2. Which Files to Upload
* **Regular Examination** — Upload one or more **[ZACAD_REPORT]** Excel files (`All Subjects Students Data`, `.xlsx` or `.xls`). Each row represents one student in one subject.
  * Required columns: `Module Description`, `Student Number`, `Program Name`, `School Name`, `Current Academic Year`, `Current Session`, `Exam Duration`.
  * Optional columns used when present: `Program Abbreviation`, `Module Abbreviation`, `Credit`, `Student NA` (only `WRIT` rows are scheduled).
* **Re-Examination** — Upload **both** file sets together (multiple files allowed in each box):
  1. **Re-exam Applications List [ZREEXAM_REPORT]** — Student applications containing `Prog. Code`, `Prog. Name`, `Module code`, `Module name`, `Student number`, `Roll number`, `Student name`, `Acad. Year`, `Acad. Session`, `GR Applicable`, `Appraisal Description`.
  2. **Academic Report [ZACAD_REPORT]** — Reference report for college names, credits, exam mode, and duration (`School Name`, `Program Abbreviation`, `Current Academic Year`, `Current Session`, `Module Abbreviation`, `Credit`, `Is GR Applicable?`, `Exam Mode`, `Exam Duration`).

---
### 3. When Are Two Modules Treated as "Common"?
Two or more modules are grouped onto the **same Day and exact same Time** (and highlighted in the **same pastel color**) **ONLY** when **ALL** of these are true:
1. **Current Session (Semester)** is an exact match.
2. **Credit** is an exact match (treating `4` and `4.0` as equal; blank credits never auto-merge across programs).
3. **Exam Duration** is an exact match (treating `02:00` and `02:00:00` as equal).
4. **Subject Name matches** — ignoring **case** (UPPER / lower / Sentence), **all spaces** (including hidden copy-paste spaces), **all special characters**, **brackets** `( ) [ ] { }` (words inside brackets are kept, e.g. *"Taxation (Direct)"* matches *"Taxation Direct"*), `&` vs `AND`, trailing `I` / `II` / `III`, and **Module Abbreviation/Code**.
   * **Similarity slider (default: 85%):** Automatically pairs minor spelling variations (such as *"Business Law"* and *"Business Laws"*) strictly inside the same Session + Credit + Duration group. Review the **Common Module Matching Report** on-screen after generating; adjust the slider up or down anytime.
5. **No shared student:** If even **one student** is enrolled in both subjects, the tool **automatically blocks** the fuzzy merge so that student never has two papers at the same time.
6. **2+ programs or colleges (for highlighting):** A subject is highlighted as **Common** in Excel only when it spans **two or more different programs or colleges** (different codes inside the same single program remain uncolored).

---
### 4. Saved Manual Common Module Mapping (Firebase Database)
When two common papers have completely different names (for example, **`GST-I`** and **`Indirect Tax-I`**), map both to the exact same **Common Group Name** in the 2-column table under *Advanced Scheduling Options*:
* **Shared persistence:** Click **💾 Save Mappings to Database** to store the table in ExamAutomationSuite's **Firebase Cloud Firestore** database (or local SQLite when running offline). Saved mappings load automatically for every logged-in ExamAutomationSuite user on future runs.
* **Reload anytime:** Click **🔄 Reload Saved Mappings** to discard unsaved edits and pull the latest saved table.
* **Smart matching + safety checks:** Lookup ignores case, spaces, special characters, and brackets (so saving `GST-I` also catches `GST - I` or `GST(I)`), and the scheduler **still enforces exact Semester, Credit, and Exam Duration** before grouping any manual entries together. Mismatches or shared-student conflicts are highlighted in the **Common Module Matching Report**.

---
### 5. Step-by-Step Options Explained Simply
* **Examination Type:** Switch between **Regular Examination** and **Re-Examination**.
* **Exam Start Date:** First date exams can begin. Sundays are automatically skipped.
* **Exam Start Time:** Daily start time (07:00 AM to 03:00 PM in 30-minute steps). Each paper's end time is calculated automatically by adding its duration.
* **Scheduling Priority Mode** *(always targets minimum total days first)*:
  * **High Student Count First *(default)*:** Places subjects with the most students (and more papers) in the earliest days (Day 1, Day 2, Day 3…), pushing small 1–2 student backlog papers later.
  * **Balanced Daily Load:** Spreads students evenly across all exam days to ease seating and invigilation pressure.
  * **Longest Duration / Credits First:** Places longer and higher-credit papers earlier.
* **Additional Non-Working Days:** Enter public or college holidays (`DD-MM-YYYY`, one per line). The tool also flags fixed holidays (`26 Jan`, `1 May`, `15 Aug`, `2 Oct`, `25 Dec`) if they fall inside your schedule.
* **Timetable Sheet Display Options:** When both **Show Academic Years** and **Show Student Count** are ticked, each module displays one line per Academic Year and count (for example, `(2025 | 2)` and `(2026 | 10)`).

---
### 6. Included vs. Excluded Rows
Every uploaded row is accounted for (**Included Rows + Excluded Rows = Total Uploaded Rows**):
* **Regular Examination:** Keeps `WRIT` rows (when `Student NA` exists) with non-blank Module Description & Student Number; logs everything else in **Excluded Data** with the exact reason.
* **Re-Examination:** Keeps rows where `GR Applicable = YES`, `Appraisal Description = Sem Actual`, **and** a matching `WRIT` / `GR = Y` entry exists in `ZACAD_REPORT`. Everything else (including unmatched *Incomplete Data*) is recorded in **Excluded Data** with the exact reason.

---
### 7. Sheets in the Downloaded Excel Workbook
All schedule, timetable, summary, and OSM sheets arrange each exam date's rows in **ascending exam duration order** — shorter papers first, followed by longer papers (for example: `11:30 am to 12:30 pm`, `11:30 am to 01:30 pm`, `11:30 am to 02:00 pm`).
* **`Regular Examination` / `Re-Examination`** — Flat schedule **split by Academic Year**. Only true common modules (exact Session + Credit + Duration, 2+ programs/colleges) are highlighted using 36 distinct pastel colors.
* **`Combined_TimeTable`** — Combined print-ready grid for all colleges with uniform column widths, wrapped text, auto-sized row heights, ascending duration rows per day, and thick borders separating colleges and exam days.
* **`Timetable (NMC)`, `Timetable (MBC)`, `Timetable (UPG)`** — Separate college-wise printable timetables using identical column sizing and ascending duration order, automatically hiding dates/slots where that college has no exam.
* **`Analysis`** — College- and session-wise summary (ordered identically to `Combined_TimeTable`) showing **`Modules (Rows)`** (unique module codes with total exam rows in brackets) and **`Total Students`**. Automatically adds **All Sessions Total** if a college has 2+ semesters, plus a bold **Grand Total** row at the bottom.
* **`OSM TT (NMC)`, `OSM TT (MBC)`, `OSM TT (UPG)`** — Upload-ready OSM sheets split by Academic Year, sorted by **Date → Time → Duration (shortest first) → Program Code → Module Code → Academic Year**.
* **`Included Data`** — All included raw rows plus four green-headed columns: **`Scheduled Exam Date`**, **`Scheduled Exam Time`**, **`Scheduled Day`**, and **`Scheduled Exam Duration`**.
* **`Excluded Data`** — All left-out raw rows plus a red-headed **`Exclusion Reason`** column.
* **`Incomplete Data`** *(Re-Examination only, when applicable)* — Unmatched `ZREEXAM_REPORT` rows needing verification in `ZACAD_REPORT`.

---
### 8. Quick Tips
* **Common-module colors in crowded cells:** If two different common modules share the exact same program cell (same date/time/program), Excel can display only one background color. All common modules remain properly colored on the main sheet.
            """
        )


if __name__ == "__main__":
    main()
