"""
================================================================================
GRADESHEET TO GAZETTE VERIFIER - SVKM EXAM AUTOMATION SUITE
================================================================================
Verifies Result Gazette PDFs (and optional Revaluation Gazette PDFs) against
<<<<<<< HEAD
issued Student Grade Sheet PDFs across BOTH legacy CBCS (9-column / consolidated
Sem VI) AND new NEP 2020 / NCrF (10-column with Category) SVKM SAP SmartForms
PDF layouts.

Key Capabilities:
  1. Suite-First + NEP Augmentation PDF Extraction (100% Backward-Compatible):
       - Deduplicates SAP SmartForms double-drawn glyphs (e.g. APAAR ID) via
         `page.dedupe_chars(tolerance=1.5)` prior to parsing.
       - Automatically detects legacy 9-column CBCS vs. 10-column NEP Grade
         Sheets, delegating legacy cards to `Modules.Grade_Sheet_to_Excel`
         (when available) while augmenting missing fields (straddling multi-line
         Programme titles, spaced percentages, APAAR ID, Result Declared Date)
         and preserving multi-table Semester History / CGPA blocks.
       - Combines `Modules.Result_Gazette_to_Excel` (when available) with a
         built-in borderless pipe-delimited SVKM Gazette parser (supporting 1–5
         digit SNo, punctuated course codes like `UBCOMFSI.1`, 10+ subjects,
         optional `PR` practical rows, multi-line Page 2 course schemes, footer
         consolidated CGPA lines below `[Remark:...]`, and dynamic grading scale
         extraction), always selecting the more complete extraction.
       - Pre-flight page classifier flags scanned/image-only pages in the UI
         and `Parse_Warnings` Excel sheet.
  2. Revaluation Gazette Overlay with Full Audit Provenance:
       - Distinguishes `Reval Gazette (Updated)` vs. `Reval Gazette (No Change)`.
       - Properly clears stale Percentage / Credits / SGPA / Grade when Reval
         transitions a student to `Unsuccessful`, logging every delta in
         `Reval_Changes_Log`.
  3. Exact 1-to-1 Alignment & Strict Verification:
       - Aligns `Result_Gazette_Data` and `Grade_Sheet_Data` 1-to-1 by student
         (`SAP No` / `PRN No` / `Roll No`) and `Subject Code`.
       - Cross-checks Result Declaration Date, strict NCrF Level (including
         one-sided omissions), female `/` prefix (configurable), Unicode
         homoglyphs, and every mark/grade/credit/SGPA/CGPA field.
       - Highlights mismatches on BOTH sheets with Solid Red fill (#FF0000) and
         Bold Yellow font (#FFFF00) plus hover comments.
  4. Non-Destructive Mathematical & Grading-Scale Invariant Audit:
       - Verifies `CA <= CA Max`, `ESE <= ESE Max`, `CA + ESE == Total`,
         `Sum(Totals) == Grand Total`, `Percentage`, `GP * C == CG`, `SGPA`,
         `F`-grade zero-credit/zero-GP rule, and printed `Grade`/`GP` against
         the Gazette's own printed grading scale without overwriting PDF values.
=======
issued Student Grade Sheet PDFs across both CBCS (9-column) and NEP 2020 / NCrF
(10-column with Category) SVKM SAP SmartForms layouts.

Key Capabilities:
  1. Dual-compatibility PDF extraction:
       - Automatically handles SAP SmartForms double-drawn glyphs (APAAR ID)
         via `page.dedupe_chars(tolerance=1.5)`.
       - Dynamically maps 9-column (CBCS) and 10-column (NEP 2020 with Category)
         Grade Sheet tables, plus multi-line straddling Programme titles, spaced
         percentages, and flexible SAP/Roll/PRN spacing.
       - Natively parses borderless pipe-delimited SVKM Result & Reval Gazettes
         (including multi-line Page 2 course schemes, 10+ subject slots, grace
         notations, revaluation markers, and multi-semester history blocks) with
         seamless fallback to `Modules.Result_Gazette_to_Excel` when available.
       - Pre-flight page classifier detects scanned/image-only pages and reports
         them cleanly in the UI and `Parse_Warnings` Excel tab.
  2. Overlays optional Reval Gazette changes onto Result Gazette records while
     preserving pre-reval audit provenance (`Reval_Changes_Log`).
  3. Aligns `Result_Gazette_Data` and `Grade_Sheet_Data` 1-to-1 by student
     (`SAP No` / `PRN No` / `Roll No`) and by `Subject Code`, guaranteeing
     identical row & column layout on both sheets.
  4. Highlights every mismatching cell on BOTH sheets with solid Red fill
     (#FF0000) and bold Yellow font (#FFFF00) plus explanatory hover comments.
  5. Accepts known SVKM layout differences (PwD '~', Unsuccessful '--' aggregate
     marks, grace '+N' vs summed mark, '®' marker, scheme suffix, hyphenated CC
     titles, numeric zero-padding) by default while documenting them via Excel
     comments; enforces strict NCrF Level verification and Unicode confusable
     sanitization.
  6. Runs a non-destructive mathematical invariant audit (`IA + TH == Total`,
     `Sum(Totals) == Grand Total`, `Percentage`, `GP * C == CG`, `SGPA`) on both
     documents without silently overwriting printed PDF values.
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
"""

from __future__ import annotations

import hashlib
import html as html_lib
import io
import os
import re
import sys
import unicodedata
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Ensure project root is importable when executed standalone inside ExamAutomationSuite
_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_ROOT = os.path.abspath(os.path.join(_THIS_DIR, "..", ".."))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

# Optional Suite Module Imports (graceful fallback when running standalone)
try:
    from Modules.Grade_Sheet_to_Excel.grade_sheet_to_excel import (
        SUBJECT_CODE_RE as _SUITE_SUBJECT_CODE_RE,
        clean_val as _suite_clean_val,
        parse_grade_sheet_page as _suite_parse_grade_sheet_page,
    )
except Exception:
    _SUITE_SUBJECT_CODE_RE = None
    _suite_clean_val = None
    _suite_parse_grade_sheet_page = None

try:
    from Modules.Result_Gazette_to_Excel.result_gazette_to_excel import (
        _cell_text as _suite_cell_text,
        _compute_header_groups as _suite_compute_header_groups,
        generate_pastel_palette as _suite_generate_pastel_palette,
        normalize_grade_token as _suite_normalize_grade_token,
        parse_mark_component as _suite_parse_mark_component,
        parse_page_1 as _suite_parse_page_1,
        parse_page_2 as _suite_parse_page_2,
        parse_result_pages as _suite_parse_result_pages,
        sem_rank as _suite_sem_rank,
        to_decimal as _suite_to_decimal,
        verify_and_audit_results as _suite_verify_and_audit_results,
    )
except Exception:
    _suite_cell_text = None
    _suite_compute_header_groups = None
    _suite_generate_pastel_palette = None
    _suite_normalize_grade_token = None
    _suite_parse_mark_component = None
    _suite_parse_page_1 = None
    _suite_parse_page_2 = None
    _suite_parse_result_pages = None
    _suite_sem_rank = None
    _suite_to_decimal = None
    _suite_verify_and_audit_results = None


# ==============================================================================
# SECTION 1: CORE CONSTANTS, UNICODE SANITIZATION & SHARED HELPERS
# ==============================================================================

<<<<<<< HEAD
# Relaxed course-code regex supports both NEP codes (NICPT101) & legacy CBCS codes (UBCOMFSI.1, BBA-101)
_FLEX_COURSE_CODE_RE = re.compile(r"^(?=.*[A-Z])(?=.*\d)[A-Z0-9][A-Z0-9._\-/]{2,15}$")
SUBJECT_CODE_RE = _SUITE_SUBJECT_CODE_RE or _FLEX_COURSE_CODE_RE
=======
SUBJECT_CODE_RE = _SUITE_SUBJECT_CODE_RE or re.compile(r"^[A-Z0-9]{4,12}$")
_COURSE_CODE_STRICT_RE = re.compile(r"^[A-Z]{2,8}[A-Z0-9]{0,4}\d{2,5}[A-Z0-9]?$")
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

_ROMAN_SEM_RE = re.compile(r"\bSemester\s*[-:]?\s*([IVXLCDM]+|\d+)\b", re.IGNORECASE)
_NCRF_LEVEL_RE = re.compile(r"NCrF\s*Level\s*[:\-]?\s*(\d+(?:\.\d+)?)", re.IGNORECASE)
_EXAM_MONTH_YEAR_RE = re.compile(
    r"\b(January|February|March|April|May|June|July|August|September|October|November|December)\s*,?\s*(\d{4})\b",
    re.IGNORECASE,
)

# Cyrillic/Greek homoglyphs & typographic punctuation -> clean ASCII equivalents
_CONFUSABLE_TRANS = str.maketrans(
    {
        "\u0410": "A", "\u0412": "B", "\u0421": "C", "\u0415": "E",
        "\u041d": "H", "\u041a": "K", "\u041c": "M", "\u041e": "O",
        "\u0420": "P", "\u0422": "T", "\u0425": "X",
        "\u0430": "a", "\u0435": "e", "\u043e": "o", "\u0440": "p",
        "\u0441": "c", "\u0443": "y", "\u0445": "x",
        "\u0391": "A", "\u0392": "B", "\u0395": "E", "\u0396": "Z",
        "\u0397": "H", "\u0399": "I", "\u039a": "K", "\u039c": "M",
        "\u039d": "N", "\u039f": "O", "\u03a1": "P", "\u03a4": "T",
        "\u03a5": "Y", "\u03a7": "X",
        "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
        "\u2013": "-", "\u2014": "-", "\u00a0": " ",
    }
)

_ROMAN_ORDER = {
    "I": 1, "II": 2, "III": 3, "IV": 4, "V": 5, "VI": 6,
    "VII": 7, "VIII": 8, "IX": 9, "X": 10, "XI": 11, "XII": 12,
}

_TEXT_ID_COLS = {
    "SAP No", "Roll No", "PRN No", "Uni PRN", "APAAR ID", "ABC ID",
}

<<<<<<< HEAD
_DATE_FORMATS = (
    "%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d",
    "%d %B %Y", "%d %b %Y", "%d %B, %Y", "%d %b, %Y",
    "%B %d, %Y", "%b %d, %Y", "%d.%m.%y", "%d/%m/%y", "%d-%m-%y",
)

=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

def _sanitize_unicode(text: str) -> str:
    if not text:
        return ""
    return unicodedata.normalize("NFKC", text).translate(_CONFUSABLE_TRANS)


def _norm_ws(val: Any) -> str:
    """Sanitize homoglyphs, collapse internal whitespace, and strip ends."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    s = _sanitize_unicode(str(val))
    return re.sub(r"\s+", " ", s).strip()


def clean_val(val: Any) -> str:
    """Clean cell string preserving grade/mark readability."""
    if _suite_clean_val is not None:
        return _norm_ws(_suite_clean_val(val))
    s = _norm_ws(val)
    return re.sub(r"[\$~#]+", "", s).strip()


def _cell_text(val: Any) -> str:
    if _suite_cell_text is not None:
        return _suite_cell_text(val)
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    return str(val).strip()


def sem_rank(tok: Any) -> int:
    if _suite_sem_rank is not None:
        return _suite_sem_rank(tok)
    s = str(tok or "").strip().upper()
    if s in _ROMAN_ORDER:
        return _ROMAN_ORDER[s]
    if s.isdigit():
        return int(s)
    return 99


def to_decimal(val: Any) -> Decimal | None:
    if _suite_to_decimal is not None:
        res = _suite_to_decimal(val)
        if res is not None:
            return res
    s = _norm_ws(val).replace("%", "").replace(",", "")
    if not s or s in ("--", "-", "- -", "AB", "NV", "NA", "N/A"):
        return None
<<<<<<< HEAD
    if not re.fullmatch(r"[-+]?\d+(?:\.\d+)?", s):
=======
    m = re.fullmatch(r"[-+]?\d+(?:\.\d+)?", s)
    if not m:
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


<<<<<<< HEAD
def _norm_date_iso(val: Any) -> str:
    """Parse common SVKM date strings (`19.11.2026`, `19 November, 2026`) to `YYYY-MM-DD`."""
    s = _norm_ws(val)
    if not s:
        return ""
    s_clean = re.sub(r"\s*,\s*", ", ", s)
    s_clean = re.sub(r"(\d+)(?:st|nd|rd|th)\b", r"\1", s_clean, flags=re.IGNORECASE)
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(s_clean, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    # Also try stripping comma completely
    s_nocomma = s_clean.replace(",", "")
    for fmt in ("%d %B %Y", "%d %b %Y"):
        try:
            return datetime.strptime(s_nocomma, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return ""


=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
def parse_mark_component(val: Any) -> dict[str, Any]:
    """
    Parse a mark string (e.g. '36', '14 +10', '20$', '45#', 'AB', 'NV', '--')
    into structured numeric & marker attributes.
    """
    s = _norm_ws(val)
    if s == "- -":
        s = "--"
    if not s or s in ("--", "-", "nan", "NaN", "None"):
        return {
            "raw": s,
            "numeric_marks": None,
            "base_marks": None,
            "grace_marks": Decimal("0"),
            "is_empty": True,
            "is_absent": False,
            "is_nv": False,
            "has_grace": False,
        }

    up = s.upper()
    if re.fullmatch(r"AB[\$#®~*]*", up):
        return {
            "raw": s,
            "numeric_marks": None,
            "base_marks": None,
            "grace_marks": Decimal("0"),
            "is_empty": False,
            "is_absent": True,
            "is_nv": False,
            "has_grace": False,
        }
    if re.fullmatch(r"NV[\$#®~*]*", up):
        return {
            "raw": s,
            "numeric_marks": None,
            "base_marks": None,
            "grace_marks": Decimal("0"),
            "is_empty": False,
            "is_absent": False,
            "is_nv": True,
            "has_grace": False,
        }

    cleaned = re.sub(r"[\$#®~*%]+", "", s).strip()
    m_grace = re.fullmatch(r"(\d+(?:\.\d+)?)\s*\+\s*(\d+(?:\.\d+)?)", cleaned)
    if m_grace:
        base_d = Decimal(m_grace.group(1))
        grace_d = Decimal(m_grace.group(2))
        return {
            "raw": s,
            "numeric_marks": base_d + grace_d,
            "base_marks": base_d,
            "grace_marks": grace_d,
            "is_empty": False,
            "is_absent": False,
            "is_nv": False,
            "has_grace": True,
        }

    dec = to_decimal(cleaned)
    return {
        "raw": s,
        "numeric_marks": dec,
        "base_marks": dec,
        "grace_marks": Decimal("0"),
        "is_empty": False,
        "is_absent": False,
        "is_nv": False,
        "has_grace": False,
    }


def normalize_grade_token(val: Any) -> tuple[str, set[str]]:
    """Return (base_grade_upper, set_of_special_markers)."""
    s = _norm_ws(val)
    if not s or s in ("--", "-", "- -"):
        return "", set()
    flags = set()
    for sym in ("$", "#", "®", "*", "~"):
        if sym in s:
            flags.add(sym)
    base = re.sub(r"[\$#®~*\s]+", "", s).upper()
    return base, flags


def generate_pastel_palette(count: int) -> list[str]:
    if _suite_generate_pastel_palette is not None:
        return _suite_generate_pastel_palette(count)
    base = [
        "DCE6F1", "E2EFDA", "FCE4D6", "EDEDED", "FFF2CC",
        "E4DFEC", "D9E1F2", "EBF1DE", "FDE9D9", "E6E0EC",
        "D9EAD3", "CFE2F3", "F4CCCC", "D0E0E3", "FFF2CC",
    ]
    return [base[i % len(base)] for i in range(max(count, 0))]


def _compute_header_groups(cols: list[str]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Compute 2-row merged header spans grouping `SubN ...` columns cleanly."""
    if _suite_compute_header_groups is not None:
        try:
            return _suite_compute_header_groups(cols)
        except Exception:
            pass

    spans: list[dict[str, Any]] = []
    flat_items: list[dict[str, Any]] = []
    i = 0
    n = len(cols)
    while i < n:
        c = cols[i]
        m = re.match(r"^(Sub(\d+))\s+(.*)$", c)
        if m:
            sub_prefix = m.group(1)
            sub_num = int(m.group(2))
            start_col = i + 1
            items = []
            while i < n and cols[i].startswith(f"{sub_prefix} "):
                sub_lbl = cols[i][len(sub_prefix) + 1 :]
                it = {"col_idx": i + 1, "col_name": cols[i], "sub_label": sub_lbl}
                items.append(it)
                flat_items.append(it)
                i += 1
            spans.append(
                {
                    "group_type": "subject",
                    "group_key": sub_num,
                    "group_label": f"Subject {sub_num}",
                    "start_col": start_col,
                    "end_col": i,
                    "items": items,
                }
            )
        else:
            it = {"col_idx": i + 1, "col_name": c, "sub_label": c}
            flat_items.append(it)
            spans.append(
                {
                    "group_type": "single",
                    "group_key": c,
                    "group_label": c,
                    "start_col": i + 1,
                    "end_col": i + 1,
                    "items": [it],
                }
            )
            i += 1
    return flat_items, spans


def _is_blank_token(val: Any) -> bool:
    s = _norm_ws(val)
    return s in ("", "--", "-", "- -", "nan", "NaN", "None")


def _norm_student_key(sap: Any, prn: Any = "", roll: Any = "") -> str:
    """Primary canonical student key (SAP No, falling back to PRN or Roll No)."""
    s = re.sub(r"\s+", "", str(sap or "")).strip()
    if s:
        return f"SAP:{s}"
    p = re.sub(r"\s+", "", str(prn or "")).strip().upper()
    if p:
        return f"PRN:{p}"
    r = re.sub(r"\s+", "", str(roll or "")).strip().upper()
    return f"ROLL:{r}" if r else ""


def _strip_name_markers(name: Any) -> tuple[str, bool, bool]:
    """Return (base_uppercase_name, has_female_slash, has_pwd_tilde)."""
    s = _norm_ws(name)
    has_slash = s.startswith("/") or "/" in s
    has_tilde = "~" in s
    base = re.sub(r"\s+", " ", s.replace("/", " ").replace("~", "")).strip().upper()
    return base, has_slash, has_tilde


def _norm_programme(val: Any, strip_scheme_tag: bool = True) -> str:
    s = _norm_ws(val).upper()
    if strip_scheme_tag:
        s = re.sub(r"\s*\((?:CBCS|NEP|AUTONOMOUS)\)\s*$", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"\s*&\s*", " & ", s)
    return re.sub(r"\s+", " ", s).strip()


def _parse_semester_and_ncrf(val: Any) -> tuple[str, str]:
    """Return (normalized_semester_token, normalized_ncrf_level_or_empty)."""
    s = _norm_ws(val)
    m_sem = _ROMAN_SEM_RE.search(s)
    sem_tok = f"SEMESTER {m_sem.group(1).upper()}" if m_sem else s.upper()
    m_ncrf = _NCRF_LEVEL_RE.search(s)
    ncrf_tok = ""
    if m_ncrf:
        d = to_decimal(m_ncrf.group(1))
        ncrf_tok = f"{d.normalize():f}" if d is not None else m_ncrf.group(1).strip()
    return sem_tok, ncrf_tok


def _norm_exam_session(val: Any) -> str:
    s = _norm_ws(val)
    m = _EXAM_MONTH_YEAR_RE.search(s)
    if m:
        return f"{m.group(1).upper()} {m.group(2)}"
    return s.upper()


def _norm_academic_year(val: Any) -> str:
    return re.sub(r"\s+", "", _norm_ws(val))


def _norm_status(val: Any) -> tuple[str, bool]:
    """Return (normalized_status_upper, has_dollar_marker)."""
    s = _norm_ws(val)
    has_dollar = "$" in s
    clean = re.sub(r"[\$\s]+", " ", s).replace("$", "").strip().upper()
    return clean, has_dollar


def _norm_title_alnum(val: Any) -> str:
    """Alphanumeric-only uppercase title for detecting hyphen/punctuation-only diffs."""
    return re.sub(r"[^A-Z0-9]+", " ", _norm_ws(val).upper()).strip()


def _parse_numeric_or_special(val: Any) -> dict[str, Any]:
    """Parse marks / percentage / credits / SGPA preserving special markers ($, #, ®, +)."""
    s = _norm_ws(val)
    if s == "- -":
        s = "--"
    info = parse_mark_component(s)
    dec_val = info["numeric_marks"]
    if dec_val is None and not info["is_empty"] and not info["is_absent"] and not info["is_nv"]:
        dec_val = to_decimal(s.replace("%", ""))
    return {
        "raw": s,
        "is_blank": info["is_empty"],
        "is_absent": info["is_absent"],
        "is_nv": info["is_nv"],
        "decimal": dec_val,
        "has_carry": "$" in s,
        "has_hash": "#" in s,
        "has_reval": "®" in s,
        "has_grace": info["has_grace"] or ("+" in s),
    }


def _classify_pdf_page(page: Any) -> dict[str, Any]:
    """Pre-flight inspect a PDF page to detect born-digital vs scanned image-only pages."""
    char_count = len(page.chars or [])
    page_area = float(page.width or 1) * float(page.height or 1)
    max_img_cov = 0.0
    for im in (page.images or []):
        w = float(im.get("width") or 0)
        h = float(im.get("height") or 0)
        cov = (w * h) / page_area if page_area > 0 else 0.0
        if cov > max_img_cov:
            max_img_cov = cov
<<<<<<< HEAD

    is_scanned_no_text = char_count < 30 and max_img_cov >= 0.60
    return {
        "char_count": char_count,
        "max_img_cov": round(max_img_cov, 3),
        "is_scanned_no_text": is_scanned_no_text,
    }


def _is_valid_course_code(tok: str) -> bool:
    s = _norm_ws(tok).upper()
    if not s or len(s) < 3 or len(s) > 16:
        return False
    # Reject pure numbers, percentages, fractions, or obvious non-code words
    if "/" in s and re.fullmatch(r"\d+/\d+", s):
        return False
    if s in ("IA", "TH", "PR", "TOTAL", "CG", "GP", "MRK", "G.T.", "SNO.", "SAP", "PRN"):
        return False
    return bool(_FLEX_COURSE_CODE_RE.match(s) or SUBJECT_CODE_RE.match(s))


# ==============================================================================
# SECTION 2: SUITE-FIRST + NEP-AUGMENTED PDF PARSERS (GAZETTE & GRADE SHEET)
# ==============================================================================


def _parse_gazette_grading_scale(text: str) -> list[dict[str, Any]]:
    """
    Dynamically parse the grading scale printed in the Gazette footer, e.g.:
      'O >=90 10 A+ 80-89.99 9 A 70-79.99 8 B+ 60-69.99 7 B 55-59.99 6 C 50-54.99 5 P 40-49.99 4 F <=39.99 0'
    Returns a list of bands: [{'grade': 'O', 'low': Decimal('90'), 'high': Decimal('100'), 'gp': Decimal('10')}, ...]
    """
    txt = _sanitize_unicode(text or "")
    bands: list[dict[str, Any]] = []
    # Match patterns like: O >=90 10  |  A+ 80-89.99 9  |  F <=39.99 0  |  F <40 0
    pattern = re.compile(
        r"\b([A-Z][+\-]?)\s+"
        r"(?:(>=\s*\d+(?:\.\d+)?)|(<=\s*\d+(?:\.\d+)?)|(<\s*\d+(?:\.\d+)?)|(\d+(?:\.\d+)?\s*-\s*\d+(?:\.\d+)?))\s+"
        r"(\d+(?:\.\d+)?)\b"
    )
    seen_grades: set[str] = set()
    for m in pattern.finditer(txt):
        grade = m.group(1).strip().upper()
        if grade in seen_grades:
            continue
        gp = to_decimal(m.group(6))
        if gp is None:
            continue
        if m.group(2):  # >=90
            low = to_decimal(m.group(2).replace(">=", ""))
            high = Decimal("100.00")
            strict_upper = False
        elif m.group(3):  # <=39.99
            low = Decimal("0.00")
            high = to_decimal(m.group(3).replace("<=", ""))
            strict_upper = False
        elif m.group(4):  # <40
            low = Decimal("0.00")
            high = to_decimal(m.group(4).replace("<", ""))
            strict_upper = True
        elif m.group(5):  # 80-89.99
            parts = m.group(5).split("-")
            low = to_decimal(parts[0])
            high = to_decimal(parts[1])
            strict_upper = False
        else:
            continue
        if low is None or high is None:
            continue
        seen_grades.add(grade)
        bands.append(
            {
                "grade": grade,
                "low": low,
                "high": high,
                "strict_upper": strict_upper,
                "gp": gp,
            }
        )
    return bands


def _extract_gazette_declared_date(text: str) -> str:
    """Extract Gazette Result Declaration Date (`Date: 19.11.2026`), ignoring `Execution Date:`."""
    txt = _sanitize_unicode(text or "")
    for ln in txt.splitlines():
        s = _norm_ws(ln)
        # Match leading Date: (not preceded by "Execution ")
        m = re.search(
            r"(?<!Execution\s)\bDate\s*:\s*([0-9]{1,2}[./-][0-9]{1,2}[./-][0-9]{2,4}|[0-9]{1,2}\s+[A-Za-z]+,?\s+[0-9]{4})",
            s,
            re.IGNORECASE,
        )
        if m:
            return _norm_ws(m.group(1))
    return ""


def _parse_gazette_page1_builtin(p1_text: str) -> tuple[pd.DataFrame, str]:
    """Parse Cover Page (Page 1) metadata from SVKM Result/Reval Gazette."""
    lines = [_norm_ws(ln) for ln in (p1_text or "").splitlines() if _norm_ws(ln)]
    full_txt = "\n".join(lines)
    up_full = full_txt.upper()

    if "REVALUATION" in up_full:
        exam_type = "Revaluation"
    elif "RE-EXAM" in up_full or "ATKT" in up_full or "SUPPLEMENTARY" in up_full:
        exam_type = "Re-Exam / ATKT"
    else:
        exam_type = "Regular"

    college = ""
    for ln in lines[:4]:
        if any(k in ln.upper() for k in ("COLLEGE", "INSTITUTE", "SCHOOL", "VIDYALAYA")):
            college = ln
            break

    sem_line = ""
    sem_idx = -1
    for i, ln in enumerate(lines):
        if _ROMAN_SEM_RE.search(ln):
            sem_line = ln
            sem_idx = i
            break

    prog_parts = []
    if sem_idx > 0:
        for j in range(sem_idx - 1, -1, -1):
            lj = lines[j]
            up_j = lj.upper()
            if any(
                k in up_j
                for k in (
                    "NAAC", "AFFILIATED", "KELAVANI", "MANDAL", "COLLEGE",
                    "CGPA", "GRADE", "RE-ACCREDITED", "REACCREDITED",
                )
            ):
                break
            prog_parts.append(lj)
        prog_parts.reverse()
    programme = _norm_ws(" ".join(prog_parts))

    semester = ""
    acad_year = ""
    if sem_line:
        m_ay = re.search(r"A\.?\s*Y\.?\s*[:\-]?\s*(\d{4}\s*-\s*\d{4})", sem_line, re.IGNORECASE)
        if m_ay:
            acad_year = _norm_academic_year(m_ay.group(1))
            semester = _norm_ws(sem_line[: m_ay.start()].rstrip(", "))
        else:
            semester = sem_line

    if not acad_year:
        m_ay2 = re.search(r"A\.?\s*Y\.?\s*[:\-]?\s*(\d{4}\s*-\s*\d{4})", full_txt, re.IGNORECASE)
        if m_ay2:
            acad_year = _norm_academic_year(m_ay2.group(1))

    exam_session = ""
    m_ex = _EXAM_MONTH_YEAR_RE.search(full_txt)
    if m_ex:
        exam_session = f"{m_ex.group(1)} {m_ex.group(2)}"

    rows = [
        {"Property": "College", "Value": college},
        {"Property": "Programme", "Value": programme},
        {"Property": "Semester", "Value": semester},
        {"Property": "Academic Year", "Value": acad_year},
        {"Property": "Examination Session", "Value": exam_session},
        {"Property": "Examination Type", "Value": exam_type},
    ]
    return pd.DataFrame(rows), exam_type


def _parse_gazette_page2_builtin(page: Any) -> tuple[pd.DataFrame, dict[str, str]]:
    """
    Parse Page 2 (`COURSE DETAILS`) from borderless SAP text layouts, including
    multi-line wrapped Course Titles, punctuated course codes, and Page 2 metadata.
    """
    txt = _sanitize_unicode(page.extract_text() or "")
    lines = [_norm_ws(ln) for ln in txt.splitlines() if _norm_ws(ln)]
    meta_hints: dict[str, str] = {}

    m_prog = re.search(
        r"Module\s+Credits\s*&\s*Maximum\s+Marks\s+for\s+(.+)$",
        txt,
        re.IGNORECASE | re.MULTILINE,
    )
    if m_prog:
        meta_hints["Programme"] = _norm_ws(m_prog.group(1))

    for ln in lines:
        if _ROMAN_SEM_RE.search(ln):
            m_ay = re.search(r"A\.?\s*Y\.?\s*[:\-]?\s*(\d{4}\s*-\s*\d{4})", ln, re.IGNORECASE)
            if m_ay:
                meta_hints["Academic Year"] = _norm_academic_year(m_ay.group(1))
                meta_hints["Semester"] = _norm_ws(ln[: m_ay.start()].rstrip(", "))
            else:
                meta_hints["Semester"] = ln.rstrip(", ")
            break

    m_ex = _EXAM_MONTH_YEAR_RE.search(txt)
    if m_ex:
        meta_hints["Examination Session"] = f"{m_ex.group(1)} {m_ex.group(2)}"

    course_row_re = re.compile(
        r"^([A-Z0-9][A-Z0-9._\-/]{2,15})\s+(.+?)\s+"
        r"(\d+(?:\.\d+)?)\s+(\d+|--|-)\s+(\d+|--|-)\s+(\d+|--|-)$"
    )
    courses: list[dict[str, str]] = []
    in_course_section = False
    for ln in lines:
        up = ln.upper()
        if "COURSE CODE" in up and ("COURSE TITLE" in up or "COURSE NAME" in up):
            in_course_section = True
            continue
        if not in_course_section:
            m_probe = course_row_re.match(ln)
            if m_probe and _is_valid_course_code(m_probe.group(1)):
                in_course_section = True
            else:
                continue

        if any(k in up for k in ("CONTROLLER OF EXAMINATIONS", "PRINCIPAL", "PAGE:")):
            break

        m_row = course_row_re.match(ln)
        if m_row and _is_valid_course_code(m_row.group(1)):
            courses.append(
                {
                    "Course Code": m_row.group(1).strip(),
                    "Course Title": _norm_ws(m_row.group(2)),
                    "Credits": m_row.group(3).strip(),
                    "Internal Max Marks": m_row.group(4).strip(),
                    "Sem End Max Marks": m_row.group(5).strip(),
                    "Total Max Marks": m_row.group(6).strip(),
                }
            )
        elif courses and not re.search(r"\d{2,}\s+\d{2,}$", ln):
            courses[-1]["Course Title"] = _norm_ws(courses[-1]["Course Title"] + " " + ln)

    return pd.DataFrame(courses), meta_hints


def _parse_gazette_result_header_meta(page_text: str) -> dict[str, str]:
    """Extract authoritative Programme / Semester / A.Y. / Session from Result Page headers."""
    meta: dict[str, str] = {}
    txt = _sanitize_unicode(page_text or "")
    lines = [_norm_ws(ln) for ln in txt.splitlines() if _norm_ws(ln)]
    joined_hdr = " ".join(lines[:8])

    m_cons = re.search(
        r"Consolidated\s+Result\s+of\s+(.+?)\s+(Semester\s+(?:[IVXLCDM]+|\d+)(?:\s*\([^)]*\))?)\s*,?\s*"
        r"A\.?\s*Y\.?\s*(\d{4}\s*-\s*\d{4})\s*,?\s*(?:Regular|Revaluation|Re-?Exam|ATKT|Supplementary)?\s*"
        r"examination\s+held\s+in\s+([A-Za-z]+\s*,?\s*\d{4})",
        joined_hdr,
        re.IGNORECASE,
    )
    if m_cons:
        meta["Programme"] = _norm_ws(m_cons.group(1))
        meta["Semester"] = _norm_ws(m_cons.group(2))
        meta["Academic Year"] = _norm_academic_year(m_cons.group(3))
        meta["Examination Session"] = _norm_ws(m_cons.group(4).replace(" ,", ","))
    return meta


def _split_pipe_cells(line: str, prefix: str = "") -> list[str]:
    """Split a pipe-delimited Gazette data line (`IA ... |`, `TH ... |`, `PR ... |`, `Total ... |`, `CG |`)."""
    body = line
    if prefix:
        body = re.sub(rf"^{re.escape(prefix)}\s*", "", body, count=1, flags=re.IGNORECASE)
    parts = [p.strip() for p in body.split("|")]
    if parts and parts[-1] == "":
        parts.pop()
    return parts


def _parse_gazette_total_cell(cell_text: str) -> tuple[str, str, str, str]:
    """Parse one subject cell from a Gazette `Total` row (e.g. '89 A+ 9 3', '52 C® 5 3', '26 F 0 0')."""
    s = _norm_ws(cell_text)
    if not s:
        return "", "", "", ""
    m = re.match(
        r"^(\d+(?:\.\d+)?(?:\s*\+\s*\d+)?[\$#®~*]*|AB[\$#®~*]*|NV[\$#®~*]*|--)\s+"
        r"([A-Za-z][+\-]?[\$#®~*]*|--)\s+"
        r"(\d+(?:\.\d+)?|--)\s+"
        r"(\d+(?:\.\d+)?|--)$",
        s,
    )
    if m:
        return m.group(1).strip(), m.group(2).strip(), m.group(3).strip(), m.group(4).strip()

    toks = s.split()
    if len(toks) >= 4:
        return " ".join(toks[:-3]), toks[-3], toks[-2], toks[-1]
    if len(toks) == 3:
        return toks[0], toks[1], toks[2], ""
    if len(toks) == 2:
        return toks[0], toks[1], "", ""
    return s, "", "", ""


def _parse_gazette_student_header_line(line: str) -> dict[str, str] | None:
    """Parse Gazette student identity line (supports 1–5 digit SNo, optional PRN & APAAR/ABC ID)."""
    s = _norm_ws(line)
    m = re.match(r"^(\d{1,5})\s+(\d{8,14})\s+([A-Z0-9\-/]{2,15})\s+(.*)$", s)
    if not m:
        return None

    sno, sap_no, roll_no, rest = m.group(1), m.group(2), m.group(3), m.group(4).strip()
    prn_no = ""
    apaar_id = ""

    m_prn = re.match(r"^([A-Z]{2}\d{10,20}|\d{14,20})\s+(.*)$", rest)
    if m_prn:
        prn_no = m_prn.group(1).strip()
        rest = m_prn.group(2).strip()

    m_ap = re.search(r"^(.*?)\s+(\d{12})$", rest)
    if m_ap:
        rest = m_ap.group(1).strip()
        apaar_id = m_ap.group(2).strip()

    name = rest.strip()
    if not name or re.fullmatch(r"[\d\s|/\-]+", name):
        return None
    gender = "Female" if name.startswith("/") else "Male"
    return {
        "SNo": sno,
        "SAP No": sap_no,
        "Roll No": roll_no,
        "PRN No": prn_no,
        "Candidate Full Name": name,
        "Gender": gender,
        "APAAR ID": apaar_id,
    }


def _parse_gazette_pipe_pages(
    pages: list[Any],
    course_title_map: dict[str, str],
    id_label: str = "APAAR ID",
) -> pd.DataFrame:
    """
    Parse borderless pipe-delimited SVKM Result / Reval Gazette pages (Pages 3+).
    Supports 1–5 digit SNo, punctuated course codes, 10+ subjects, optional `PR`
    rows, grace/reval markers, and multi-line consolidated footers below `[Remark:...]`.
    """
    records: list[dict[str, Any]] = []

    for page in pages:
        txt = _sanitize_unicode(page.extract_text() or "")
        if not txt or "SNo." not in txt:
            continue
        page_date = _extract_gazette_declared_date(txt)
        lines = [_norm_ws(ln) for ln in txt.splitlines() if _norm_ws(ln)]
        i = 0
        n_lines = len(lines)

        while i < n_lines:
            hdr = _parse_gazette_student_header_line(lines[i])
            if not hdr:
                i += 1
                continue

            # Collect full student block until separator / legend / footer / next student
            blk_lines = [lines[i]]
            j = i + 1
            while j < n_lines:
                ln_j = lines[j]
                if (
                    ln_j.startswith("---")
                    or re.match(r"^(?:Date:|/ : Female|Grade Marks GP|O\s*>=)", ln_j, re.IGNORECASE)
                ):
                    break
                if _parse_gazette_student_header_line(ln_j) is not None:
                    break
                blk_lines.append(ln_j)
                j += 1

            i = j
            if len(blk_lines) < 5:
                continue

            sub_line = blk_lines[1]
            ia_line = next((b for b in blk_lines[2:] if re.match(r"^IA\b", b, re.IGNORECASE)), "")
            th_line = next((b for b in blk_lines[2:] if re.match(r"^TH\b", b, re.IGNORECASE)), "")
            pr_line = next((b for b in blk_lines[2:] if re.match(r"^PR\b", b, re.IGNORECASE)), "")
            tot_line = next((b for b in blk_lines[2:] if re.match(r"^Total\b", b, re.IGNORECASE)), "")

            cg_line = ""
            tot_pos = blk_lines.index(tot_line) if tot_line in blk_lines else -1
            if tot_pos >= 0 and tot_pos + 1 < len(blk_lines):
                cand_cg = blk_lines[tot_pos + 1]
                if "|" in cand_cg and not cand_cg.startswith("[") and "Remark:" not in cand_cg:
                    cg_line = cand_cg

            # Collect ALL summary/footer lines after CG (or Total) — never truncate below [Remark:...]
            footer_start = (tot_pos + 2) if cg_line else ((tot_pos + 1) if tot_pos >= 0 else 2)
            footer_lines = blk_lines[footer_start:]
            footer_txt = " ".join(footer_lines)

            gt_obt = ""
            gt_max = ""
            pct = ""
            sub_body = sub_line

            m_pct = re.search(r"(\d+(?:\.\d+)?%)\s*$", sub_body)
            if m_pct:
                pct = m_pct.group(1).strip()
                sub_body = sub_body[: m_pct.start()].strip()

            m_gt = re.search(r"(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)\s*$", sub_body)
            if m_gt:
                gt_obt = m_gt.group(1).strip()
                gt_max = m_gt.group(2).strip()
                sub_body = sub_body[: m_gt.start()].strip()

            sub_codes = [tok for tok in sub_body.split() if _is_valid_course_code(tok)]
            ia_cells = _split_pipe_cells(ia_line, "IA") if ia_line else []
            th_cells = _split_pipe_cells(th_line, "TH") if th_line else []
            pr_cells = _split_pipe_cells(pr_line, "PR") if pr_line else []
            tot_cells = _split_pipe_cells(tot_line, "Total") if tot_line else []
            cg_cells = _split_pipe_cells(cg_line, "") if cg_line else []

            rec: dict[str, Any] = {
                "SNo": hdr["SNo"],
                "SAP No": hdr["SAP No"],
                "Roll No": hdr["Roll No"],
                "PRN No": hdr["PRN No"],
                "Candidate Full Name": hdr["Candidate Full Name"],
                "Gender": hdr["Gender"],
                id_label: hdr["APAAR ID"],
                "Result Declared Date": page_date,
            }

            for idx_s, code in enumerate(sub_codes):
                slot = idx_s + 1
                ia_v = ia_cells[idx_s] if idx_s < len(ia_cells) else ""
                th_v = th_cells[idx_s] if idx_s < len(th_cells) else ""
                pr_v = pr_cells[idx_s] if idx_s < len(pr_cells) else ""
                # If a subject uses PR instead of TH, surface PR cleanly into TH/ESE slot when TH is blank
                ese_eff = th_v if (th_v and not _is_blank_token(th_v)) else (pr_v or th_v)
                t_raw = tot_cells[idx_s] if idx_s < len(tot_cells) else ""
                t_mrk, t_grd, t_gp, t_cred = _parse_gazette_total_cell(t_raw)
                cg_v = cg_cells[idx_s] if idx_s < len(cg_cells) else ""

                rec[f"Sub{slot} Code"] = code
                rec[f"Sub{slot} Course Title"] = course_title_map.get(code, "")
                rec[f"Sub{slot} IA Marks"] = ia_v
                rec[f"Sub{slot} TH Marks"] = ese_eff
                if pr_v:
                    rec[f"Sub{slot} PR Marks"] = pr_v
                rec[f"Sub{slot} Total Marks"] = t_mrk
                rec[f"Sub{slot} Grade"] = t_grd
                rec[f"Sub{slot} GP"] = t_gp
                rec[f"Sub{slot} Credits (C)"] = t_cred
                rec[f"Sub{slot} CG"] = cg_v

            rec["Total Marks Obt."] = gt_obt
            rec["Max Total Marks"] = gt_max
            rec["Percentage"] = pct

            for m_sb in re.finditer(
                r"\[Semester\s+([IVXLCDM]+|\d+)\s*:\s*([^\]]+)\]",
                footer_txt,
                re.IGNORECASE,
            ):
                s_tok = m_sb.group(1).upper()
                s_inner = m_sb.group(2)
                m_c = re.search(r"\bC-([^,\]]+)", s_inner)
                m_cg = re.search(r"\bCG-([^,\]]+)", s_inner)
                m_sgpa = re.search(r"\bSGPA-([^,\]]+)", s_inner)
                c_val = m_c.group(1).strip() if m_c else ""
                cg_sum = m_cg.group(1).strip() if m_cg else ""
                sgpa_val = m_sgpa.group(1).strip() if m_sgpa else ""
                if c_val and set(c_val) == {"-"}:
                    c_val = "--"
                if cg_sum and set(cg_sum) == {"-"}:
                    cg_sum = "--"
                if sgpa_val and set(sgpa_val) == {"-"}:
                    sgpa_val = "--"
                rec[f"Sem_{s_tok}_Credits"] = c_val
                rec[f"Sem_{s_tok}_CG"] = cg_sum
                rec[f"Sem_{s_tok}_SGPA"] = sgpa_val

            m_rem = re.search(
                r"\[Remark\s*:\s*([^:\]]+?)(?:\s*:\s*Grade\s*-?\s*([^\]]*))?\]",
                footer_txt,
                re.IGNORECASE,
            )
            if m_rem:
                rec["Result Status"] = _norm_ws(m_rem.group(1))
                grd_tok = _norm_ws(m_rem.group(2) or "")
                if grd_tok.startswith("-"):
                    grd_tok = "--" if set(grd_tok) == {"-"} else grd_tok.lstrip("-")
                rec["Grade"] = grd_tok
            else:
                rec["Result Status"] = ""
                rec["Grade"] = ""

            m_tc = re.search(r"Total\s+Credit[s]?\s*[:\-]\s*([\d.]+|--)", footer_txt, re.IGNORECASE)
            m_cgpa = re.search(r"\bCGPA\s*[:\-]\s*([\d.]+|--)", footer_txt, re.IGNORECASE)
            m_fgrd = re.search(r"Final\s+Grade\s*[:\-]\s*([A-Za-z+\-]+|--)", footer_txt, re.IGNORECASE)
            m_cpct = re.search(r"(?:Cumulative|Overall)\s+Percentage\s*[:\-]\s*([\d.]+%?|--)", footer_txt, re.IGNORECASE)
            if m_tc:
                rec["Total Credit"] = m_tc.group(1).strip()
            if m_cgpa:
                rec["CGPA"] = m_cgpa.group(1).strip()
            if m_fgrd:
                rec["Final Grade"] = m_fgrd.group(1).strip()
            if m_cpct:
                rec["Cumulative Percentage"] = m_cpct.group(1).strip()

            records.append(rec)

    return pd.DataFrame(records)


def _extract_gs_programme_by_geometry(page: Any, text: str) -> str:
    """
    Dynamically extract Grade Sheet `Programme` without hardcoded page margins.
    Works across NM, Mithibai, UPG, DJSCE, CBCS, and NEP SmartForms layouts even
    when `Programme :` vertically straddles a 2-line wrapped programme title.
    """
    try:
        words = page.extract_words(use_text_flow=False) or []
    except Exception:
        words = []

    if words:
        page_w = float(getattr(page, "width", 595.0) or 595.0)
        prog_word = next(
            (
                w for w in words
                if _sanitize_unicode(w.get("text", "")).rstrip(":").lower() == "programme"
                and float(w.get("x0", 0)) < page_w * 0.45
            ),
            None,
        )
        if prog_word is not None:
            prog_y = float(prog_word["top"])
            prog_x0 = float(prog_word["x0"])
            label_x_max = prog_x0 + 115.0

            # Locate the ':' nearest to Programme's vertical line
            colon_candidates = [
                w for w in words
                if _sanitize_unicode(w.get("text", "")).strip() == ":"
                and float(w.get("x0", 0)) > prog_x0
                and float(w.get("x0", 0)) < page_w * 0.55
                and abs(float(w.get("top", 0)) - prog_y) <= 10.0
            ]
            if colon_candidates:
                colon_x = float(min(colon_candidates, key=lambda w: float(w["x0"]))["x1"])
            else:
                colon_x = float(prog_word["x1"]) + 4.0

            # Find nearest left-column label line directly above and directly below Programme
            left_tops = sorted(
                {
                    round(float(w["top"]), 1)
                    for w in words
                    if float(w.get("x0", 0)) <= prog_x0 + 25.0
                    and abs(float(w["top"]) - prog_y) > 8.0
                }
            )
            above_tops = [t for t in left_tops if t < prog_y - 8.0]
            below_tops = [t for t in left_tops if t > prog_y + 8.0]
            y_min = (above_tops[-1] + 5.0) if above_tops else (prog_y - 18.0)
            y_max = (below_tops[0] - 4.0) if below_tops else (prog_y + 20.0)

=======

    is_scanned_no_text = char_count < 30 and max_img_cov >= 0.60
    return {
        "char_count": char_count,
        "max_img_cov": round(max_img_cov, 3),
        "is_scanned_no_text": is_scanned_no_text,
    }


# ==============================================================================
# SECTION 2: ENHANCED NEP + CBCS PDF PARSERS (GAZETTE & GRADE SHEET)
# ==============================================================================


def _parse_gazette_page1_builtin(p1_text: str) -> tuple[pd.DataFrame, str]:
    """Parse Cover Page (Page 1) metadata from SVKM Result/Reval Gazette."""
    lines = [_norm_ws(ln) for ln in (p1_text or "").splitlines() if _norm_ws(ln)]
    full_txt = "\n".join(lines)
    up_full = full_txt.upper()

    if "REVALUATION" in up_full:
        exam_type = "Revaluation"
    elif "RE-EXAM" in up_full or "ATKT" in up_full or "SUPPLEMENTARY" in up_full:
        exam_type = "Re-Exam / ATKT"
    else:
        exam_type = "Regular"

    college = ""
    for ln in lines[:4]:
        if any(k in ln.upper() for k in ("COLLEGE", "INSTITUTE", "SCHOOL", "VIDYALAYA")):
            college = ln
            break

    sem_line = ""
    sem_idx = -1
    for i, ln in enumerate(lines):
        if _ROMAN_SEM_RE.search(ln):
            sem_line = ln
            sem_idx = i
            break

    prog_parts = []
    if sem_idx > 0:
        for j in range(sem_idx - 1, -1, -1):
            lj = lines[j]
            up_j = lj.upper()
            if any(
                k in up_j
                for k in (
                    "NAAC", "AFFILIATED", "KELAVANI", "MANDAL", "COLLEGE",
                    "CGPA", "GRADE", "RE-ACCREDITED", "REACCREDITED",
                )
            ):
                break
            prog_parts.append(lj)
        prog_parts.reverse()
    programme = _norm_ws(" ".join(prog_parts))

    semester = ""
    acad_year = ""
    if sem_line:
        m_ay = re.search(r"A\.?\s*Y\.?\s*[:\-]?\s*(\d{4}\s*-\s*\d{4})", sem_line, re.IGNORECASE)
        if m_ay:
            acad_year = _norm_academic_year(m_ay.group(1))
            semester = _norm_ws(sem_line[: m_ay.start()].rstrip(", "))
        else:
            semester = sem_line

    if not acad_year:
        m_ay2 = re.search(r"A\.?\s*Y\.?\s*[:\-]?\s*(\d{4}\s*-\s*\d{4})", full_txt, re.IGNORECASE)
        if m_ay2:
            acad_year = _norm_academic_year(m_ay2.group(1))

    exam_session = ""
    m_ex = _EXAM_MONTH_YEAR_RE.search(full_txt)
    if m_ex:
        exam_session = f"{m_ex.group(1)} {m_ex.group(2)}"

    rows = [
        {"Property": "College", "Value": college},
        {"Property": "Programme", "Value": programme},
        {"Property": "Semester", "Value": semester},
        {"Property": "Academic Year", "Value": acad_year},
        {"Property": "Examination Session", "Value": exam_session},
        {"Property": "Examination Type", "Value": exam_type},
    ]
    return pd.DataFrame(rows), exam_type


def _parse_gazette_page2_builtin(page: Any) -> tuple[pd.DataFrame, dict[str, str]]:
    """
    Parse Page 2 (`COURSE DETAILS`) from both bordered tables and borderless
    SAP text layouts, including multi-line wrapped Course Titles and full
    Programme/Semester metadata printed on Page 2.
    """
    txt = _sanitize_unicode(page.extract_text() or "")
    lines = [_norm_ws(ln) for ln in txt.splitlines() if _norm_ws(ln)]
    meta_hints: dict[str, str] = {}

    m_prog = re.search(
        r"Module\s+Credits\s*&\s*Maximum\s+Marks\s+for\s+(.+)$",
        txt,
        re.IGNORECASE | re.MULTILINE,
    )
    if m_prog:
        meta_hints["Programme"] = _norm_ws(m_prog.group(1))

    for ln in lines:
        if _ROMAN_SEM_RE.search(ln):
            m_ay = re.search(r"A\.?\s*Y\.?\s*[:\-]?\s*(\d{4}\s*-\s*\d{4})", ln, re.IGNORECASE)
            if m_ay:
                meta_hints["Academic Year"] = _norm_academic_year(m_ay.group(1))
                meta_hints["Semester"] = _norm_ws(ln[: m_ay.start()].rstrip(", "))
            else:
                meta_hints["Semester"] = ln.rstrip(", ")
            break

    m_ex = _EXAM_MONTH_YEAR_RE.search(txt)
    if m_ex:
        meta_hints["Examination Session"] = f"{m_ex.group(1)} {m_ex.group(2)}"

    course_row_re = re.compile(
        r"^([A-Z]{2,8}[A-Z0-9]{0,4}\d{2,5}[A-Z0-9]?)\s+(.+?)\s+"
        r"(\d+(?:\.\d+)?)\s+(\d+|--|-)\s+(\d+|--|-)\s+(\d+|--|-)$"
    )
    courses: list[dict[str, str]] = []
    in_course_section = False
    for ln in lines:
        up = ln.upper()
        if "COURSE CODE" in up and "COURSE TITLE" in up:
            in_course_section = True
            continue
        if not in_course_section:
            if course_row_re.match(ln):
                in_course_section = True
            else:
                continue

        if any(k in up for k in ("CONTROLLER OF EXAMINATIONS", "PRINCIPAL", "PAGE:")):
            break

        m_row = course_row_re.match(ln)
        if m_row:
            courses.append(
                {
                    "Course Code": m_row.group(1).strip(),
                    "Course Title": _norm_ws(m_row.group(2)),
                    "Credits": m_row.group(3).strip(),
                    "Internal Max Marks": m_row.group(4).strip(),
                    "Sem End Max Marks": m_row.group(5).strip(),
                    "Total Max Marks": m_row.group(6).strip(),
                }
            )
        elif courses and not re.search(r"\d{2,}\s+\d{2,}$", ln):
            courses[-1]["Course Title"] = _norm_ws(courses[-1]["Course Title"] + " " + ln)

    df_courses = pd.DataFrame(courses)
    if df_courses.empty and _suite_parse_page_2 is not None:
        try:
            df_courses = _suite_parse_page_2(page)
        except Exception:
            pass
    return df_courses, meta_hints


def _parse_gazette_result_header_meta(page_text: str) -> dict[str, str]:
    """Extract authoritative Programme / Semester / A.Y. / Session from Result Page headers."""
    meta: dict[str, str] = {}
    txt = _sanitize_unicode(page_text or "")
    lines = [_norm_ws(ln) for ln in txt.splitlines() if _norm_ws(ln)]
    joined_hdr = " ".join(lines[:8])

    m_cons = re.search(
        r"Consolidated\s+Result\s+of\s+(.+?)\s+(Semester\s+(?:[IVXLCDM]+|\d+)(?:\s*\([^)]*\))?)\s*,?\s*"
        r"A\.?\s*Y\.?\s*(\d{4}\s*-\s*\d{4})\s*,?\s*(?:Regular|Revaluation|Re-?Exam|ATKT|Supplementary)?\s*"
        r"examination\s+held\s+in\s+([A-Za-z]+\s*,?\s*\d{4})",
        joined_hdr,
        re.IGNORECASE,
    )
    if m_cons:
        meta["Programme"] = _norm_ws(m_cons.group(1))
        meta["Semester"] = _norm_ws(m_cons.group(2))
        meta["Academic Year"] = _norm_academic_year(m_cons.group(3))
        meta["Examination Session"] = _norm_ws(m_cons.group(4).replace(" ,", ","))
    return meta


def _split_pipe_cells(line: str, prefix: str = "") -> list[str]:
    """Split a pipe-delimited Gazette data line (`IA ... |`, `TH ... |`, `Total ... |`, `CG |`)."""
    body = line
    if prefix:
        body = re.sub(rf"^{re.escape(prefix)}\s*", "", body, count=1, flags=re.IGNORECASE)
    parts = [p.strip() for p in body.split("|")]
    if parts and parts[-1] == "":
        parts.pop()
    return parts


def _parse_gazette_total_cell(cell_text: str) -> tuple[str, str, str, str]:
    """
    Parse one subject cell from a Gazette `Total` row, e.g.:
      '89 A+ 9 3'  -> ('89', 'A+', '9', '3')
      '52 C® 5 3'  -> ('52', 'C®', '5', '3')
      '26 F 0 0'   -> ('26', 'F', '0', '0')
    """
    s = _norm_ws(cell_text)
    if not s:
        return "", "", "", ""
    m = re.match(
        r"^(\d+(?:\.\d+)?(?:\s*\+\s*\d+)?[\$#®~*]*|AB[\$#®~*]*|NV[\$#®~*]*|--)\s+"
        r"([A-Za-z][+\-]?[\$#®~*]*|--)\s+"
        r"(\d+(?:\.\d+)?|--)\s+"
        r"(\d+(?:\.\d+)?|--)$",
        s,
    )
    if m:
        return m.group(1).strip(), m.group(2).strip(), m.group(3).strip(), m.group(4).strip()

    toks = s.split()
    if len(toks) >= 4:
        return " ".join(toks[:-3]), toks[-3], toks[-2], toks[-1]
    if len(toks) == 3:
        return toks[0], toks[1], toks[2], ""
    if len(toks) == 2:
        return toks[0], toks[1], "", ""
    return s, "", "", ""


def _parse_gazette_student_header_line(line: str) -> dict[str, str] | None:
    """Parse Gazette student identity line."""
    s = _norm_ws(line)
    m = re.match(r"^(\d{2,4})\s+(\d{8,14})\s+([A-Z0-9]{2,12})\s+(.*)$", s)
    if not m:
        return None

    sno, sap_no, roll_no, rest = m.group(1), m.group(2), m.group(3), m.group(4).strip()
    prn_no = ""
    apaar_id = ""

    m_prn = re.match(r"^([A-Z]{2}\d{10,20}|\d{14,20})\s+(.*)$", rest)
    if m_prn:
        prn_no = m_prn.group(1).strip()
        rest = m_prn.group(2).strip()

    m_ap = re.search(r"^(.*?)\s+(\d{12})$", rest)
    if m_ap:
        rest = m_ap.group(1).strip()
        apaar_id = m_ap.group(2).strip()

    name = rest.strip()
    gender = "Female" if name.startswith("/") else "Male"
    return {
        "SNo": sno,
        "SAP No": sap_no,
        "Roll No": roll_no,
        "PRN No": prn_no,
        "Candidate Full Name": name,
        "Gender": gender,
        "APAAR ID": apaar_id,
    }


def _parse_gazette_pipe_pages(
    pages: list[Any],
    course_title_map: dict[str, str],
    id_label: str = "APAAR ID",
) -> pd.DataFrame:
    """
    Parse borderless pipe-delimited SVKM Result / Reval Gazette pages (Pages 3+).
    Supports arbitrary subject counts (1..15+), grace marks, revaluation markers,
    unsuccessful records, and multi-semester summary brackets.
    """
    records: list[dict[str, Any]] = []

    for page in pages:
        txt = _sanitize_unicode(page.extract_text() or "")
        if not txt or "SNo." not in txt:
            continue
        lines = [_norm_ws(ln) for ln in txt.splitlines() if _norm_ws(ln)]
        i = 0
        n_lines = len(lines)

        while i < n_lines:
            hdr = _parse_gazette_student_header_line(lines[i])
            if not hdr:
                i += 1
                continue

            blk_lines = [lines[i]]
            j = i + 1
            while j < n_lines:
                ln_j = lines[j]
                if ln_j.startswith("---") or ln_j.startswith("Date:") or ln_j.startswith("/ : Female"):
                    break
                if _parse_gazette_student_header_line(ln_j) is not None:
                    break
                blk_lines.append(ln_j)
                if "[Remark:" in ln_j or "Remark:" in ln_j:
                    j += 1
                    break
                j += 1

            i = j
            if len(blk_lines) < 5:
                continue

            sub_line = blk_lines[1]
            ia_line = next((b for b in blk_lines[2:] if re.match(r"^IA\b", b, re.IGNORECASE)), "")
            th_line = next((b for b in blk_lines[2:] if re.match(r"^TH\b", b, re.IGNORECASE)), "")
            tot_line = next((b for b in blk_lines[2:] if re.match(r"^Total\b", b, re.IGNORECASE)), "")

            cg_line = ""
            if tot_line in blk_lines:
                tot_pos = blk_lines.index(tot_line)
                if tot_pos + 1 < len(blk_lines) and "|" in blk_lines[tot_pos + 1] and not blk_lines[tot_pos + 1].startswith("["):
                    cg_line = blk_lines[tot_pos + 1]

            footer_lines = [b for b in blk_lines[2:] if b.startswith("[") or "Remark:" in b]
            footer_txt = " ".join(footer_lines)

            gt_obt = ""
            gt_max = ""
            pct = ""
            sub_body = sub_line

            m_pct = re.search(r"(\d+(?:\.\d+)?%)\s*$", sub_body)
            if m_pct:
                pct = m_pct.group(1).strip()
                sub_body = sub_body[: m_pct.start()].strip()

            m_gt = re.search(r"(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)\s*$", sub_body)
            if m_gt:
                gt_obt = m_gt.group(1).strip()
                gt_max = m_gt.group(2).strip()
                sub_body = sub_body[: m_gt.start()].strip()

            sub_codes = [tok for tok in sub_body.split() if _COURSE_CODE_STRICT_RE.match(tok)]
            ia_cells = _split_pipe_cells(ia_line, "IA") if ia_line else []
            th_cells = _split_pipe_cells(th_line, "TH") if th_line else []
            tot_cells = _split_pipe_cells(tot_line, "Total") if tot_line else []
            cg_cells = _split_pipe_cells(cg_line, "") if cg_line else []

            rec: dict[str, Any] = {
                "SNo": hdr["SNo"],
                "SAP No": hdr["SAP No"],
                "Roll No": hdr["Roll No"],
                "PRN No": hdr["PRN No"],
                "Candidate Full Name": hdr["Candidate Full Name"],
                "Gender": hdr["Gender"],
                id_label: hdr["APAAR ID"],
            }

            for idx_s, code in enumerate(sub_codes):
                slot = idx_s + 1
                ia_v = ia_cells[idx_s] if idx_s < len(ia_cells) else ""
                th_v = th_cells[idx_s] if idx_s < len(th_cells) else ""
                t_raw = tot_cells[idx_s] if idx_s < len(tot_cells) else ""
                t_mrk, t_grd, t_gp, t_cred = _parse_gazette_total_cell(t_raw)
                cg_v = cg_cells[idx_s] if idx_s < len(cg_cells) else ""

                rec[f"Sub{slot} Code"] = code
                rec[f"Sub{slot} Course Title"] = course_title_map.get(code, "")
                rec[f"Sub{slot} IA Marks"] = ia_v
                rec[f"Sub{slot} TH Marks"] = th_v
                rec[f"Sub{slot} Total Marks"] = t_mrk
                rec[f"Sub{slot} Grade"] = t_grd
                rec[f"Sub{slot} GP"] = t_gp
                rec[f"Sub{slot} Credits (C)"] = t_cred
                rec[f"Sub{slot} CG"] = cg_v

            rec["Total Marks Obt."] = gt_obt
            rec["Max Total Marks"] = gt_max
            rec["Percentage"] = pct

            for m_sb in re.finditer(
                r"\[Semester\s+([IVXLCDM]+|\d+)\s*:\s*([^\]]+)\]",
                footer_txt,
                re.IGNORECASE,
            ):
                s_tok = m_sb.group(1).upper()
                s_inner = m_sb.group(2)
                m_c = re.search(r"\bC-([^,\]]+)", s_inner)
                m_cg = re.search(r"\bCG-([^,\]]+)", s_inner)
                m_sgpa = re.search(r"\bSGPA-([^,\]]+)", s_inner)
                c_val = m_c.group(1).strip() if m_c else ""
                cg_sum = m_cg.group(1).strip() if m_cg else ""
                sgpa_val = m_sgpa.group(1).strip() if m_sgpa else ""
                if c_val and set(c_val) == {"-"}:
                    c_val = "--"
                if cg_sum and set(cg_sum) == {"-"}:
                    cg_sum = "--"
                if sgpa_val and set(sgpa_val) == {"-"}:
                    sgpa_val = "--"
                rec[f"Sem_{s_tok}_Credits"] = c_val
                rec[f"Sem_{s_tok}_CG"] = cg_sum
                rec[f"Sem_{s_tok}_SGPA"] = sgpa_val

            m_rem = re.search(
                r"\[Remark\s*:\s*([^:\]]+?)(?:\s*:\s*Grade\s*-?\s*([^\]]*))?\]",
                footer_txt,
                re.IGNORECASE,
            )
            if m_rem:
                rec["Result Status"] = _norm_ws(m_rem.group(1))
                grd_tok = _norm_ws(m_rem.group(2) or "")
                if grd_tok.startswith("-"):
                    grd_tok = "--" if set(grd_tok) == {"-"} else grd_tok.lstrip("-")
                rec["Grade"] = grd_tok
            else:
                rec["Result Status"] = ""
                rec["Grade"] = ""

            m_tc = re.search(r"Total\s+Credit[s]?\s*[:\-]\s*([\d.]+)", footer_txt, re.IGNORECASE)
            m_cgpa = re.search(r"\bCGPA\s*[:\-]\s*([\d.]+|--)", footer_txt, re.IGNORECASE)
            m_fgrd = re.search(r"Final\s+Grade\s*[:\-]\s*([A-Za-z+\-]+|--)", footer_txt, re.IGNORECASE)
            m_cpct = re.search(r"Cumulative\s+Percentage\s*[:\-]\s*([\d.]+%?|--)", footer_txt, re.IGNORECASE)
            if m_tc:
                rec["Total Credit"] = m_tc.group(1).strip()
            if m_cgpa:
                rec["CGPA"] = m_cgpa.group(1).strip()
            if m_fgrd:
                rec["Final Grade"] = m_fgrd.group(1).strip()
            if m_cpct:
                rec["Cumulative Percentage"] = m_cpct.group(1).strip()

            records.append(rec)

    return pd.DataFrame(records)


def _extract_gs_programme_by_geometry(page: Any, text: str) -> str:
    """
    Extract Grade Sheet `Programme` robustly even when the label `Programme :`
    vertically straddles a 2-line wrapped Programme name (standard NEP SmartForm).
    """
    try:
        words = page.extract_words(use_text_flow=False) or []
    except Exception:
        words = []

    if words:
        roll_y = None
        prog_y = None
        year_y = None
        colon_x = 158.0

        for w in words:
            wt = _sanitize_unicode(w.get("text", ""))
            top = float(w.get("top", 0))
            x0 = float(w.get("x0", 0))
            if x0 < 140:
                if wt == "Student" and roll_y is None and top > 85:
                    roll_y = top
                elif wt == "Programme":
                    prog_y = top
                elif wt == "Year" and year_y is None and top > 125:
                    year_y = top
            elif wt == ":" and prog_y is not None and abs(top - prog_y) <= 8:
                colon_x = float(w.get("x1", 158.0))

        if prog_y is not None:
            y_min = (roll_y + 6.0) if roll_y is not None else (prog_y - 16.0)
            y_max = (year_y - 4.0) if year_y is not None else (prog_y + 18.0)
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
            val_words = [
                w
                for w in words
                if float(w.get("x0", 0)) >= colon_x - 2.0
                and y_min <= float(w.get("top", 0)) <= y_max
<<<<<<< HEAD
                and float(w.get("x0", 0)) > label_x_max - 20.0
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
            ]
            val_words.sort(key=lambda w: (round(float(w["top"]) / 4.0), float(w["x0"])))
            stitched = _norm_ws(" ".join(w["text"] for w in val_words))
            if stitched:
                return stitched

    lines = [_norm_ws(ln) for ln in (text or "").splitlines() if _norm_ws(ln)]
    for idx, ln in enumerate(lines):
        if re.match(r"^Programme\s*:", ln, re.IGNORECASE):
            after = re.sub(r"^Programme\s*:\s*", "", ln, flags=re.IGNORECASE).strip()
            parts = []
            if not after and idx > 0 and not re.match(r"^(Student|Name|Uni|Academic|Year)", lines[idx - 1], re.IGNORECASE):
                parts.append(lines[idx - 1])
            if after:
                parts.append(after)
            if idx + 1 < len(lines) and not re.match(r"^(Year|Academic|Uni|Month|APAAR|Course)", lines[idx + 1], re.IGNORECASE):
                parts.append(lines[idx + 1])
            return _norm_ws(" ".join(parts))
    return ""


def _map_gs_table_columns(header_row: list[Any]) -> dict[str, int]:
    """
    Dynamically map Grade Sheet course table header cells to canonical keys.
    Handles both 9-column CBCS and 10-column NEP 2020 (with `Category` column).
    """
    col_map: dict[str, int] = {}
    for idx, cell in enumerate(header_row or []):
        h = _norm_ws(cell).upper()
        if "CODE" in h and "code" not in col_map:
            col_map["code"] = idx
        elif ("COURSE NAME" in h or "COURSE TITLE" in h or "SUBJECT" in h) and "title" not in col_map:
            col_map["title"] = idx
        elif "CATEGORY" in h and "category" not in col_map:
            col_map["category"] = idx
        elif "CREDIT" in h and "credits" not in col_map:
            col_map["credits"] = idx
        elif ("CA" in h or "IA" in h or "INTERNAL" in h) and "MAX" in h and "ca_max" not in col_map:
            col_map["ca_max"] = idx
        elif ("CA" in h or "IA" in h or "INTERNAL" in h) and "MAX" not in h and "ca_marks" not in col_map:
            col_map["ca_marks"] = idx
        elif ("ESE" in h or "TH" in h or "SEM" in h or "EXTERNAL" in h) and "MAX" in h and "ese_max" not in col_map:
            col_map["ese_max"] = idx
        elif ("ESE" in h or "TH" in h or "SEM" in h or "EXTERNAL" in h) and "MAX" not in h and "ese_marks" not in col_map:
            col_map["ese_marks"] = idx
        elif "TOTAL" in h and "total" not in col_map:
            col_map["total"] = idx
        elif "GRADE" in h and "grade" not in col_map:
            col_map["grade"] = idx

    ncols = len(header_row or [])
    if ncols >= 10:
        defaults = {
            "code": 0, "title": 1, "category": 2, "credits": 3,
            "ca_max": 4, "ca_marks": 5, "ese_max": 6, "ese_marks": 7,
            "total": 8, "grade": 9,
<<<<<<< HEAD
        }
    else:
        defaults = {
            "code": 0, "title": 1, "credits": 2,
            "ca_max": 3, "ca_marks": 4, "ese_max": 5, "ese_marks": 6,
            "total": 7, "grade": 8,
        }
    for k, v in defaults.items():
        if k not in col_map and v < ncols:
            col_map[k] = v
    return col_map


def _detect_gs_course_table(tables: list[list[list[Any]]]) -> tuple[list[list[Any]] | None, bool]:
    """Locate the primary course table and return (table, is_nep_10col)."""
    if not tables:
        return None, False
    course_table = None
    for tbl in tables:
        if tbl and tbl[0] and any("CODE" in _norm_ws(c).upper() for c in tbl[0]):
            course_table = tbl
            break
    if course_table is None:
        course_table = tables[0]
    if not course_table or not course_table[0]:
        return course_table, False
    hdr_joined = " ".join(_norm_ws(c).upper() for c in course_table[0])
    is_nep = len(course_table[0]) >= 10 or "CATEGORY" in hdr_joined
    return course_table, is_nep


def _enrich_gs_raw_markers_dynamic(tables: list[list[list[Any]]], profile: dict[str, Any]) -> None:
    """
    Header-driven replacement for the old hardcoded 9-col `_enrich_gs_raw_markers`.
    Recovers exact raw CA / ESE / Total / Grade strings (with '$', '~', '#', '®', '+')
    for BOTH 9-column CBCS and 10-column NEP tables.
    """
    course_table, _ = _detect_gs_course_table(tables)
    if not course_table or len(course_table) < 2:
        return
    cmap = _map_gs_table_columns(course_table[0])
    raw_by_code: dict[str, dict[str, str]] = {}

    for row in course_table[1:]:
        if not row or cmap["code"] >= len(row) or not row[cmap["code"]]:
            continue
        code = _norm_ws(str(row[cmap["code"]]).replace("\n", " "))
        if not _is_valid_course_code(code):
            continue

        def _g(k: str) -> str:
            ci = cmap.get(k)
            return _norm_ws(row[ci]) if (ci is not None and ci < len(row)) else ""

        raw_by_code[code] = {
            "CA Marks Raw": _g("ca_marks"),
            "ESE Marks Raw": _g("ese_marks"),
            "Total Marks Raw": _g("total"),
            "Grade Raw": _g("grade"),
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        }
    else:
        defaults = {
            "code": 0, "title": 1, "credits": 2,
            "ca_max": 3, "ca_marks": 4, "ese_max": 5, "ese_marks": 6,
            "total": 7, "grade": 8,
        }
    for k, v in defaults.items():
        if k not in col_map and v < ncols:
            col_map[k] = v
    return col_map

<<<<<<< HEAD
    for sub in profile.get("Subjects", []):
        raw_info = raw_by_code.get(_norm_ws(sub.get("Subject Code", "")))
        if raw_info:
            for rk, rv in raw_info.items():
                if rv:
                    sub[rk] = rv


def _extract_gs_secondary_history_tables(tables: list[list[list[Any]]], course_table: list[list[Any]] | None) -> dict[str, str]:
    """Extract Sem I–VI Credits/SGPA from secondary tables on consolidated Grade Sheets."""
    hist: dict[str, str] = {}
    for tbl in tables:
        if tbl is course_table or not tbl or len(tbl) < 2:
            continue
        for row in tbl:
            row_txt = " ".join(_norm_ws(c) for c in (row or []) if _norm_ws(c))
            m_sem = _ROMAN_SEM_RE.search(row_txt)
            if not m_sem:
                continue
            s_tok = m_sem.group(1).upper()
            nums = [
                _norm_ws(c) for c in (row or [])
                if re.fullmatch(r"\d+(?:\.\d+)?|--", _norm_ws(c))
            ]
            if len(nums) >= 2:
                hist.setdefault(f"Sem {s_tok} Credits", nums[0])
                hist.setdefault(f"Sem {s_tok} SGPA", nums[-1])
    return hist


def _parse_gradesheet_page_enhanced(dedup_page: Any, page_num: int, filename: str, tables: list[list[list[Any]]] | None = None) -> dict[str, Any]:
    """
    Built-in NEP + CBCS Grade Sheet page extractor.
    Handles doubled SAP SmartForms glyphs, dynamic 9/10-col tables, straddling
    Programme labels, spaced percentages, multi-line footers, Result Declared Date,
    and secondary semester-history tables.
    """
    txt = _sanitize_unicode(dedup_page.extract_text() or "")
    if tables is None:
        tables = dedup_page.extract_tables() or []
=======

def _parse_gradesheet_page_enhanced(page: Any, page_num: int, filename: str) -> dict[str, Any]:
    """
    Extract a complete student profile from a Grade Sheet PDF page.
    Automatically deduplicates double-drawn SAP SmartForms glyphs (e.g. APAAR ID),
    maps 9-column CBCS & 10-column NEP tables dynamically, and collapses spaced
    percentage strings (`8 7 . 6 7` -> `87.67`).
    """
    try:
        dedup_page = page.dedupe_chars(tolerance=1.5)
    except Exception:
        dedup_page = page

    txt = _sanitize_unicode(dedup_page.extract_text() or "")
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

    printed_name = ""
    m_name = re.search(r"Name\s+of\s+the\s+Student\s*:\s*([^\n]+)", txt, re.IGNORECASE)
    if m_name:
        printed_name = _norm_ws(m_name.group(1))
    gender = "Female" if printed_name.startswith("/") else "Male"
    clean_name = printed_name.lstrip("/").strip()

    sap_no = ""
    roll_no = ""
    m_sr = re.search(
<<<<<<< HEAD
        r"Student\s+No\.?\s*/\s*Roll\s+No\.?\s*:\s*(\d{7,15})\s*(?:/\s*)?([A-Z0-9\-/]+)?",
=======
        r"Student\s+No\.?\s*/\s*Roll\s+No\.?\s*:\s*(\d{7,15})\s*(?:/\s*)?([A-Z0-9\-]+)?",
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        txt,
        re.IGNORECASE,
    )
    if m_sr:
        sap_no = _norm_ws(m_sr.group(1))
        roll_no = _norm_ws(m_sr.group(2) or "")

    programme = _extract_gs_programme_by_geometry(dedup_page, txt)

    year_sem = ""
    m_ys = re.search(r"Year\s*&\s*Semester\s*:\s*([^\n]+)", txt, re.IGNORECASE)
    if m_ys:
        year_sem = _norm_ws(m_ys.group(1))

    acad_year = ""
    m_ay = re.search(r"Academic\s+Year\s*:\s*([^\n]+)", txt, re.IGNORECASE)
    if m_ay:
        acad_year = _norm_academic_year(m_ay.group(1))

    uni_prn = ""
    m_prn = re.search(
        r"Uni\.?\s*PRN\s*/\s*Reg\.?\s*No\.?\s*\.?\s*:\s*([A-Z0-9]+)",
        txt,
        re.IGNORECASE,
    )
    if m_prn:
        uni_prn = _norm_ws(m_prn.group(1))

    apaar_id = ""
    m_ap = re.search(r"(?:APAAR|ABC)\s*ID\s*:\s*([A-Z0-9\-]+)", txt, re.IGNORECASE)
    if m_ap:
        apaar_id = re.sub(r"\s+", "", m_ap.group(1)).strip()

    exam_session = ""
    m_ex = re.search(r"Month\s*&\s*Year\s+of\s+Exam\s*:\s*([^\n]+)", txt, re.IGNORECASE)
    if m_ex:
        exam_session = _norm_ws(m_ex.group(1))

<<<<<<< HEAD
    declared_date = ""
    m_dec = re.search(r"RESULT\s+DECLARED\s+ON\s*:\s*([^\n]+)", txt, re.IGNORECASE)
    if m_dec:
        # Strip trailing words like 'College' or 'Seal' if adjacent on same line
        dec_raw = re.split(r"\b(?:College|Seal|GRADE\s+CARD|PRINCIPAL|CONTROLLER)\b", m_dec.group(1), maxsplit=1, flags=re.IGNORECASE)[0]
        declared_date = _norm_ws(dec_raw)

    subjects: list[dict[str, Any]] = []
    course_table, _ = _detect_gs_course_table(tables)
=======
    subjects: list[dict[str, Any]] = []
    tables = dedup_page.extract_tables() or []
    course_table = None
    for tbl in tables:
        if tbl and tbl[0] and any("CODE" in _norm_ws(c).upper() for c in tbl[0]):
            course_table = tbl
            break
    if course_table is None and tables:
        course_table = tables[0]
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

    if course_table and len(course_table) >= 2:
        cmap = _map_gs_table_columns(course_table[0])
        for row in course_table[1:]:
            if not row:
                continue
<<<<<<< HEAD
            code_raw = _norm_ws(str(row[cmap["code"]] or "").replace("\n", " ")) if cmap["code"] < len(row) else ""
            if not _is_valid_course_code(code_raw):
=======
            code_raw = _norm_ws(row[cmap["code"]]) if cmap["code"] < len(row) else ""
            if not code_raw:
                continue
            if "\n" in str(row[cmap["code"]] or ""):
                code_raw = _norm_ws(str(row[cmap["code"]]).replace("\n", " "))
            if not (_COURSE_CODE_STRICT_RE.match(code_raw) or SUBJECT_CODE_RE.match(code_raw)):
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
                continue

            def _get(k: str) -> str:
                ci = cmap.get(k)
                if ci is None or ci >= len(row):
                    return ""
                return _norm_ws(row[ci])

            ca_raw = _get("ca_marks")
            ese_raw = _get("ese_marks")
            tot_raw = _get("total")
            grd_raw = _get("grade")
            has_adj = any(sym in f"{ca_raw}{ese_raw}{tot_raw}{grd_raw}" for sym in ("$", "#", "~", "®", "+"))

            subjects.append(
                {
                    "Subject Code": code_raw,
                    "Course Title": _get("title"),
                    "Category": _get("category"),
                    "Credits": _get("credits"),
                    "CA Max": _get("ca_max"),
                    "CA Marks": clean_val(ca_raw),
                    "CA Marks Raw": ca_raw,
                    "ESE Max": _get("ese_max"),
                    "ESE Marks": clean_val(ese_raw),
                    "ESE Marks Raw": ese_raw,
                    "Total Marks": clean_val(tot_raw),
                    "Total Marks Raw": tot_raw,
                    "Grade": clean_val(grd_raw),
                    "Grade Raw": grd_raw,
                    "Grace/Adjustment Marked": "Yes" if has_adj else "No",
                }
            )

<<<<<<< HEAD
    # Footer summary parsing — supports both single-line NEP & multi-line CBCS footers
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    marks_obt = ""
    max_total = ""
    percentage = ""
    sem_credits = ""
    sgpa = ""
    sem_grade = ""
    remark = ""

    m_agg = re.search(
<<<<<<< HEAD
        r"(?:AGGREGATE|TOTAL)\s+MARKS\s*:\s*([^\n:]+?)(?=\s+PERCENTAGE\s*:|\s+CREDITS|\s*$)",
        txt,
        re.IGNORECASE | re.MULTILINE,
=======
        r"AGGREGATE\s+MARKS\s*:\s*(.*?)\s+PERCENTAGE\s*:",
        txt,
        re.IGNORECASE,
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    )
    if m_agg:
        agg_raw = re.sub(r"\s+", "", m_agg.group(1))
        if "/" in agg_raw:
            parts = agg_raw.split("/", 1)
            marks_obt, max_total = parts[0].strip(), parts[1].strip()
        elif agg_raw:
<<<<<<< HEAD
            marks_obt = "--" if set(agg_raw) == {"-"} else agg_raw
            max_total = marks_obt

    m_pct = re.search(
        r"(?<!OVERALL\s)PERCENTAGE\s*:\s*([^\n:]+?)(?=\s+CREDITS|\s+SGPA|\s+GRADE|\s*$)",
        txt,
        re.IGNORECASE | re.MULTILINE,
=======
            marks_obt = agg_raw
            max_total = agg_raw

    m_pct = re.search(
        r"PERCENTAGE\s*:\s*(.*?)\s+CREDITS\s+EARNED\s*:",
        txt,
        re.IGNORECASE,
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    )
    if m_pct:
        pct_compact = re.sub(r"\s+", "", m_pct.group(1)).replace("%", "")
        percentage = "--" if (pct_compact and set(pct_compact) == {"-"}) else pct_compact

    m_cred = re.search(
<<<<<<< HEAD
        r"(?<!TOTAL\s)CREDITS\s+EARNED\s*:\s*([^\n:]+?)(?=\s+SGPA|\s+GRADE|\s+REMARK|\s*$)",
        txt,
        re.IGNORECASE | re.MULTILINE,
=======
        r"CREDITS\s+EARNED\s*:\s*(.*?)\s+SGPA\s*:",
        txt,
        re.IGNORECASE,
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    )
    if m_cred:
        c_compact = re.sub(r"\s+", "", m_cred.group(1))
        sem_credits = "--" if (c_compact and set(c_compact) == {"-"}) else c_compact

    m_sgpa = re.search(
<<<<<<< HEAD
        r"\bSGPA\s*:\s*([^\n:]+?)(?=\s+GRADE|\s+REMARK|\s*$)",
        txt,
        re.IGNORECASE | re.MULTILINE,
=======
        r"SGPA\s*:\s*(.*?)\s+GRADE\s*:",
        txt,
        re.IGNORECASE,
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    )
    if m_sgpa:
        sg_compact = re.sub(r"\s+", "", m_sgpa.group(1))
        sgpa = "--" if (sg_compact and set(sg_compact) == {"-"}) else sg_compact

<<<<<<< HEAD
    m_grd = re.search(r"(?:SGPA\s*:[^\n]*?|^)\bGRADE\s*:\s*([^\n]+)", txt, re.IGNORECASE | re.MULTILINE)
    if m_grd:
        g_tok = re.split(r"\b(?:REMARK|RESULT|EXAMINATION|CONTROLLER)\b", m_grd.group(1), maxsplit=1, flags=re.IGNORECASE)[0]
        g_compact = re.sub(r"\s+", "", g_tok)
        sem_grade = "--" if (g_compact and set(g_compact) == {"-"}) else g_compact

    m_rem = re.search(r"\b(?:REMARK|RESULT)\s*:\s*([^\n]+)", txt, re.IGNORECASE)
    if m_rem:
        remark = _norm_ws(m_rem.group(1))

    # Optional consolidated semester history (inline text + secondary tables)
    sem_history: dict[str, str] = _extract_gs_secondary_history_tables(tables, course_table)
=======
    m_grd = re.search(r"SGPA\s*:[^\n]*?GRADE\s*:\s*([^\n]+)", txt, re.IGNORECASE)
    if m_grd:
        g_compact = re.sub(r"\s+", "", m_grd.group(1))
        sem_grade = "--" if (g_compact and set(g_compact) == {"-"}) else g_compact

    m_rem = re.search(r"REMARK\s*:\s*([^\n]+)", txt, re.IGNORECASE)
    if m_rem:
        remark = _norm_ws(m_rem.group(1))

    sem_history: dict[str, str] = {}
    tot_credits_earned = ""
    cgpa = ""
    final_grade = ""
    overall_pct = ""

>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    for m_hist in re.finditer(
        r"Semester\s+([IVXLCDM]+|\d+)\s*[:\-]?\s*Credits?\s*[:\-]?\s*([\d.]+|--)\s*[,]?\s*SGPA\s*[:\-]?\s*([\d.]+|--)",
        txt,
        re.IGNORECASE,
    ):
        st_tok = m_hist.group(1).upper()
        sem_history[f"Sem {st_tok} Credits"] = m_hist.group(2).strip()
        sem_history[f"Sem {st_tok} SGPA"] = m_hist.group(3).strip()

<<<<<<< HEAD
    tot_credits_earned = ""
    cgpa = ""
    final_grade = ""
    overall_pct = ""

=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    m_cgpa = re.search(r"\bCGPA\s*:\s*([\d.]+|--)", txt, re.IGNORECASE)
    if m_cgpa:
        cgpa = m_cgpa.group(1).strip()
    m_fgrd = re.search(r"FINAL\s+GRADE\s*:\s*([A-Z+\-]+|--)", txt, re.IGNORECASE)
    if m_fgrd:
        final_grade = m_fgrd.group(1).strip()
    m_tce = re.search(r"TOTAL\s+CREDITS\s+EARNED\s*:\s*([\d.]+|--)", txt, re.IGNORECASE)
    if m_tce:
        tot_credits_earned = m_tce.group(1).strip()
    m_opct = re.search(r"OVERALL\s+PERCENTAGE\s*:\s*([\d.\s]+%?|--)", txt, re.IGNORECASE)
    if m_opct:
        overall_pct = re.sub(r"\s+", "", m_opct.group(1)).replace("%", "")

<<<<<<< HEAD
    return {
=======
    profile = {
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        "Source File": filename,
        "Page No": page_num,
        "SAP No": sap_no,
        "Roll No": roll_no,
        "Uni PRN": uni_prn,
        "Candidate Full Name": clean_name,
        "Printed Name": printed_name,
        "Gender": gender,
        "APAAR ID": apaar_id,
        "Programme": programme,
        "Year & Semester": year_sem,
        "Academic Year": acad_year,
        "Exam Session": exam_session,
<<<<<<< HEAD
        "Result Declared Date": declared_date,
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        "Subjects": subjects,
        "Marks Obtained": marks_obt,
        "Max Total Marks": max_total,
        "Percentage": percentage,
        "Sem Credits Earned": sem_credits,
        "SGPA": sgpa,
        "Sem Grade": sem_grade,
        "Result Remark": remark,
        "Total Credits Earned": tot_credits_earned,
        "CGPA": cgpa,
        "Final Grade": final_grade,
        "Overall Percentage": overall_pct,
        "Semester History": sem_history,
        "Remark Adjustment Marked": "Yes" if "$" in remark else "No",
    }

<<<<<<< HEAD

def _parse_gradesheet_page_hybrid(page: Any, page_num: int, filename: str) -> dict[str, Any]:
    """
    Suite-First + NEP-Augmented hybrid Grade Sheet parser:
      - Always deduplicates double-drawn SAP glyphs first.
      - For legacy CBCS (non-10-col) cards inside ExamAutomationSuite, runs
        `_suite_parse_grade_sheet_page` as primary (preserving 100% backward
        compatibility) and augments any blank fields from the enhanced parser.
      - For 10-column NEP cards (or standalone execution), runs the enhanced
        parser as primary and merges any extra consolidated fields (multi-table
        Semester History, CGPA, etc.) from `_suite_parse_grade_sheet_page`.
    """
    try:
        dedup_page = page.dedupe_chars(tolerance=1.5)
    except Exception:
        dedup_page = page

    tables = dedup_page.extract_tables() or []
    _, is_nep_10col = _detect_gs_course_table(tables)

    enh_prof = _parse_gradesheet_page_enhanced(dedup_page, page_num, filename, tables=tables)

    if _suite_parse_grade_sheet_page is None:
        return enh_prof

    try:
        suite_prof = _suite_parse_grade_sheet_page(dedup_page, page_num, filename)
    except Exception:
        return enh_prof

    if not is_nep_10col and suite_prof.get("Subjects"):
        # Legacy CBCS primary: preserve original suite behavior 100%, enrich raw markers dynamically
        prof = dict(suite_prof)
        if prof.get("Gender") == "Female" and prof.get("Candidate Full Name"):
            prof["Printed Name"] = "/" + prof["Candidate Full Name"].lstrip("/")
        else:
            prof["Printed Name"] = prof.get("Candidate Full Name", "")
        _enrich_gs_raw_markers_dynamic(tables, prof)

        # Fill any missing fields (e.g. Result Declared Date, APAAR ID, straddling Programme) from enhanced
        for k in (
            "SAP No", "Roll No", "Uni PRN", "APAAR ID", "Programme",
            "Year & Semester", "Academic Year", "Exam Session", "Result Declared Date",
            "Marks Obtained", "Max Total Marks", "Percentage", "Sem Credits Earned",
            "SGPA", "Sem Grade", "Result Remark", "Total Credits Earned",
            "CGPA", "Final Grade", "Overall Percentage",
        ):
            if not _norm_ws(prof.get(k)) and _norm_ws(enh_prof.get(k)):
                prof[k] = enh_prof[k]
        if enh_prof.get("Semester History"):
            merged_h = dict(enh_prof["Semester History"])
            merged_h.update(prof.get("Semester History", {}))
            prof["Semester History"] = merged_h
        return prof

    # NEP 10-col primary: merge any extra consolidated history / CGPA fields from suite parser
    if suite_prof.get("Semester History"):
        for hk, hv in suite_prof["Semester History"].items():
            if hv and not enh_prof["Semester History"].get(hk):
                enh_prof["Semester History"][hk] = hv
    for k in ("Total Credits Earned", "CGPA", "Final Grade", "Overall Percentage", "Result Declared Date"):
        if not _norm_ws(enh_prof.get(k)) and _norm_ws(suite_prof.get(k)):
            enh_prof[k] = suite_prof[k]
    return enh_prof
=======
    if _suite_parse_grade_sheet_page is not None and (not profile["Subjects"] or not profile["Candidate Full Name"]):
        try:
            leg = _suite_parse_grade_sheet_page(dedup_page, page_num, filename)
            for k, v in leg.items():
                if not profile.get(k) and v:
                    profile[k] = v
            if leg.get("Gender") == "Female" and profile.get("Candidate Full Name") and not profile["Printed Name"].startswith("/"):
                profile["Printed Name"] = "/" + profile["Candidate Full Name"].lstrip("/")
        except Exception:
            pass

    return profile
>>>>>>> 2bc53698978d020514d714130945b01649296cb7


def extract_gazette_bundle(file_bytes: bytes, filename: str, role: str = "Result Gazette") -> dict[str, Any]:
    """
<<<<<<< HEAD
    Extract Page 1 metadata, Page 2 course scheme, grading scale, declaration date,
    and student records from a Result Gazette or Reval Gazette PDF using a
    Suite-First + NEP-Augmented dual-parser strategy.
=======
    Extract Page 1 metadata, Page 2 course scheme, and student records from a
    Result Gazette or Reval Gazette PDF, with pre-flight scan detection and
    authoritative Programme/Semester metadata fallback.
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    """
    parse_warnings: list[dict[str, Any]] = []

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        total_pages = len(pdf.pages)
        for p_idx, pg in enumerate(pdf.pages):
            diag = _classify_pdf_page(pg)
            if diag["is_scanned_no_text"]:
                parse_warnings.append(
                    {
                        "Document Role": role,
                        "Source File": filename,
                        "Page No": p_idx + 1,
                        "SAP No": "",
                        "Student Name": "",
                        "Warning Type": "Scanned / Image-Only Page",
<<<<<<< HEAD
                        "Details": f"Page {p_idx + 1} has only {diag['char_count']} selectable characters and {int(diag['max_img_cov'] * 100)}% image coverage. Re-export as a native digital PDF from SAP.",
                    }
                )

        p1_text = _sanitize_unicode(pdf.pages[0].extract_text() or "") if total_pages else ""

        # Page 1: Suite-first when available, supplemented by built-in parser
        df_p1_built, exam_type_built = _parse_gazette_page1_builtin(p1_text)
        p1_dict = dict(zip(df_p1_built["Property"], df_p1_built["Value"])) if not df_p1_built.empty else {}
        exam_type = exam_type_built

        if _suite_parse_page_1 is not None:
            try:
                df_p1_suite, exam_type_suite = _suite_parse_page_1(p1_text)
                if not df_p1_suite.empty:
                    suite_p1_map = dict(zip(df_p1_suite["Property"], df_p1_suite["Value"]))
                    for k, v in suite_p1_map.items():
                        if _norm_ws(v):
                            p1_dict[k] = _norm_ws(v)
                    if exam_type_suite:
                        exam_type = exam_type_suite
            except Exception:
                pass

        # Page 2: Run BOTH suite & built-in parsers and keep whichever extracted more courses
=======
                        "Details": f"Page {p_idx + 1} has only {diag['char_count']} selectable characters and {int(diag['max_img_cov'] * 100)}% image coverage. Re-export as a native digital PDF from SAP or run OCR first.",
                    }
                )

        p1_text = _sanitize_unicode(pdf.pages[0].extract_text() or "") if total_pages else ""
        df_p1, exam_type = _parse_gazette_page1_builtin(p1_text)
        p1_dict = dict(zip(df_p1["Property"], df_p1["Value"])) if not df_p1.empty else {}

>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        df_p2 = pd.DataFrame()
        p2_meta_hints: dict[str, str] = {}
        for p_idx in range(min(3, total_pages)):
            cand_text = _sanitize_unicode(pdf.pages[p_idx].extract_text() or "")
            if p_idx == 1 or "COURSE DETAILS" in cand_text.upper() or "COURSE CODE" in cand_text.upper():
<<<<<<< HEAD
                cand_built, hints = _parse_gazette_page2_builtin(pdf.pages[p_idx])
                cand_suite = pd.DataFrame()
                if _suite_parse_page_2 is not None:
                    try:
                        cand_suite = _suite_parse_page_2(pdf.pages[p_idx])
                    except Exception:
                        cand_suite = pd.DataFrame()

                best_p2 = cand_suite if len(cand_suite) >= len(cand_built) and not cand_suite.empty else cand_built
                if not best_p2.empty:
                    df_p2 = best_p2
                    p2_meta_hints = hints
                    break

        # Probe result pages for authoritative header metadata, grading scale, and declaration date
        res_hdr_meta: dict[str, str] = {}
        header_probe = ""
        grading_scale: list[dict[str, Any]] = []
        declared_date = ""
        for p_idx in range(min(6, total_pages)):
=======
                cand_p2, hints = _parse_gazette_page2_builtin(pdf.pages[p_idx])
                if not cand_p2.empty:
                    df_p2 = cand_p2
                    p2_meta_hints = hints
                    break

        res_hdr_meta: dict[str, str] = {}
        header_probe = ""
        for p_idx in range(min(5, total_pages)):
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
            pt = _sanitize_unicode(pdf.pages[p_idx].extract_text() or "")
            header_probe += "\n" + pt
            if not res_hdr_meta and "CONSOLIDATED RESULT OF" in pt.upper():
                res_hdr_meta = _parse_gazette_result_header_meta(pt)
<<<<<<< HEAD
            if not grading_scale and ("GRADE" in pt.upper() and ">=" in pt):
                grading_scale = _parse_gazette_grading_scale(pt)
            if not declared_date and p_idx >= 1:
                declared_date = _extract_gazette_declared_date(pt)

        # Authoritative Programme/Semester fallback chain:
        # Repair missing or truncated Page 1 Programme using Result Page header / Page 2
=======

>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        for field_k in ("Programme", "Semester", "Academic Year", "Examination Session"):
            p1_v = _norm_ws(p1_dict.get(field_k, ""))
            best_v = _norm_ws(res_hdr_meta.get(field_k) or p2_meta_hints.get(field_k) or "")
            if best_v and (not p1_v or (field_k == "Programme" and len(best_v) > len(p1_v))):
                p1_dict[field_k] = best_v
<<<<<<< HEAD
        if declared_date:
            p1_dict["Result Declared Date"] = declared_date

        df_p1 = pd.DataFrame([{"Property": k, "Value": v} for k, v in p1_dict.items()])
=======

        df_p1 = pd.DataFrame([{"Property": k, "Value": v} for k, v in p1_dict.items()])

>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        id_label = "APAAR ID" if re.search(r"APAAR\s*ID", header_probe, re.IGNORECASE) else "ABC ID"
        course_map = (
            dict(zip(df_p2["Course Code"], df_p2["Course Title"]))
            if not df_p2.empty and "Course Code" in df_p2.columns
            else {}
        )

<<<<<<< HEAD
        # Dual-path student extraction: run Suite parser (if present) AND Built-in Pipe parser,
        # selecting the richer result (preferring Suite on exact tie for 100% legacy compatibility)
        df_suite_res = pd.DataFrame()
        if _suite_parse_result_pages is not None:
            try:
                df_suite_res = _suite_parse_result_pages(
=======
        df_result = _parse_gazette_pipe_pages(pdf.pages, course_title_map=course_map, id_label=id_label)

        if df_result.empty and _suite_parse_result_pages is not None:
            try:
                df_result = _suite_parse_result_pages(
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
                    pdf.pages,
                    course_title_map=course_map,
                    exam_type=exam_type,
                )
<<<<<<< HEAD
                if id_label == "APAAR ID" and "ABC ID" in df_suite_res.columns:
                    df_suite_res = df_suite_res.rename(columns={"ABC ID": "APAAR ID"})
=======
                if id_label == "APAAR ID" and "ABC ID" in df_result.columns:
                    df_result = df_result.rename(columns={"ABC ID": "APAAR ID"})
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
            except Exception as exc:
                parse_warnings.append(
                    {
                        "Document Role": role,
                        "Source File": filename,
                        "Page No": 0,
                        "SAP No": "",
                        "Student Name": "",
<<<<<<< HEAD
                        "Warning Type": "Suite Gazette Parser Error",
                        "Details": f"Suite parser raised {type(exc).__name__}: {exc}; fell back to built-in parser.",
                    }
                )

        df_pipe_res = _parse_gazette_pipe_pages(pdf.pages, course_title_map=course_map, id_label=id_label)

        def _score_gz_df(d: pd.DataFrame) -> tuple[int, int]:
            if d.empty:
                return (0, 0)
            sub_cols = sum(1 for c in d.columns if re.match(r"^Sub\d+\s+Code$", str(c)))
            return (len(d), sub_cols)

        if _score_gz_df(df_suite_res) >= _score_gz_df(df_pipe_res) and not df_suite_res.empty:
            df_result = df_suite_res
            if "Result Declared Date" not in df_result.columns and declared_date:
                df_result["Result Declared Date"] = declared_date
        else:
            df_result = df_pipe_res

=======
                        "Warning Type": "Parser Fallback Error",
                        "Details": f"Legacy gazette parser raised {type(exc).__name__}: {exc}",
                    }
                )

>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    if df_result.empty:
        parse_warnings.append(
            {
                "Document Role": role,
                "Source File": filename,
                "Page No": 0,
                "SAP No": "",
                "Student Name": "",
                "Warning Type": "No Student Records Found",
                "Details": f"Could not extract any student rows from {filename}.",
            }
        )

    if not df_result.empty and "SAP No" in df_result.columns:
        seen_saps: set[str] = set()
        for _, r in df_result.iterrows():
            sp = _norm_ws(r.get("SAP No", ""))
            if sp and sp in seen_saps:
                parse_warnings.append(
                    {
                        "Document Role": role,
                        "Source File": filename,
                        "Page No": 0,
                        "SAP No": sp,
                        "Student Name": _norm_ws(r.get("Candidate Full Name", "")),
                        "Warning Type": "Duplicate SAP No in Gazette",
                        "Details": f"SAP No {sp} appears multiple times in {filename}; latest record kept.",
                    }
                )
            elif sp:
                seen_saps.add(sp)

    scheme_map = {}
    if not df_p2.empty and "Course Code" in df_p2.columns:
        for _, crow in df_p2.iterrows():
            code = _norm_ws(crow.get("Course Code"))
            if code:
                scheme_map[code] = {
                    "Course Title": _norm_ws(crow.get("Course Title", code)),
                    "Credits": _norm_ws(crow.get("Credits", "")),
                    "Internal Max Marks": _norm_ws(crow.get("Internal Max Marks", "")),
                    "Sem End Max Marks": _norm_ws(crow.get("Sem End Max Marks", "")),
                    "Total Max Marks": _norm_ws(crow.get("Total Max Marks", "")),
                }

    sem_tokens = sorted(
        {
            m.group(1).upper()
            for c in df_result.columns
            if (m := re.match(r"^Sem_([IVXLCDM\d]+)_", str(c)))
        },
        key=sem_rank,
    )
    current_sem = sem_tokens[-1] if sem_tokens else ""

    sap_set = {
        re.sub(r"\s+", "", str(v)).strip()
        for v in df_result.get("SAP No", pd.Series(dtype=str)).tolist()
        if str(v).strip()
    }

    return {
        "filename": filename,
        "role": role,
        "total_pages": total_pages,
        "exam_type": exam_type,
        "df_p1": df_p1,
        "p1_meta": p1_dict,
        "df_p2": df_p2,
        "scheme_map": scheme_map,
        "grading_scale": grading_scale,
        "declared_date": declared_date,
        "df_result": df_result,
        "id_label": id_label,
        "current_sem": current_sem,
        "all_sems": sem_tokens,
        "sap_set": sap_set,
        "parse_warnings": parse_warnings,
    }


def extract_gradesheet_bundle(file_bytes: bytes, filename: str) -> dict[str, Any]:
    """
<<<<<<< HEAD
    Extract all student Grade Sheet profiles from a Grade Sheet PDF using the
    Suite-First + NEP-Augmented hybrid parser.
=======
    Extract all student Grade Sheet profiles from a Grade Sheet PDF.
    Handles SAP SmartForms doubled glyphs, 9-col CBCS & 10-col NEP tables,
    continuation pages, duplicate SAP alerts, and scanned-page diagnostics.
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    """
    profiles_by_key: dict[str, dict[str, Any]] = {}
    ordered_keys: list[str] = []
    parse_warnings: list[dict[str, Any]] = []

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        total_pages = len(pdf.pages)
        for p_idx, page in enumerate(pdf.pages):
            p_num = p_idx + 1
            diag = _classify_pdf_page(page)
            if diag["is_scanned_no_text"]:
                parse_warnings.append(
                    {
                        "Document Role": "Grade Sheet",
                        "Source File": filename,
                        "Page No": p_num,
                        "SAP No": "",
                        "Student Name": "",
                        "Warning Type": "Scanned / Image-Only Page",
                        "Details": f"Page {p_num} has only {diag['char_count']} selectable characters ({int(diag['max_img_cov'] * 100)}% image coverage). Native digital PDF export required.",
                    }
                )
                continue

<<<<<<< HEAD
            prof = _parse_gradesheet_page_hybrid(page, p_num, filename)
=======
            prof = _parse_gradesheet_page_enhanced(page, p_num, filename)
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

            if not prof.get("Candidate Full Name") or not prof.get("Subjects"):
                parse_warnings.append(
                    {
                        "Document Role": "Grade Sheet",
                        "Source File": filename,
                        "Page No": p_num,
                        "SAP No": prof.get("SAP No", ""),
                        "Student Name": prof.get("Candidate Full Name", ""),
                        "Warning Type": "Incomplete Grade Sheet Parse",
                        "Details": "Missing candidate name" if not prof.get("Candidate Full Name") else "No course rows detected",
                    }
                )

            key = _norm_student_key(prof.get("SAP No"), prof.get("Uni PRN"), prof.get("Roll No"))
            if not key:
                key = f"PAGE:{filename}:{p_num}"

            if key in profiles_by_key:
                existing = profiles_by_key[key]
                existing_codes = {s["Subject Code"] for s in existing["Subjects"]}
                new_codes = {s["Subject Code"] for s in prof.get("Subjects", [])}
                overlap_codes = existing_codes & new_codes

                if overlap_codes:
                    parse_warnings.append(
                        {
                            "Document Role": "Grade Sheet",
                            "Source File": filename,
                            "Page No": p_num,
                            "SAP No": prof.get("SAP No", ""),
                            "Student Name": prof.get("Candidate Full Name", ""),
                            "Warning Type": "Duplicate Grade Sheet Page",
                            "Details": f"Duplicate card for {prof.get('SAP No')} on page {p_num} (first seen on page {existing.get('Page No')}); kept first page.",
                        }
                    )
                else:
                    for sub in prof.get("Subjects", []):
                        if sub["Subject Code"] not in existing_codes:
                            existing["Subjects"].append(sub)
                            existing_codes.add(sub["Subject Code"])
                    existing["Semester History"].update(prof.get("Semester History", {}))
                    for f_key in (
                        "Marks Obtained", "Max Total Marks", "Percentage",
                        "Sem Credits Earned", "SGPA", "Sem Grade",
                        "Total Credits Earned", "CGPA", "Final Grade",
<<<<<<< HEAD
                        "Overall Percentage", "Result Remark", "Result Declared Date",
=======
                        "Overall Percentage", "Result Remark",
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
                    ):
                        if not existing.get(f_key) and prof.get(f_key):
                            existing[f_key] = prof[f_key]
            else:
                profiles_by_key[key] = prof
                ordered_keys.append(key)

    profiles = [profiles_by_key[k] for k in ordered_keys]
    sap_set = {
        re.sub(r"\s+", "", str(p.get("SAP No", ""))).strip()
        for p in profiles
        if str(p.get("SAP No", "")).strip()
    }
    return {
        "filename": filename,
        "total_pages": total_pages,
        "profiles": profiles,
        "sap_set": sap_set,
        "parse_warnings": parse_warnings,
    }


def _file_sha256(file_bytes: bytes) -> str:
    return hashlib.sha256(file_bytes).hexdigest()


@st.cache_data(show_spinner=False, max_entries=10)
def cached_extract_gazette(file_hash: str, _file_bytes: bytes, filename: str, role: str) -> dict[str, Any]:
    _ = file_hash
    return extract_gazette_bundle(_file_bytes, filename, role=role)


@st.cache_data(show_spinner=False, max_entries=10)
def cached_extract_gradesheet(file_hash: str, _file_bytes: bytes, filename: str) -> dict[str, Any]:
    _ = file_hash
    return extract_gradesheet_bundle(_file_bytes, filename)


# ==============================================================================
<<<<<<< HEAD
# SECTION 3: COHORT PAIRING & HARDENED REVAL GAZETTE OVERLAY ENGINE
=======
# SECTION 3: COHORT PAIRING & REVAL GAZETTE OVERLAY ENGINE
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
# ==============================================================================


def pair_cohorts(
    rg_bundles: list[dict[str, Any]],
    rv_bundles: list[dict[str, Any]],
    gs_bundles: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """
    Group uploaded Result Gazettes, Reval Gazettes, and Grade Sheets into verification
    cohorts with programme/SAP compatibility validation.
    """
    if not rg_bundles:
        return []

    if len(rg_bundles) == 1:
        rg = rg_bundles[0]
        all_gs_profiles = [p for b in gs_bundles for p in b["profiles"]]
        all_warnings = list(rg.get("parse_warnings", []))
        for rv in rv_bundles:
            all_warnings.extend(rv.get("parse_warnings", []))
        for b in gs_bundles:
            all_warnings.extend(b.get("parse_warnings", []))
            if rg["sap_set"] and b["sap_set"] and not (rg["sap_set"] & b["sap_set"]):
                all_warnings.append(
                    {
                        "Document Role": "Cohort Pairing",
                        "Source File": b["filename"],
                        "Page No": 0,
                        "SAP No": "",
                        "Student Name": "",
                        "Warning Type": "Zero SAP Overlap",
                        "Details": f"Grade Sheet file '{b['filename']}' shares 0 SAP Nos with Result Gazette '{rg['filename']}'. Check if the wrong programme/semester file was uploaded.",
                    }
                )
        return [
            {
                "cohort_name": rg["p1_meta"].get("Programme") or rg["filename"].rsplit(".", 1)[0],
                "rg_bundle": rg,
                "rv_bundles": rv_bundles,
                "gs_profiles": all_gs_profiles,
                "gs_files": [b["filename"] for b in gs_bundles],
                "all_warnings": all_warnings,
            }
        ]

    cohorts = []
    for rg in rg_bundles:
        cohorts.append(
            {
                "cohort_name": rg["p1_meta"].get("Programme") or rg["filename"].rsplit(".", 1)[0],
                "rg_bundle": rg,
                "rv_bundles": [],
                "gs_profiles": [],
                "gs_files": [],
                "all_warnings": list(rg.get("parse_warnings", [])),
            }
        )

    def _best_cohort_for_saps(saps: set[str], prog_hint: str = "") -> tuple[int, int]:
        best_idx, best_score = 0, (-1, -1)
        prog_norm = _norm_programme(prog_hint)
        for idx, c in enumerate(cohorts):
            overlap = len(saps & c["rg_bundle"]["sap_set"])
            c_prog = _norm_programme(c["rg_bundle"]["p1_meta"].get("Programme", ""))
            prog_match = 1 if (prog_norm and c_prog and (prog_norm == c_prog or prog_norm in c_prog or c_prog in prog_norm)) else 0
            score = (overlap, prog_match)
            if score > best_score:
                best_score = score
                best_idx = idx
        return best_idx, best_score[0]

    for rv in rv_bundles:
        idx, ov = _best_cohort_for_saps(rv["sap_set"], rv["p1_meta"].get("Programme", ""))
        cohorts[idx]["rv_bundles"].append(rv)
        cohorts[idx]["all_warnings"].extend(rv.get("parse_warnings", []))
        if ov == 0 and rv["sap_set"]:
            cohorts[idx]["all_warnings"].append(
                {
                    "Document Role": "Cohort Pairing",
                    "Source File": rv["filename"],
                    "Page No": 0,
                    "SAP No": "",
                    "Student Name": "",
                    "Warning Type": "Zero SAP Overlap (Reval)",
                    "Details": f"Reval Gazette '{rv['filename']}' had 0 overlapping SAP Nos with paired Result Gazette.",
                }
            )

    for gs in gs_bundles:
        gs_prog = gs["profiles"][0].get("Programme", "") if gs["profiles"] else ""
        idx, ov = _best_cohort_for_saps(gs["sap_set"], gs_prog)
        cohorts[idx]["gs_profiles"].extend(gs["profiles"])
        cohorts[idx]["gs_files"].append(gs["filename"])
        cohorts[idx]["all_warnings"].extend(gs.get("parse_warnings", []))
        if ov == 0 and gs["sap_set"]:
            cohorts[idx]["all_warnings"].append(
                {
                    "Document Role": "Cohort Pairing",
                    "Source File": gs["filename"],
                    "Page No": 0,
                    "SAP No": "",
                    "Student Name": "",
                    "Warning Type": "Zero SAP Overlap",
                    "Details": f"Grade Sheet '{gs['filename']}' had 0 overlapping SAP Nos with paired Result Gazette.",
                }
            )

    return cohorts


def _extract_gazette_row_subjects(row: pd.Series, scheme_map: dict[str, dict[str, str]]) -> list[dict[str, str]]:
    """Extract ordered subject dicts from a Gazette Result_Data Series."""
    sub_nums = sorted(
        {
            int(m.group(1))
            for c in row.index
            if (m := re.match(r"^Sub(\d+)\s+Code$", str(c)))
        }
    )
    subjects = []
    for n in sub_nums:
        code = _norm_ws(row.get(f"Sub{n} Code", ""))
        if not code:
            continue
        sch = scheme_map.get(code, {})
        subjects.append(
            {
                "slot_num": n,
                "Subject Code": code,
                "Course Title": _norm_ws(row.get(f"Sub{n} Course Title", "")) or sch.get("Course Title", ""),
                "Credits": sch.get("Credits") or _norm_ws(row.get(f"Sub{n} Credits (C)", "")),
                "Earned Credits": _norm_ws(row.get(f"Sub{n} Credits (C)", "")),
                "CA Max": sch.get("Internal Max Marks", ""),
                "CA Marks": _norm_ws(row.get(f"Sub{n} IA Marks", "")),
                "ESE Max": sch.get("Sem End Max Marks", ""),
                "ESE Marks": _norm_ws(row.get(f"Sub{n} TH Marks", "")),
                "Total Marks": _norm_ws(row.get(f"Sub{n} Total Marks", "")),
                "Total Max": sch.get("Total Max Marks", ""),
                "Grade": _norm_ws(row.get(f"Sub{n} Grade", "")),
                "GP": _norm_ws(row.get(f"Sub{n} GP", "")),
                "CG": _norm_ws(row.get(f"Sub{n} CG", "")),
            }
        )
    return subjects


def _record_reval_change(
    reval_changes: list[dict[str, Any]],
    reval_updates_map: dict[tuple[str, str], tuple[str, str]],
    s_key: str,
    sap_no: str,
    roll_no: str,
    cand_name: str,
    sub_code: str,
    field_name: str,
    pre_val: Any,
    post_val: Any,
) -> bool:
    p_str = _norm_ws(pre_val)
    r_str = _norm_ws(post_val)
    if p_str != r_str:
        reval_updates_map[(s_key, field_name)] = (p_str, r_str)
        reval_changes.append(
            {
                "SAP No": sap_no,
                "Roll No": roll_no,
                "Candidate Full Name": cand_name,
                "Subject Code": sub_code,
                "Field": field_name,
                "Pre-Reval Result Gazette": p_str or "Blank",
                "Reval Gazette Value": r_str or "Blank",
                "Grade Sheet Value": "",
                "Grade Sheet Matches Reval?": "",
            }
        )
        return True
    return False


def apply_reval_overlay(
    rg_bundle: dict[str, Any],
    rv_bundles: list[dict[str, Any]],
) -> tuple[dict[str, dict[str, Any]], dict[tuple[str, str], tuple[str, str]], list[dict[str, Any]], pd.DataFrame]:
    """
    Build normalized per-student effective Gazette records, applying uploaded Reval
    Gazette updates over the base Result Gazette:
      - Distinguishes `Reval Gazette (Updated)` vs. `Reval Gazette (No Change)`.
      - Clears stale Percentage / Sem Credits Earned / SGPA / Sem Grade when Reval
        transitions a student to `Unsuccessful`.
      - Updates `Result Declared Date` to the Reval declaration date when student
        data actually changed in Reval.
    """
    id_col = rg_bundle["id_label"]
    rg_df = rg_bundle["df_result"]
    rg_scheme = rg_bundle["scheme_map"]
    rg_meta = rg_bundle["p1_meta"]
    cur_sem = rg_bundle["current_sem"]

    students: dict[str, dict[str, Any]] = {}
    ordered_keys: list[str] = []

    def _row_to_student_rec(
        row: pd.Series,
        scheme: dict[str, dict[str, str]],
        meta: dict[str, str],
        sem_tok: str,
        source_tag: str,
        row_id_col: str,
    ) -> dict[str, Any]:
        sap_no = _norm_ws(row.get("SAP No", ""))
        roll_no = _norm_ws(row.get("Roll No", ""))
        prn_no = _norm_ws(row.get("PRN No", ""))
        apaar_id = _norm_ws(row.get(row_id_col, row.get("APAAR ID", row.get("ABC ID", ""))))
        sem_cred = _norm_ws(row.get(f"Sem_{sem_tok}_Credits", "")) if sem_tok else ""
        sem_sgpa = _norm_ws(row.get(f"Sem_{sem_tok}_SGPA", "")) if sem_tok else ""
        sem_cg = _norm_ws(row.get(f"Sem_{sem_tok}_CG", "")) if sem_tok else ""
<<<<<<< HEAD
        decl_dt = _norm_ws(row.get("Result Declared Date", "")) or _norm_ws(meta.get("Result Declared Date", ""))
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

        sem_hist = {}
        for c in row.index:
            m = re.match(r"^Sem_([IVXLCDM\d]+)_(Credits|SGPA)$", str(c))
            if m and m.group(1).upper() != sem_tok:
                sem_hist[f"Sem {m.group(1).upper()} {m.group(2)}"] = _norm_ws(row.get(c, ""))

        return {
            "SNo": _norm_ws(row.get("SNo", "")),
            "Gazette Source": source_tag,
            "SAP No": sap_no,
            "Roll No": roll_no,
            "PRN No": prn_no,
            "Candidate Full Name": _norm_ws(row.get("Candidate Full Name", "")),
            "Gender": _norm_ws(row.get("Gender", "")),
            "APAAR ID": apaar_id,
            "Programme": _norm_ws(meta.get("Programme", "")),
            "Semester": _norm_ws(meta.get("Semester", "")),
            "Academic Year": _norm_ws(meta.get("Academic Year", "")),
            "Exam Session": _norm_ws(meta.get("Examination Session", "")),
            "Result Declared Date": decl_dt,
            "Subjects": _extract_gazette_row_subjects(row, scheme),
            "Total Marks Obt.": _norm_ws(row.get("Total Marks Obt.", "")),
            "Max Total Marks": _norm_ws(row.get("Max Total Marks", "")),
            "Percentage": _norm_ws(row.get("Percentage", "")),
            "Sem Credits Earned": sem_cred,
            "Sem CG": sem_cg,
            "SGPA": sem_sgpa,
            "Sem Grade": _norm_ws(row.get("Grade", "")),
            "Result Status": _norm_ws(row.get("Result Status", "")),
            "Total Credits Earned": _norm_ws(row.get("Total Credit", "")),
            "CGPA": _norm_ws(row.get("CGPA", "")),
            "Final Grade": _norm_ws(row.get("Final Grade", "")),
            "Overall Percentage": _norm_ws(row.get("Cumulative Percentage", "")),
            "Semester History": sem_hist,
            "Raw Row": row.to_dict(),
        }

    for _, row in rg_df.iterrows():
        s_key = _norm_student_key(row.get("SAP No"), row.get("PRN No"), row.get("Roll No"))
        if not s_key:
            continue
        if s_key not in students:
            ordered_keys.append(s_key)
        students[s_key] = _row_to_student_rec(row, rg_scheme, rg_meta, cur_sem, "Result Gazette", id_col)

    reval_updates_map: dict[tuple[str, str], tuple[str, str]] = {}
    reval_changes: list[dict[str, Any]] = []
    raw_rv_frames = []

    for rv in rv_bundles:
        rv_df = rv["df_result"]
        if not rv_df.empty:
            rv_copy = rv_df.copy()
            rv_copy.insert(0, "Reval Source File", rv["filename"])
            raw_rv_frames.append(rv_copy)

        rv_id_col = rv["id_label"]
        rv_scheme = rv["scheme_map"] or rg_scheme
        rv_meta = rv["p1_meta"]
        rv_sem = rv["current_sem"] or cur_sem

        for _, rv_row in rv_df.iterrows():
            s_key = _norm_student_key(rv_row.get("SAP No"), rv_row.get("PRN No"), rv_row.get("Roll No"))
            if not s_key:
                continue
            rv_rec = _row_to_student_rec(rv_row, rv_scheme, rv_meta, rv_sem, "Reval Gazette", rv_id_col)

            if s_key not in students:
                rv_rec["Gazette Source"] = "Reval Gazette Only"
                students[s_key] = rv_rec
                ordered_keys.append(s_key)
                continue

            base = students[s_key]
            sap_no = base["SAP No"]
            roll_no = base["Roll No"]
            cand_name = base["Candidate Full Name"]
            student_changed = False

            base_sub_map = {s["Subject Code"]: s for s in base["Subjects"]}
            for rv_sub in rv_rec["Subjects"]:
                code = rv_sub["Subject Code"]
                if code in base_sub_map:
                    b_sub = base_sub_map[code]
                    for f_key in ("CA Marks", "ESE Marks", "Total Marks", "Grade", "Credits", "Earned Credits", "CA Max", "ESE Max", "GP", "CG"):
                        rv_val = rv_sub.get(f_key, "")
                        if rv_val != "" and rv_val != b_sub.get(f_key, ""):
                            if _record_reval_change(
                                reval_changes, reval_updates_map,
                                s_key, sap_no, roll_no, cand_name, code,
                                f"{code} {f_key}", b_sub.get(f_key, ""), rv_val,
                            ):
                                student_changed = True
                            b_sub[f_key] = rv_val
                else:
                    base["Subjects"].append(rv_sub)
                    if _record_reval_change(
                        reval_changes, reval_updates_map,
                        s_key, sap_no, roll_no, cand_name, code,
                        f"{code} Subject Added", "", rv_sub.get("Total Marks", ""),
                    ):
                        student_changed = True

            rv_is_unsucc = "UNSUCCESSFUL" in rv_rec.get("Result Status", "").upper()
            unsucc_clearable = {"Percentage", "Sem Credits Earned", "SGPA", "Sem Grade"}

            summary_fields = [
                "Roll No", "PRN No", "Candidate Full Name", "Gender", "APAAR ID",
                "Total Marks Obt.", "Max Total Marks", "Percentage",
                "Sem Credits Earned", "SGPA", "Sem Grade", "Result Status",
                "Total Credits Earned", "CGPA", "Final Grade", "Overall Percentage",
            ]
            for f_key in summary_fields:
                rv_val = rv_rec.get(f_key, "")
                # If Reval transitioned student to Unsuccessful and left Percentage/SGPA/Credits/Grade blank,
                # explicitly clear the stale pre-reval value instead of leaving it behind!
                if rv_is_unsucc and f_key in unsucc_clearable and _is_blank_token(rv_val):
                    target_val = "--" if f_key != "Percentage" else ""
                    if not _is_blank_token(base.get(f_key, "")):
                        if _record_reval_change(
                            reval_changes, reval_updates_map,
                            s_key, sap_no, roll_no, cand_name, "Overall",
                            f_key, base.get(f_key, ""), target_val or "--",
                        ):
                            student_changed = True
                        base[f_key] = target_val
                elif rv_val != "" and rv_val != base.get(f_key, ""):
                    if _record_reval_change(
                        reval_changes, reval_updates_map,
                        s_key, sap_no, roll_no, cand_name, "Overall",
                        f_key, base.get(f_key, ""), rv_val,
                    ):
                        student_changed = True
                    base[f_key] = rv_val

            for hk, hv in rv_rec.get("Semester History", {}).items():
                if hv != "" and hv != base["Semester History"].get(hk, ""):
                    if _record_reval_change(
                        reval_changes, reval_updates_map,
                        s_key, sap_no, roll_no, cand_name, "History",
                        hk, base["Semester History"].get(hk, ""), hv,
                    ):
                        student_changed = True
                    base["Semester History"][hk] = hv

            # Update declaration date only if student data actually changed in Reval
            if student_changed:
                base["Gazette Source"] = "Reval Gazette (Updated)"
                rv_dt = rv_rec.get("Result Declared Date", "")
                if rv_dt and rv_dt != base.get("Result Declared Date", ""):
                    _record_reval_change(
                        reval_changes, reval_updates_map,
                        s_key, sap_no, roll_no, cand_name, "Overall",
                        "Result Declared Date", base.get("Result Declared Date", ""), rv_dt,
                    )
                    base["Result Declared Date"] = rv_dt
            else:
                if base["Gazette Source"] == "Result Gazette":
                    base["Gazette Source"] = "Reval Gazette (No Change)"

    df_raw_rv = pd.concat(raw_rv_frames, ignore_index=True) if raw_rv_frames else pd.DataFrame()
    ordered_students = {k: students[k] for k in ordered_keys}
    return ordered_students, reval_updates_map, reval_changes, df_raw_rv


# ==============================================================================
<<<<<<< HEAD
# SECTION 4: NON-DESTRUCTIVE MATHEMATICAL & GRADING-SCALE INVARIANT AUDIT
# ==============================================================================


def _expected_grade_for_pct(pct: Decimal, grading_scale: list[dict[str, Any]]) -> dict[str, Any] | None:
    """Return matching grading band for a subject percentage (0..100)."""
    for band in grading_scale:
        low = band["low"]
        high = band["high"]
        if band.get("strict_upper"):
            if low <= pct < high:
                return band
        else:
            if low <= pct <= high:
                return band
    # Fallback tolerance for 89.995-style boundary rounding
    best = None
    for band in sorted(grading_scale, key=lambda b: b["low"], reverse=True):
        if pct >= band["low"]:
            best = band
            break
    return best


def run_math_invariant_audit(
    eff_gz_students: dict[str, dict[str, Any]],
    gs_students: dict[str, dict[str, Any]],
    grading_scale: list[dict[str, Any]] | None = None,
) -> pd.DataFrame:
    """
    Independently verify arithmetic & grading-scale invariants on both Gazette
    and Grade Sheet records WITHOUT overwriting extracted PDF values:
      1. CA <= CA Max, ESE <= ESE Max
      2. CA + ESE == Total (AB treated as 0)
      3. Sum(Subject Totals) == Grand Total & Sum(Subject Max) == Max Total
      4. Percentage == (Grand Total / Max Total) * 100
      5. Gazette: GP * C == CG & SGPA == Sum(CG) / Sum(C)
      6. Gazette: Grade == F requires GP == 0 and Earned Credits == 0 (passing requires GP > 0, C > 0)
      7. Passing subject Grade (and GP on Gazette) matches the Gazette's printed grading scale
    """
    issues: list[dict[str, Any]] = []
    scale = grading_scale or []
=======
# SECTION 4: NON-DESTRUCTIVE MATHEMATICAL INVARIANT AUDIT
# ==============================================================================


def run_math_invariant_audit(
    eff_gz_students: dict[str, dict[str, Any]],
    gs_students: dict[str, dict[str, Any]],
) -> pd.DataFrame:
    """
    Independently verify arithmetic invariants on both Gazette and Grade Sheet
    records WITHOUT overwriting extracted values. Catches both extraction errors
    and genuine ERP printing/calculation bugs.
    """
    issues: list[dict[str, Any]] = []
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

    def _audit_one_set(records: dict[str, dict[str, Any]], doc_label: str) -> None:
        for _, rec in records.items():
            sap = rec.get("SAP No", "")
            roll = rec.get("Roll No", "")
            name = rec.get("Candidate Full Name", "")
            is_unsucc = "UNSUCCESSFUL" in rec.get("Result Status", "").upper()

            sum_totals = Decimal("0")
            sum_max = Decimal("0")
            sum_earned_c = Decimal("0")
            sum_cg = Decimal("0")
            all_totals_valid = True
            all_max_valid = True

            for sub in rec.get("Subjects", []):
                code = sub.get("Subject Code", "")
                ca_p = parse_mark_component(sub.get("CA Marks", ""))
                ese_p = parse_mark_component(sub.get("ESE Marks", ""))
                tot_p = parse_mark_component(sub.get("Total Marks", ""))
                ca_max = to_decimal(sub.get("CA Max", ""))
                ese_max = to_decimal(sub.get("ESE Max", ""))
                tot_max = to_decimal(sub.get("Total Max", "")) or (
                    (ca_max + ese_max) if (ca_max is not None and ese_max is not None) else None
                )
<<<<<<< HEAD
                base_grade, _ = normalize_grade_token(sub.get("Grade", ""))
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

                if ca_p["numeric_marks"] is not None and ca_max is not None and ca_p["numeric_marks"] > ca_max:
                    issues.append(
                        {
                            "Document": doc_label, "SAP No": sap, "Roll No": roll,
                            "Candidate Full Name": name, "Subject Code": code,
                            "Check": "CA <= CA Max",
                            "Printed Value": f"{sub.get('CA Marks')} (Max {ca_max})",
                            "Expected Value": f"<= {ca_max}",
                        }
                    )
                if ese_p["numeric_marks"] is not None and ese_max is not None and ese_p["numeric_marks"] > ese_max:
                    issues.append(
                        {
                            "Document": doc_label, "SAP No": sap, "Roll No": roll,
                            "Candidate Full Name": name, "Subject Code": code,
                            "Check": "ESE <= ESE Max",
                            "Printed Value": f"{sub.get('ESE Marks')} (Max {ese_max})",
                            "Expected Value": f"<= {ese_max}",
                        }
                    )

                ca_num = Decimal("0") if ca_p["is_absent"] else ca_p["numeric_marks"]
                ese_num = Decimal("0") if ese_p["is_absent"] else ese_p["numeric_marks"]
                if ca_num is not None and ese_num is not None and tot_p["numeric_marks"] is not None:
                    if (ca_num + ese_num) != tot_p["numeric_marks"]:
                        issues.append(
                            {
                                "Document": doc_label, "SAP No": sap, "Roll No": roll,
                                "Candidate Full Name": name, "Subject Code": code,
                                "Check": "CA + ESE == Total",
                                "Printed Value": f"{sub.get('CA Marks')} + {sub.get('ESE Marks')} -> {sub.get('Total Marks')}",
                                "Expected Value": str(ca_num + ese_num),
                            }
                        )

<<<<<<< HEAD
                # Dynamic Grading Scale validation (for passing subjects; F can occur from CA/ESE head failure)
                if scale and base_grade and base_grade not in ("F", "AB", "NV", "--") and tot_p["numeric_marks"] is not None and tot_max and tot_max > 0:
                    sub_pct = (tot_p["numeric_marks"] * Decimal("100") / tot_max).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    exp_band = _expected_grade_for_pct(sub_pct, scale)
                    if exp_band and base_grade != exp_band["grade"]:
                        issues.append(
                            {
                                "Document": doc_label, "SAP No": sap, "Roll No": roll,
                                "Candidate Full Name": name, "Subject Code": code,
                                "Check": "Grade vs Grading Scale",
                                "Printed Value": f"{base_grade} ({tot_p['numeric_marks']}/{tot_max} = {sub_pct}%)",
                                "Expected Value": f"{exp_band['grade']} (GP {exp_band['gp']})",
                            }
                        )
                    if doc_label == "Result/Reval Gazette" and exp_band:
                        gp_d = to_decimal(sub.get("GP", ""))
                        if gp_d is not None and gp_d != exp_band["gp"]:
                            issues.append(
                                {
                                    "Document": doc_label, "SAP No": sap, "Roll No": roll,
                                    "Candidate Full Name": name, "Subject Code": code,
                                    "Check": "GP vs Grading Scale",
                                    "Printed Value": f"GP={gp_d} (Grade {base_grade}, {sub_pct}%)",
                                    "Expected Value": f"GP={exp_band['gp']}",
                                }
                            )

=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
                if tot_p["numeric_marks"] is not None:
                    sum_totals += tot_p["numeric_marks"]
                elif not tot_p["is_absent"]:
                    all_totals_valid = False

                if tot_max is not None:
                    sum_max += tot_max
                else:
                    all_max_valid = False

                if doc_label == "Result/Reval Gazette":
                    gp_d = to_decimal(sub.get("GP", ""))
                    ec_d = to_decimal(sub.get("Earned Credits", ""))
                    cg_d = to_decimal(sub.get("CG", ""))
<<<<<<< HEAD

                    # F-grade must have GP == 0 and Earned Credits == 0
                    if base_grade == "F":
                        if ec_d is not None and ec_d != Decimal("0"):
                            issues.append(
                                {
                                    "Document": doc_label, "SAP No": sap, "Roll No": roll,
                                    "Candidate Full Name": name, "Subject Code": code,
                                    "Check": "Failed Course Credits == 0",
                                    "Printed Value": f"Grade=F, C={ec_d}",
                                    "Expected Value": "C=0",
                                }
                            )
                        if gp_d is not None and gp_d != Decimal("0"):
                            issues.append(
                                {
                                    "Document": doc_label, "SAP No": sap, "Roll No": roll,
                                    "Candidate Full Name": name, "Subject Code": code,
                                    "Check": "Failed Course GP == 0",
                                    "Printed Value": f"Grade=F, GP={gp_d}",
                                    "Expected Value": "GP=0",
                                }
                            )
                    elif base_grade and base_grade not in ("AB", "NV", "--"):
                        if ec_d is not None and ec_d <= Decimal("0"):
                            issues.append(
                                {
                                    "Document": doc_label, "SAP No": sap, "Roll No": roll,
                                    "Candidate Full Name": name, "Subject Code": code,
                                    "Check": "Passed Course Credits > 0",
                                    "Printed Value": f"Grade={base_grade}, C={ec_d}",
                                    "Expected Value": "C > 0",
                                }
                            )

=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
                    if gp_d is not None and ec_d is not None and cg_d is not None:
                        if (gp_d * ec_d) != cg_d:
                            issues.append(
                                {
                                    "Document": doc_label, "SAP No": sap, "Roll No": roll,
                                    "Candidate Full Name": name, "Subject Code": code,
                                    "Check": "GP * C == CG",
                                    "Printed Value": f"{gp_d} * {ec_d} -> {cg_d}",
                                    "Expected Value": str(gp_d * ec_d),
                                }
                            )
                        sum_earned_c += ec_d
                        sum_cg += cg_d

            gt_d = to_decimal(rec.get("Total Marks Obt.", ""))
            max_d = to_decimal(rec.get("Max Total Marks", ""))
            pct_d = to_decimal(rec.get("Percentage", ""))

            if all_totals_valid and gt_d is not None and sum_totals != gt_d:
                issues.append(
                    {
                        "Document": doc_label, "SAP No": sap, "Roll No": roll,
                        "Candidate Full Name": name, "Subject Code": "Overall",
                        "Check": "Sum(Subject Totals) == Grand Total",
                        "Printed Value": str(gt_d),
                        "Expected Value": str(sum_totals),
                    }
                )
            if all_max_valid and max_d is not None and sum_max != max_d:
                issues.append(
                    {
                        "Document": doc_label, "SAP No": sap, "Roll No": roll,
                        "Candidate Full Name": name, "Subject Code": "Overall",
                        "Check": "Sum(Subject Max) == Max Total",
                        "Printed Value": str(max_d),
                        "Expected Value": str(sum_max),
                    }
                )
            if not is_unsucc and gt_d is not None and max_d and pct_d is not None:
                calc_pct = (gt_d * Decimal("100") / max_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                if abs(calc_pct - pct_d) > Decimal("0.02"):
                    issues.append(
                        {
                            "Document": doc_label, "SAP No": sap, "Roll No": roll,
                            "Candidate Full Name": name, "Subject Code": "Overall",
                            "Check": "Percentage == (GT / Max) * 100",
                            "Printed Value": f"{pct_d}%",
                            "Expected Value": f"{calc_pct}%",
                        }
                    )

            if doc_label == "Result/Reval Gazette" and not is_unsucc and sum_earned_c > 0:
                sgpa_d = to_decimal(rec.get("SGPA", ""))
                if sgpa_d is not None:
                    calc_sgpa = (sum_cg / sum_earned_c).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    if abs(calc_sgpa - sgpa_d) > Decimal("0.02"):
                        issues.append(
                            {
                                "Document": doc_label, "SAP No": sap, "Roll No": roll,
                                "Candidate Full Name": name, "Subject Code": "Overall",
                                "Check": "SGPA == Sum(CG) / Sum(C)",
                                "Printed Value": str(sgpa_d),
                                "Expected Value": str(calc_sgpa),
                            }
                        )

    _audit_one_set(eff_gz_students, "Result/Reval Gazette")
    _audit_one_set(gs_students, "Grade Sheet")
    return pd.DataFrame(
        issues,
        columns=[
            "Document", "SAP No", "Roll No", "Candidate Full Name",
            "Subject Code", "Check", "Printed Value", "Expected Value",
        ],
    )


# ==============================================================================
# SECTION 5: 1-TO-1 ALIGNMENT & VERIFICATION ENGINE
# ==============================================================================


def _gradesheet_profile_to_rec(prof: dict[str, Any]) -> dict[str, Any]:
    """Normalize a parsed Grade Sheet profile into the same schema shape as Gazette."""
    raw_subjects = []
    for sub in prof.get("Subjects", []):
        ca_val = sub.get("CA Marks Raw") or sub.get("CA Marks", "")
        ese_val = sub.get("ESE Marks Raw") or sub.get("ESE Marks", "")
        tot_val = sub.get("Total Marks Raw") or sub.get("Total Marks", "")
        grd_val = sub.get("Grade Raw") or sub.get("Grade", "")
        raw_subjects.append(
            {
                "Subject Code": _norm_ws(sub.get("Subject Code", "")),
                "Course Title": _norm_ws(sub.get("Course Title", "")),
                "Category": _norm_ws(sub.get("Category", "")),
                "Credits": _norm_ws(sub.get("Credits", "")),
                "CA Max": _norm_ws(sub.get("CA Max", "")),
                "CA Marks": _norm_ws(ca_val),
                "ESE Max": _norm_ws(sub.get("ESE Max", "")),
                "ESE Marks": _norm_ws(ese_val),
                "Total Marks": _norm_ws(tot_val),
                "Grade": _norm_ws(grd_val),
            }
        )

    return {
        "Source File": prof.get("Source File", ""),
        "Page No": prof.get("Page No", ""),
        "SAP No": _norm_ws(prof.get("SAP No", "")),
        "Roll No": _norm_ws(prof.get("Roll No", "")),
        "PRN No": _norm_ws(prof.get("Uni PRN", "")),
        "Candidate Full Name": _norm_ws(prof.get("Printed Name") or prof.get("Candidate Full Name", "")),
        "Gender": _norm_ws(prof.get("Gender", "")),
        "APAAR ID": _norm_ws(prof.get("APAAR ID", "")),
        "Programme": _norm_ws(prof.get("Programme", "")),
        "Semester": _norm_ws(prof.get("Year & Semester", "")),
        "Academic Year": _norm_ws(prof.get("Academic Year", "")),
        "Exam Session": _norm_ws(prof.get("Exam Session", "")),
        "Result Declared Date": _norm_ws(prof.get("Result Declared Date", "")),
        "Subjects": raw_subjects,
        "Total Marks Obt.": _norm_ws(prof.get("Marks Obtained", "")),
        "Max Total Marks": _norm_ws(prof.get("Max Total Marks", "")),
        "Percentage": _norm_ws(prof.get("Percentage", "")),
        "Sem Credits Earned": _norm_ws(prof.get("Sem Credits Earned", "")),
        "SGPA": _norm_ws(prof.get("SGPA", "")),
        "Sem Grade": _norm_ws(prof.get("Sem Grade", "")),
        "Result Status": _norm_ws(prof.get("Result Remark", "")),
        "Total Credits Earned": _norm_ws(prof.get("Total Credits Earned", "")),
        "CGPA": _norm_ws(prof.get("CGPA", "")),
        "Final Grade": _norm_ws(prof.get("Final Grade", "")),
        "Overall Percentage": _norm_ws(prof.get("Overall Percentage", "")),
        "Semester History": dict(prof.get("Semester History", {})),
    }


def _compare_values(
    col_name: str,
    gz_val: Any,
    gs_val: Any,
    strict_literal_mode: bool = False,
    strict_female_slash: bool = True,
    gz_result_status: str = "",
    gs_result_status: str = "",
) -> tuple[str, str]:
    """
    Compare a single aligned cell pair between Gazette and Grade Sheet.
    Returns (status, comment_note) where status is one of:
      - 'MATCH'
      - 'ACCEPTED_DIFF'  (ignored in default mode, always receives Excel comment)
      - 'MISMATCH'       (highlighted Red fill + Bold Yellow text on both sheets)
    """
    gz_s = _norm_ws(gz_val)
    gs_s = _norm_ws(gs_val)

    if gz_s == gs_s:
        return "MATCH", ""

    sub_suffix = ""
    m_sub = re.match(r"^Sub\d+\s+(.*)$", col_name)
    if m_sub:
        sub_suffix = m_sub.group(1)

<<<<<<< HEAD
    # 1. Exact IDs & Subject Code
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    if col_name in ("SAP No", "Roll No", "PRN No", "APAAR ID", "ABC ID") or sub_suffix == "Code":
        if gz_s.upper() == gs_s.upper() and gz_s != "":
            return "MATCH", ""
        return "MISMATCH", f"Identifier mismatch: Gazette='{gz_s or 'Blank'}' vs Grade Sheet='{gs_s or 'Blank'}'."

    if col_name == "Gender":
        if gz_s.upper() == gs_s.upper():
            return "MATCH", ""
        return "MISMATCH", f"Gender mismatch: Gazette='{gz_s or 'Blank'}' vs Grade Sheet='{gs_s or 'Blank'}'."

<<<<<<< HEAD
    # 3. Candidate Full Name (Female '/' enforced strictly by default; PwD '~' accepted with comment)
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    if col_name == "Candidate Full Name":
        gz_base, gz_slash, gz_tilde = _strip_name_markers(gz_s)
        gs_base, gs_slash, gs_tilde = _strip_name_markers(gs_s)
        if gz_base and gz_base == gs_base:
            if gz_slash != gs_slash and (strict_literal_mode or strict_female_slash):
                return (
                    "MISMATCH",
                    f"Female '/' prefix mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'.",
                )
            diffs = []
            if gz_tilde != gs_tilde:
                diffs.append("PwD marker '~' is printed in Gazette but omitted on Grade Sheet")
            if gz_slash != gs_slash:
                diffs.append("female '/' prefix differs between Gazette and Grade Sheet")
            if not diffs:
                return "MATCH", ""
            note = "Accepted SVKM format difference: " + "; ".join(diffs) + "."
            return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
        return "MISMATCH", f"Candidate Name mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

<<<<<<< HEAD
    # 4. Metadata fields (Programme, Semester + strict NCrF Level, Academic Year, Exam Session, Declared Date)
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    if col_name == "Programme":
        if _norm_programme(gz_s, False) == _norm_programme(gs_s, False):
            return "MATCH", ""
        if _norm_programme(gz_s, True) == _norm_programme(gs_s, True):
            note = f"Accepted SVKM format difference: Scheme suffix differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
            return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
        return "MISMATCH", f"Programme mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

    if col_name == "Semester":
        gz_sem, gz_ncrf = _parse_semester_and_ncrf(gz_s)
        gs_sem, gs_ncrf = _parse_semester_and_ncrf(gs_s)
        if gz_sem and gz_sem == gs_sem:
<<<<<<< HEAD
            if gz_ncrf != gs_ncrf:
                return (
                    "MISMATCH",
                    f"NCrF Level mismatch: Gazette='{gz_ncrf or 'Missing'}' vs Grade Sheet='{gs_ncrf or 'Missing'}'.",
=======
            if gz_ncrf and gs_ncrf and gz_ncrf != gs_ncrf:
                return (
                    "MISMATCH",
                    f"NCrF Level mismatch: Gazette='NCrF Level {gz_ncrf}' vs Grade Sheet='NCrF Level {gs_ncrf}'.",
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
                )
            note = f"Accepted SVKM format difference: Label wording differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
            return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
        return "MISMATCH", f"Semester mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

    if col_name == "Academic Year":
        if _norm_academic_year(gz_s) == _norm_academic_year(gs_s):
            return "MATCH", ""
        return "MISMATCH", f"Academic Year mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

    if col_name == "Exam Session":
        if _norm_exam_session(gz_s) == _norm_exam_session(gs_s) and _norm_exam_session(gz_s):
            note = f"Accepted SVKM format difference: Exam session wording differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
            return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
        return "MISMATCH", f"Exam Session mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

<<<<<<< HEAD
    if col_name == "Result Declared Date":
        if _is_blank_token(gz_s) and _is_blank_token(gs_s):
            return "MATCH", ""
        gz_iso = _norm_date_iso(gz_s)
        gs_iso = _norm_date_iso(gs_s)
        if gz_iso and gs_iso and gz_iso == gs_iso:
            if strict_literal_mode:
                return "MISMATCH", f"Date format differs: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."
            return "MATCH", ""
        return "MISMATCH", f"Result Declared Date mismatch: Gazette='{gz_s or 'Blank'}' vs Grade Sheet='{gs_s or 'Blank'}'."

    # 5. Course Title (Case-insensitive match, plus punctuation/hyphen-only accepted diff)
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    if sub_suffix == "Course Title":
        if gz_s.upper() == gs_s.upper() and gz_s != "":
            return "MATCH", ""
        if _norm_title_alnum(gz_s) and _norm_title_alnum(gz_s) == _norm_title_alnum(gs_s):
            note = f"Accepted SVKM format difference: Punctuation/hyphenation differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
            return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
        return "MISMATCH", f"Course Title mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

<<<<<<< HEAD
    # 6. Result Status / Remark
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    if col_name == "Result Status":
        gz_st, gz_dol = _norm_status(gz_s)
        gs_st, gs_dol = _norm_status(gs_s)
        if gz_st == gs_st and gz_st != "":
            if gz_dol != gs_dol:
                note = f"Accepted SVKM format difference: Lower-semester marker differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
                return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
            return "MATCH", ""
        return "MISMATCH", f"Result Status mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

<<<<<<< HEAD
    # 7. Grade fields
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    if sub_suffix == "Grade" or col_name in ("Sem Grade", "Final Grade"):
        if _is_blank_token(gz_s) and _is_blank_token(gs_s):
            return "MATCH", ""
        gz_base, gz_flags = normalize_grade_token(gz_s)
        gs_base, gs_flags = normalize_grade_token(gs_s)
        if gz_base == gs_base and gz_base != "":
            if gz_flags != gs_flags:
                note = f"Accepted SVKM format difference: Grade symbol marker differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
                return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
            return "MATCH", ""
        return "MISMATCH", f"Grade mismatch: Gazette='{gz_s or 'Blank'}' vs Grade Sheet='{gs_s or 'Blank'}'."

    if col_name in ("Total Marks Obt.", "Max Total Marks"):
        is_unsuccessful = (
            "UNSUCCESSFUL" in gz_result_status.upper()
            or "UNSUCCESSFUL" in gs_result_status.upper()
        )
        if is_unsuccessful and _is_blank_token(gs_s) and not _is_blank_token(gz_s):
            note = (
                f"Accepted SVKM format difference: Unsuccessful Grade Sheets print '--' for {col_name}, "
                f"while Result Gazette prints '{gz_s}'."
            )
            return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note

    gz_num = _parse_numeric_or_special(gz_s)
    gs_num = _parse_numeric_or_special(gs_s)

    if gz_num["is_blank"] and gs_num["is_blank"]:
        return "MATCH", ""

    if gz_num["is_absent"] and gs_num["is_absent"]:
        return "MATCH", ""

    if gz_num["is_nv"] and gs_num["is_nv"]:
        return "MATCH", ""

    if gz_num["decimal"] is not None and gs_num["decimal"] is not None:
        if gz_num["decimal"] == gs_num["decimal"]:
            marker_diff = (
                gz_num["has_carry"] != gs_num["has_carry"]
                or gz_num["has_hash"] != gs_num["has_hash"]
                or gz_num["has_reval"] != gs_num["has_reval"]
                or gz_num["has_grace"] != gs_num["has_grace"]
            )
            zero_pad_diff = (
                re.fullmatch(r"0\d+", gz_s) or re.fullmatch(r"0\d+", gs_s)
            ) and gz_s != gs_s
            if marker_diff:
                note = f"Accepted SVKM format difference: Numeric value matches ({gz_num['decimal']}), notation differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
                return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
            if zero_pad_diff:
                note = f"Accepted SVKM format difference: Leading-zero formatting (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
                return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
            return "MATCH", ""

    return "MISMATCH", f"Value mismatch: Gazette='{gz_s or 'Blank'}' vs Grade Sheet='{gs_s or 'Blank'}'."


_SCALAR_COMMON_FIELDS = (
    "SAP No", "Roll No", "PRN No", "Candidate Full Name", "Gender",
    "Programme", "Semester", "Academic Year", "Exam Session", "Result Declared Date",
    "Total Marks Obt.", "Max Total Marks", "Percentage",
    "Sem Credits Earned", "SGPA", "Sem Grade", "Result Status",
)
_CONSOLIDATED_FIELDS = ("Total Credits Earned", "CGPA", "Final Grade", "Overall Percentage")
_SUBJECT_FIELD_MAP = (
    ("Code", "Subject Code"),
    ("Course Title", "Course Title"),
    ("Credits", "Credits"),
    ("CA/IA Max", "CA Max"),
    ("CA/IA Marks", "CA Marks"),
    ("ESE/TH Max", "ESE Max"),
    ("ESE/TH Marks", "ESE Marks"),
    ("Total Marks", "Total Marks"),
    ("Grade", "Grade"),
)


def _populate_student_fields(
    out_dict: dict[str, Any],
    rec: dict[str, Any],
    id_col_name: str,
    sorted_hist_cols: list[str],
    has_consolidated: bool,
) -> None:
    fields = _SCALAR_COMMON_FIELDS + (_CONSOLIDATED_FIELDS if has_consolidated else ())
    for f in fields:
        out_dict[f] = rec.get(f, "")
    out_dict[id_col_name] = rec.get("APAAR ID", "")
    for hk in sorted_hist_cols:
        out_dict[hk] = rec.get("Semester History", {}).get(hk, "")


def _populate_unmatched_subjects(out_dict: dict[str, Any], rec: dict[str, Any]) -> None:
    for idx_s, sub in enumerate(rec["Subjects"], start=1):
        for col_sfx, src_key in _SUBJECT_FIELD_MAP:
            out_dict[f"Sub{idx_s} {col_sfx}"] = sub.get(src_key, "")


def align_and_verify_cohort(
    cohort: dict[str, Any],
    strict_literal_mode: bool = False,
<<<<<<< HEAD
    strict_female_slash: bool = True,
=======
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    run_internal_audit: bool = True,
) -> dict[str, Any]:
    """
    Overlay Reval Gazettes (if any), align Gazette and Grade Sheet records 1-to-1,
<<<<<<< HEAD
    verify every cell, run non-destructive math & grading-scale audit, and compile
    aligned DataFrames + audit reports + Excel highlight maps.
=======
    verify every cell, run non-destructive math audit, and compile aligned DataFrames.
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    """
    rg_bundle = cohort["rg_bundle"]
    rv_bundles = cohort["rv_bundles"]
    gs_profiles = cohort["gs_profiles"]
    all_warnings = list(cohort.get("all_warnings", []))
    has_reval = bool(rv_bundles)

    eff_gz_students, reval_updates_map, reval_changes, df_raw_rv = apply_reval_overlay(
        rg_bundle, rv_bundles
    )

    gs_students: dict[str, dict[str, Any]] = {}
    gs_ordered_keys: list[str] = []
    for prof in gs_profiles:
        rec = _gradesheet_profile_to_rec(prof)
        s_key = _norm_student_key(rec["SAP No"], rec["PRN No"], rec["Roll No"])
        if not s_key:
            continue
        if s_key in gs_students:
            all_warnings.append(
                {
                    "Document Role": "Grade Sheet",
                    "Source File": rec.get("Source File", ""),
                    "Page No": rec.get("Page No", 0),
                    "SAP No": rec.get("SAP No", ""),
                    "Student Name": rec.get("Candidate Full Name", ""),
                    "Warning Type": "Duplicate SAP Across Grade Sheet Files",
                    "Details": f"SAP No {rec.get('SAP No')} appeared in multiple uploaded Grade Sheet files; latest file used.",
                }
            )
        else:
            gs_ordered_keys.append(s_key)
        gs_students[s_key] = rec

    all_keys = list(eff_gz_students.keys()) + [k for k in gs_ordered_keys if k not in eff_gz_students]

    max_subs = 0
    all_hist_cols_set = set()
    has_consolidated = False
    for k in all_keys:
        gz_r = eff_gz_students.get(k)
        gs_r = gs_students.get(k)
        gz_codes = [s["Subject Code"] for s in gz_r["Subjects"]] if gz_r else []
        gs_codes = [s["Subject Code"] for s in gs_r["Subjects"]] if gs_r else []
        union_count = len(gz_codes) + sum(1 for c in gs_codes if c not in set(gz_codes))
        max_subs = max(max_subs, union_count)

        for r_obj in (gz_r, gs_r):
            if not r_obj:
                continue
            if any(r_obj.get(fc) for fc in _CONSOLIDATED_FIELDS):
                has_consolidated = True
            all_hist_cols_set.update(r_obj.get("Semester History", {}).keys())

    def _hist_sort_key(col_name: str) -> tuple[int, str]:
        m = re.match(r"^Sem\s+([IVXLCDM\d]+)\s+(.*)$", col_name)
        if m:
            return (sem_rank(m.group(1)), m.group(2))
        return (99, col_name)

    sorted_hist_cols = sorted(all_hist_cols_set, key=_hist_sort_key)
    id_col_name = rg_bundle["id_label"]

    shared_cols = [
        "Match Status",
        "Record Source",
        "SAP No",
        "Roll No",
        "PRN No",
        "Candidate Full Name",
        "Gender",
        id_col_name,
        "Programme",
        "Semester",
        "Academic Year",
        "Exam Session",
        "Result Declared Date",
    ]
    for i in range(1, max_subs + 1):
        shared_cols.extend(
            [
                f"Sub{i} Code",
                f"Sub{i} Course Title",
                f"Sub{i} Credits",
                f"Sub{i} CA/IA Max",
                f"Sub{i} CA/IA Marks",
                f"Sub{i} ESE/TH Max",
                f"Sub{i} ESE/TH Marks",
                f"Sub{i} Total Marks",
                f"Sub{i} Grade",
            ]
        )
    shared_cols.extend(
        [
            "Total Marks Obt.",
            "Max Total Marks",
            "Percentage",
            "Sem Credits Earned",
            "SGPA",
            "Sem Grade",
            "Result Status",
        ]
    )
    if has_consolidated:
        shared_cols.extend(sorted_hist_cols)
        shared_cols.extend(list(_CONSOLIDATED_FIELDS))
    shared_cols.append("Mismatched Fields")

    NON_COMPARED_COLS = {"Match Status", "Record Source", "Mismatched Fields"}

    gz_rows = []
    gs_rows = []
    mismatch_cells: set[tuple[int, str]] = set()
    gz_comments: dict[tuple[int, str], list[str]] = defaultdict(list)
    gs_comments: dict[tuple[int, str], list[str]] = defaultdict(list)
    reval_updated_cells: set[tuple[int, str]] = set()
    report_rows: list[dict[str, Any]] = []
    field_mismatch_counts: Counter = Counter()
    accepted_diff_count = 0
    matched_students_count = 0
    clean_students_count = 0
    mismatched_students_count = 0
    only_gz_count = 0
    only_gs_count = 0

    for row_idx, s_key in enumerate(all_keys):
        gz_r = eff_gz_students.get(s_key)
        gs_r = gs_students.get(s_key)

        gz_out = {c: "" for c in shared_cols}
        gs_out = {c: "" for c in shared_cols}

        rep_sap = (gz_r or gs_r)["SAP No"]
        rep_roll = (gz_r or gs_r)["Roll No"]
        rep_name = (gz_r or gs_r)["Candidate Full Name"]
        rep_src = gz_r["Gazette Source"] if gz_r else "Missing in Gazette"

        if bool(gz_r) != bool(gs_r):
            only_in_gz = gz_r is not None
            status_label = "Only in Gazette" if only_in_gz else "Only in Grade Sheet"
            missing_label = "Missing in Grade Sheet" if only_in_gz else "Missing in Gazette"

            if only_in_gz:
                only_gz_count += 1
                gz_out["Record Source"] = gz_r["Gazette Source"]
                gs_out["Record Source"] = missing_label
                _populate_student_fields(gz_out, gz_r, id_col_name, sorted_hist_cols, has_consolidated)
                _populate_unmatched_subjects(gz_out, gz_r)
                msg = f"Student {rep_sap} ({rep_name}) exists in {rep_src} but was not found in uploaded Grade Sheet(s)."
                desc = f"Student {rep_sap} found in Gazette but missing in Grade Sheet."
            else:
                only_gs_count += 1
                gz_out["Record Source"] = missing_label
                gs_out["Record Source"] = f"Grade Sheet ({gs_r['Source File']})"
                _populate_student_fields(gs_out, gs_r, id_col_name, sorted_hist_cols, has_consolidated)
                _populate_unmatched_subjects(gs_out, gs_r)
                msg = f"Student {rep_sap} ({rep_name}) exists in Grade Sheet but was not found in Result/Reval Gazette(s)."
                desc = f"Student {rep_sap} found in Grade Sheet but missing in Gazette."

            gz_out["Match Status"] = status_label
            gs_out["Match Status"] = status_label
            gz_out["Mismatched Fields"] = missing_label
            gs_out["Mismatched Fields"] = missing_label

            for id_c in ("Match Status", "SAP No", "Roll No", "Candidate Full Name", "Mismatched Fields"):
                mismatch_cells.add((row_idx, id_c))
                gz_comments[(row_idx, id_c)].append(msg)
                gs_comments[(row_idx, id_c)].append(msg)

            report_rows.append(
                {
                    "SAP No": rep_sap,
                    "Roll No": rep_roll,
                    "Candidate Full Name": rep_name,
                    "Gazette Source": rep_src if only_in_gz else "Missing",
                    "Subject Code": "-",
                    "Field Name": "Student Record",
                    "Result Gazette Value": "Present" if only_in_gz else "Missing",
                    "Reval Gazette Value": ("Present" if "Reval" in rep_src else "-") if only_in_gz else "-",
                    "Effective Gazette Value": "Present" if only_in_gz else "Missing",
                    "Grade Sheet Value": "Missing" if only_in_gz else "Present",
                    "Discrepancy Type": "Missing Student",
                    "Description": desc,
                    "Severity": "Critical",
                }
            )
            field_mismatch_counts["Missing Student"] += 1
            gz_rows.append(gz_out)
            gs_rows.append(gs_out)
            continue

        matched_students_count += 1
        gz_out["Record Source"] = gz_r["Gazette Source"]
        gs_out["Record Source"] = "Grade Sheet"
        _populate_student_fields(gz_out, gz_r, id_col_name, sorted_hist_cols, has_consolidated)
        _populate_student_fields(gs_out, gs_r, id_col_name, sorted_hist_cols, has_consolidated)

        gs_sub_by_code = {s["Subject Code"]: dict(s) for s in gs_r["Subjects"]}
        aligned_pairs: list[tuple[dict[str, str] | None, dict[str, str] | None]] = []
        for gz_sub in gz_r["Subjects"]:
            code = gz_sub["Subject Code"]
            matched_gs = gs_sub_by_code.pop(code, None)
            aligned_pairs.append((gz_sub, matched_gs))
        for leftover_gs in gs_sub_by_code.values():
            aligned_pairs.append((None, leftover_gs))

        slot_reval_key_map: dict[str, str] = {}
        for idx_s, (gz_sub, gs_sub) in enumerate(aligned_pairs, start=1):
            sub_code = (gz_sub or gs_sub)["Subject Code"]
            for col_sfx, src_key in _SUBJECT_FIELD_MAP:
                col_n = f"Sub{idx_s} {col_sfx}"
                gz_out[col_n] = gz_sub.get(src_key, "") if gz_sub else ""
                gs_out[col_n] = gs_sub.get(src_key, "") if gs_sub else ""
                slot_reval_key_map[col_n] = f"{sub_code} {src_key}"

        student_mismatches = []
        student_accepted_notes = []

        for col_n in shared_cols:
            if col_n in NON_COMPARED_COLS:
                continue

            gz_v = gz_out[col_n]
            gs_v = gs_out[col_n]

            rev_lookup_key = slot_reval_key_map.get(col_n, col_n)
            reval_delta = reval_updates_map.get((s_key, rev_lookup_key))
            if reval_delta:
                reval_updated_cells.add((row_idx, col_n))
                pre_rv, post_rv = reval_delta
                gz_comments[(row_idx, col_n)].append(
                    f"Updated by Reval Gazette: Pre-Reval='{pre_rv or 'Blank'}' -> Reval='{post_rv or 'Blank'}'."
                )

            status, note = _compare_values(
                col_n,
                gz_v,
                gs_v,
                strict_literal_mode=strict_literal_mode,
                strict_female_slash=strict_female_slash,
                gz_result_status=gz_r.get("Result Status", ""),
                gs_result_status=gs_r.get("Result Status", ""),
            )

            if status == "MISMATCH":
                mismatch_cells.add((row_idx, col_n))
                student_mismatches.append(col_n)
                gz_comments[(row_idx, col_n)].append(note)
                gs_comments[(row_idx, col_n)].append(note)

                m_sub = re.match(r"^(Sub\d+)\s+(.*)$", col_n)
                sub_code_rep = gz_out.get(f"{m_sub.group(1)} Code") or gs_out.get(f"{m_sub.group(1)} Code") if m_sub else "-"
                field_cat = m_sub.group(2) if m_sub else col_n
                field_mismatch_counts[field_cat] += 1

                pre_rv_val = reval_delta[0] if reval_delta else gz_v
                rv_val_str = reval_delta[1] if reval_delta else ("No change" if has_reval else "-")
                report_rows.append(
                    {
                        "SAP No": rep_sap,
                        "Roll No": rep_roll,
                        "Candidate Full Name": rep_name,
                        "Gazette Source": rep_src,
                        "Subject Code": sub_code_rep,
                        "Field Name": col_n,
                        "Result Gazette Value": pre_rv_val or "Blank",
                        "Reval Gazette Value": rv_val_str,
                        "Effective Gazette Value": gz_v or "Blank",
                        "Grade Sheet Value": gs_v or "Blank",
                        "Discrepancy Type": "Missing Subject" if (not gz_v or not gs_v) and m_sub and m_sub.group(2) == "Code" else "Value Mismatch",
                        "Description": note,
                        "Severity": "Critical",
                    }
                )
            elif status == "ACCEPTED_DIFF":
                accepted_diff_count += 1
                student_accepted_notes.append(f"{col_n}: {note}")
                gz_comments[(row_idx, col_n)].append(note)
                gs_comments[(row_idx, col_n)].append(note)

        if student_mismatches:
            mismatched_students_count += 1
            gz_out["Match Status"] = "Mismatch Found"
            gs_out["Match Status"] = "Mismatch Found"
            mismatch_str = ", ".join(student_mismatches)
            gz_out["Mismatched Fields"] = mismatch_str
            gs_out["Mismatched Fields"] = mismatch_str
            mismatch_cells.add((row_idx, "Match Status"))
            mismatch_cells.add((row_idx, "Mismatched Fields"))
        else:
            clean_students_count += 1
            gz_out["Match Status"] = "Matched"
            gs_out["Match Status"] = "Matched"
            note_str = "Verified Match"
            if student_accepted_notes:
                note_str = f"Verified Match ({len(student_accepted_notes)} accepted format note(s))"
                gz_comments[(row_idx, "Mismatched Fields")].extend(student_accepted_notes)
                gs_comments[(row_idx, "Mismatched Fields")].extend(student_accepted_notes)
            gz_out["Mismatched Fields"] = note_str
            gs_out["Mismatched Fields"] = note_str

        if has_reval and reval_changes:
            for ch in reval_changes:
                if ch["SAP No"] != rep_sap:
                    continue
                target_field = ch["Field"]
                matched_col = target_field
                if ch["Subject Code"] not in ("Overall", "History"):
                    sub_prefix = next(
                        (
                            f"Sub{idx_i}"
                            for idx_i in range(1, max_subs + 1)
                            if gz_out.get(f"Sub{idx_i} Code") == ch["Subject Code"]
                        ),
                        None,
                    )
                    if sub_prefix:
                        suffix_map = {
                            "CA Marks": "CA/IA Marks",
                            "ESE Marks": "ESE/TH Marks",
                            "CA Max": "CA/IA Max",
                            "ESE Max": "ESE/TH Max",
                            "Total Marks": "Total Marks",
                            "Grade": "Grade",
                            "Credits": "Credits",
                        }
                        raw_sfx = target_field.split(" ", 1)[1] if " " in target_field else target_field
                        matched_col = f"{sub_prefix} {suffix_map.get(raw_sfx, raw_sfx)}"
                if matched_col in gs_out:
                    ch["Grade Sheet Value"] = gs_out[matched_col] or "Blank"
                    ch["Grade Sheet Matches Reval?"] = "No" if (row_idx, matched_col) in mismatch_cells else "Yes"
                else:
                    ch["Grade Sheet Value"] = "N/A (Gazette only)"
                    ch["Grade Sheet Matches Reval?"] = "N/A"

        gz_rows.append(gz_out)
        gs_rows.append(gs_out)

    df_gz_aligned = pd.DataFrame(gz_rows, columns=shared_cols)
    df_gs_aligned = pd.DataFrame(gs_rows, columns=shared_cols)
    df_report = pd.DataFrame(
        report_rows,
        columns=[
            "SAP No", "Roll No", "Candidate Full Name", "Gazette Source",
            "Subject Code", "Field Name", "Result Gazette Value",
            "Reval Gazette Value", "Effective Gazette Value", "Grade Sheet Value",
            "Discrepancy Type", "Description", "Severity",
        ],
    )
    if not has_reval and not df_report.empty:
        df_report = df_report.drop(columns=["Reval Gazette Value", "Effective Gazette Value"])

<<<<<<< HEAD
    df_math_audit = (
        run_math_invariant_audit(eff_gz_students, gs_students, grading_scale=rg_bundle.get("grading_scale"))
        if run_internal_audit
        else pd.DataFrame()
    )
    df_warnings = pd.DataFrame(
        all_warnings,
        columns=["Document Role", "Source File", "Page No", "SAP No", "Student Name", "Warning Type", "Details"],
    )
=======
    df_math_audit = run_math_invariant_audit(eff_gz_students, gs_students) if run_internal_audit else pd.DataFrame()
    df_warnings = pd.DataFrame(
        all_warnings,
        columns=["Document Role", "Source File", "Page No", "SAP No", "Student Name", "Warning Type", "Details"],
    )
>>>>>>> 2bc53698978d020514d714130945b01649296cb7

    total_students = len(all_keys)
    total_mismatched_cells = len({(r, c) for r, c in mismatch_cells if c not in NON_COMPARED_COLS})
    match_rate = (
        round((clean_students_count / matched_students_count) * 100.0, 2)
        if matched_students_count > 0
        else 0.0
    )

    summary_rows = [
        {"Metric": "Verification Run Date", "Value": datetime.now().strftime("%d-%m-%Y %H:%M")},
        {"Metric": "Result Gazette File", "Value": rg_bundle["filename"]},
        {"Metric": "Reval Gazette File(s)", "Value": ", ".join(rv["filename"] for rv in rv_bundles) if rv_bundles else "None Uploaded"},
        {"Metric": "Grade Sheet File(s)", "Value": ", ".join(cohort["gs_files"]) if cohort["gs_files"] else "None"},
        {"Metric": "Total Students in Result Gazette", "Value": len(rg_bundle["df_result"])},
        {"Metric": "Total Reval Gazette Updates Applied", "Value": len(reval_changes)},
        {"Metric": "Total Students in Grade Sheet(s)", "Value": len(gs_students)},
        {"Metric": "Matched Students (Present in Both)", "Value": matched_students_count},
        {"Metric": "Students 100% Verified Clean", "Value": clean_students_count},
        {"Metric": "Students with Mismatches", "Value": mismatched_students_count},
        {"Metric": "Students Only in Gazette", "Value": only_gz_count},
        {"Metric": "Students Only in Grade Sheet", "Value": only_gs_count},
        {"Metric": "Total Mismatched Cells", "Value": total_mismatched_cells},
<<<<<<< HEAD
        {"Metric": "Math / Grading-Scale Anomalies", "Value": len(df_math_audit)},
=======
        {"Metric": "Math / Invariant Anomalies", "Value": len(df_math_audit)},
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        {"Metric": "Parse & Ingestion Warnings", "Value": len(df_warnings)},
        {"Metric": "Accepted SVKM Format Notes (With Comments)", "Value": accepted_diff_count},
        {"Metric": "Verification Match Rate (%)", "Value": f"{match_rate:.2f}%"},
    ]
    df_summary = pd.DataFrame(summary_rows)

    field_summary_rows = [
        {"Field Category": k, "Mismatch Count": v}
        for k, v in sorted(field_mismatch_counts.items(), key=lambda x: (-x[1], x[0]))
    ]
    if not field_summary_rows:
        field_summary_rows.append({"Field Category": "No Mismatches Found", "Mismatch Count": 0})
    df_field_summary = pd.DataFrame(field_summary_rows)
    df_reval_log = pd.DataFrame(reval_changes) if reval_changes else pd.DataFrame()

    raw_gs_rows = []
    for p in gs_profiles:
        row_d = {
            "Source File": p.get("Source File", ""),
            "Page No": p.get("Page No", ""),
            "SAP No": p.get("SAP No", ""),
            "Roll No": p.get("Roll No", ""),
            "Uni PRN": p.get("Uni PRN", ""),
            "Candidate Full Name": p.get("Printed Name") or p.get("Candidate Full Name", ""),
            "Gender": p.get("Gender", ""),
            "APAAR ID": p.get("APAAR ID", ""),
            "Programme": p.get("Programme", ""),
            "Year & Semester": p.get("Year & Semester", ""),
            "Academic Year": p.get("Academic Year", ""),
            "Exam Session": p.get("Exam Session", ""),
            "Result Declared Date": p.get("Result Declared Date", ""),
        }
        for i_s, sub in enumerate(p.get("Subjects", []), start=1):
            row_d[f"Sub{i_s} Code"] = sub.get("Subject Code", "")
            row_d[f"Sub{i_s} Title"] = sub.get("Course Title", "")
            if sub.get("Category"):
                row_d[f"Sub{i_s} Category"] = sub.get("Category", "")
            row_d[f"Sub{i_s} Credits"] = sub.get("Credits", "")
            row_d[f"Sub{i_s} CA Marks"] = sub.get("CA Marks Raw") or sub.get("CA Marks", "")
            row_d[f"Sub{i_s} ESE Marks"] = sub.get("ESE Marks Raw") or sub.get("ESE Marks", "")
            row_d[f"Sub{i_s} Total Marks"] = sub.get("Total Marks Raw") or sub.get("Total Marks", "")
            row_d[f"Sub{i_s} Grade"] = sub.get("Grade Raw") or sub.get("Grade", "")
        row_d.update(
            {
                "Marks Obtained": p.get("Marks Obtained", ""),
                "Max Marks": p.get("Max Total Marks", ""),
                "Percentage": p.get("Percentage", ""),
                "Sem Credits Earned": p.get("Sem Credits Earned", ""),
                "SGPA": p.get("SGPA", ""),
                "Sem Grade": p.get("Sem Grade", ""),
                "Result Remark": p.get("Result Remark", ""),
            }
        )
        raw_gs_rows.append(row_d)
    df_raw_gs = pd.DataFrame(raw_gs_rows)

    df_suite_internal_audit = pd.DataFrame()
    if run_internal_audit and _suite_verify_and_audit_results is not None and not rg_bundle["df_result"].empty and not rg_bundle["df_p2"].empty:
        try:
            _, df_suite_internal_audit, _, _, _, _ = _suite_verify_and_audit_results(
                rg_bundle["df_result"], rg_bundle["df_p2"]
            )
        except Exception:
            df_suite_internal_audit = pd.DataFrame()

    return {
        "cohort_name": cohort["cohort_name"],
        "has_reval": has_reval,
        "df_gz_aligned": df_gz_aligned,
        "df_gs_aligned": df_gs_aligned,
        "mismatch_cells": mismatch_cells,
        "gz_comments": dict(gz_comments),
        "gs_comments": dict(gs_comments),
        "reval_updated_cells": reval_updated_cells,
        "df_report": df_report,
        "df_summary": df_summary,
        "df_field_summary": df_field_summary,
        "df_reval_log": df_reval_log,
        "df_math_audit": df_math_audit,
        "df_warnings": df_warnings,
        "df_raw_gz": rg_bundle["df_result"],
        "df_raw_rv": df_raw_rv,
        "df_raw_gs": df_raw_gs,
        "df_p1": rg_bundle["df_p1"],
        "df_p2": rg_bundle["df_p2"],
        "df_internal_audit": df_suite_internal_audit,
        "stats": {
            "total_students": total_students,
            "matched": matched_students_count,
            "clean": clean_students_count,
            "mismatched_students": mismatched_students_count,
            "only_gz": only_gz_count,
            "only_gs": only_gs_count,
            "mismatched_cells": total_mismatched_cells,
            "reval_updates": len(reval_changes),
            "accepted_notes": accepted_diff_count,
            "math_issues": len(df_math_audit),
            "warnings": len(df_warnings),
            "match_rate": match_rate,
        },
    }


# ==============================================================================
# SECTION 6: STYLED EXCEL EXPORTER (PASTEL BANDS + RED/YELLOW MISMATCHES)
# ==============================================================================

_ALIGNED_NUMERIC_COL_RE = re.compile(
    r"^(Sub\d+ (Credits|CA/IA Max|CA/IA Marks|ESE/TH Max|ESE/TH Marks|Total Marks)"
    r"|Sem\s+[IVXLCDM\d]+\s+(Credits|SGPA)"
    r"|Total Marks Obt\.|Max Total Marks|Percentage|Sem Credits Earned|SGPA"
    r"|Total Credits Earned|CGPA|Overall Percentage)$"
)
_ALIGNED_DECIMAL_COL_RE = re.compile(r"(SGPA|CGPA|Percentage|Credits)$")


def _coerce_aligned_numeric_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """Convert purely numeric mark/SGPA strings to int/float while keeping IDs as text."""
    out = df.copy()
    for c in out.columns:
        c_str = str(c)
        if c_str in _TEXT_ID_COLS:
            out[c] = out[c].map(lambda v: "" if pd.isna(v) else str(v)).astype(object)
            continue
        if not _ALIGNED_NUMERIC_COL_RE.match(c_str):
            continue
        keep_decimal = bool(_ALIGNED_DECIMAL_COL_RE.search(c_str))

        def _conv(v: Any, keep_decimal: bool = keep_decimal) -> Any:
            if isinstance(v, bool):
                return v
            if isinstance(v, str):
                t = v.strip().replace("%", "")
                if re.fullmatch(r"0\d+", t):
                    return v
                if re.fullmatch(r"\d+", t):
                    return int(t)
                if re.fullmatch(r"\d+\.\d+", t):
                    return float(t)
                return v
            if isinstance(v, float) and v.is_integer() and not keep_decimal:
                return int(v)
            return v

        out[c] = out[c].map(_conv).astype(object)
    return out


def _write_aligned_comparison_sheet(
    writer: pd.ExcelWriter,
    sheet_name: str,
    df: pd.DataFrame,
    mismatch_cells: set[tuple[int, str]],
    comments_map: dict[tuple[int, str], list[str]],
    reval_updated_cells: set[tuple[int, str]],
) -> None:
    """
    Write `Result_Gazette_Data` or `Grade_Sheet_Data` with 2-row merged pastel headers,
    hidden gridlines, frozen headers, text-formatted IDs, Red-fill + Bold-Yellow-text
    mismatch highlighting, and Excel hover comments.
    """
    df_write = _coerce_aligned_numeric_for_excel(df)
    df_write.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
    ws = writer.sheets[sheet_name]
    ws.views.sheetView[0].showGridLines = False

    thin_side = Side(style="thin", color="D9D9D9")
    thick_right_side = Side(style="medium", color="5B7B9A")

    fill_id_hdr = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_marks_hdr = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_final_hdr = PatternFill(start_color="D0E0E3", end_color="D0E0E3", fill_type="solid")
    fill_audit_hdr = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fill_reval_ok = PatternFill(start_color="E8F8F5", end_color="E8F8F5", fill_type="solid")
    fill_fail = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
    fill_ok_badge = PatternFill(start_color="E9F7EF", end_color="E9F7EF", fill_type="solid")
    fill_mismatch = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    font_header = Font(name="Calibri", size=11, bold=True, color="1F2937")
    font_sub_header = Font(name="Calibri", size=11, bold=True, color="1F2937")
    font_normal = Font(name="Calibri", size=11, color="000000")
    font_fail = Font(name="Calibri", size=11, color="9C0006")
    font_ok_badge = Font(name="Calibri", size=11, bold=True, color="145A32")
    font_mismatch = Font(name="Calibri", size=11, bold=True, color="FFFF00")

    cols_list = list(df.columns)
    col_index_map = {c: i + 1 for i, c in enumerate(cols_list)}
    name_col_idx = col_index_map.get("Candidate Full Name", 6)
    ws.freeze_panes = f"{get_column_letter(name_col_idx + 1)}3"

    _, header_spans = _compute_header_groups(cols_list)
    subject_end_cols = {sp["end_col"] for sp in header_spans if sp["group_type"] == "subject"}
    if "Result Declared Date" in col_index_map:
        subject_end_cols.add(col_index_map["Result Declared Date"])
    elif "Exam Session" in col_index_map:
        subject_end_cols.add(col_index_map["Exam Session"])
    if "Result Status" in col_index_map:
        subject_end_cols.add(col_index_map["Result Status"])

    subject_nums = [sp["group_key"] for sp in header_spans if sp["group_type"] == "subject"]
    pastel_fills = {
        num: PatternFill(start_color=hx, end_color=hx, fill_type="solid")
        for num, hx in zip(subject_nums, generate_pastel_palette(len(subject_nums)))
    }

    summary_cols = {
        "Total Marks Obt.", "Max Total Marks", "Percentage",
        "Sem Credits Earned", "SGPA", "Sem Grade", "Result Status",
        "Total Credits Earned", "CGPA", "Final Grade", "Overall Percentage",
    }

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 28

    for sp in header_spans:
        c1, c2 = sp["start_col"], sp["end_col"]
        if sp["group_type"] == "subject":
            sub_fill = pastel_fills.get(sp["group_key"], fill_id_hdr)
            if c1 != c2:
                ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
            ws.cell(row=1, column=c1).value = sp["group_label"]
            for it in sp["items"]:
                ci = it["col_idx"]
                ws.cell(row=2, column=ci).value = it["sub_label"]
                r_side = thick_right_side if ci in subject_end_cols else thin_side
                for r_h in (1, 2):
                    hc = ws.cell(row=r_h, column=ci)
                    hc.fill = sub_fill
                    hc.font = font_sub_header
                    hc.border = Border(
                        left=thin_side,
                        right=r_side if (r_h == 2 or ci == c2) else thin_side,
                        top=thin_side,
                        bottom=thin_side,
                    )
                    hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            col_name = sp["group_label"]
            ws.merge_cells(start_row=1, start_column=c1, end_row=2, end_column=c1)
            ws.cell(row=1, column=c1).value = col_name
            if col_name in ("Match Status", "Mismatched Fields"):
                hdr_fill = fill_audit_hdr
            elif col_name in _CONSOLIDATED_FIELDS:
                hdr_fill = fill_final_hdr
            elif col_name in summary_cols or re.match(r"^Sem\s+", col_name):
                hdr_fill = fill_marks_hdr
            else:
                hdr_fill = fill_id_hdr

            r_side = thick_right_side if c1 in subject_end_cols else thin_side
            for r_h in (1, 2):
                hc = ws.cell(row=r_h, column=c1)
                hc.fill = hdr_fill
                hc.font = font_header
                hc.border = Border(left=thin_side, right=r_side, top=thin_side, bottom=thin_side)
                hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_idx in range(3, ws.max_row + 1):
        df_idx = row_idx - 3
        for col_idx, col_name in enumerate(cols_list, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            r_side = thick_right_side if col_idx in subject_end_cols else thin_side
            cell.border = Border(left=thin_side, right=r_side, top=thin_side, bottom=thin_side)

            is_left = (
                col_name in ("Candidate Full Name", "Programme", "Mismatched Fields", "Record Source")
                or "Course Title" in col_name
            )
            cell.alignment = Alignment(
                vertical="center",
                horizontal="left" if is_left else "center",
                wrap_text=True,
            )

            if col_name in _TEXT_ID_COLS:
                cell.number_format = "@"
            elif isinstance(cell.value, float) and _ALIGNED_DECIMAL_COL_RE.search(col_name):
                cell.number_format = "0.00"

            val_str = _cell_text(cell.value)
            is_mismatch = (df_idx, col_name) in mismatch_cells

            if is_mismatch:
                cell.fill = fill_mismatch
                cell.font = font_mismatch
            elif col_name == "Match Status" and val_str == "Matched":
                cell.fill = fill_ok_badge
                cell.font = font_ok_badge
            elif sheet_name == "Result_Gazette_Data" and (df_idx, col_name) in reval_updated_cells:
                cell.fill = fill_reval_ok
                cell.font = font_normal
            elif (col_name.endswith(" Grade") and val_str == "F") or (col_name == "Result Status" and "UNSUCCESSFUL" in val_str.upper()):
                cell.fill = fill_fail
                cell.font = font_fail
            else:
                cell.font = font_normal

            notes = comments_map.get((df_idx, col_name))
            if notes:
                comment_txt = "\n".join(notes)
                line_est = sum(max(1, (len(n) // 45) + 1) for n in notes)
                cell.comment = Comment(
                    comment_txt,
                    "GradeSheet-Gazette Verifier",
                    width=360,
                    height=min(max(80, 22 * line_est), 320),
                )

    for col_idx in range(1, len(cols_list) + 1):
        max_len = max(
            (len(str(ws.cell(row=r_i, column=col_idx).value or "")) for r_i in range(2, ws.max_row + 1)),
            default=10,
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 11), 48)


def _style_flat_sheet(writer: pd.ExcelWriter, sheet_name: str, df: pd.DataFrame) -> None:
    """Apply pastel header styling, text-formatted IDs, hidden gridlines, frozen headers, and auto-widths."""
    df_out = df.copy()
    for c in df_out.columns:
        if str(c) in _TEXT_ID_COLS:
            df_out[c] = df_out[c].map(lambda v: "" if pd.isna(v) else str(v)).astype(object)

    df_out.to_excel(writer, sheet_name=sheet_name, index=False)
    ws = writer.sheets[sheet_name]
    ws.views.sheetView[0].showGridLines = False
    ws.freeze_panes = "A2"

    thin_side = Side(style="thin", color="D9D9D9")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    hdr_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="1F2937")
    crit_fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
    crit_font = Font(name="Calibri", size=11, bold=True, color="9C0006")
    ok_fill = PatternFill(start_color="E9F7EF", end_color="E9F7EF", fill_type="solid")
    ok_font = Font(name="Calibri", size=11, bold=True, color="145A32")

    cols = list(df_out.columns)
    ws.row_dimensions[1].height = 24
    for ci in range(1, len(cols) + 1):
        hc = ws.cell(row=1, column=ci)
        hc.fill = hdr_fill
        hc.font = hdr_font
        hc.border = thin_border
        hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    left_cols = {
        "Metric", "Description", "Details", "Field Category", "Candidate Full Name",
        "Field Name", "Value", "Course Title", "Warning Type", "Check",
    }
    for ri in range(2, ws.max_row + 1):
        for ci, cname in enumerate(cols, start=1):
            c = ws.cell(row=ri, column=ci)
            c.border = thin_border
            c.alignment = Alignment(
                vertical="center",
                horizontal="left" if cname in left_cols or "Title" in str(cname) else "center",
                wrap_text=True,
            )
            if str(cname) in _TEXT_ID_COLS:
                c.number_format = "@"
            v_str = _cell_text(c.value)
            if cname == "Severity" and v_str == "Critical":
                c.fill = crit_fill
                c.font = crit_font
            elif cname == "Grade Sheet Matches Reval?":
                c.fill = ok_fill if v_str == "Yes" else crit_fill
                c.font = ok_font if v_str == "Yes" else crit_font

    for ci in range(1, len(cols) + 1):
        max_len = max((len(str(ws.cell(row=ri, column=ci).value or "")) for ri in range(1, ws.max_row + 1)), default=10)
        ws.column_dimensions[get_column_letter(ci)].width = min(max(max_len + 4, 12), 58)


def save_verification_excel(result: dict[str, Any]) -> io.BytesIO:
<<<<<<< HEAD
    """Build the complete formatted Excel verification workbook."""
=======
    """
    Build the complete formatted Excel workbook:
      1. Result_Gazette_Data  (1-to-1 aligned Result/Reval Gazette)
      2. Grade_Sheet_Data     (1-to-1 aligned Grade Sheet)
      3. Verification_Summary (KPIs + field-wise breakdown)
      4. Verification_Report  (flat discrepancy log)
      5. Reval_Changes_Log    (when Reval Gazette is uploaded)
      6. Math_&_Extraction_Audit (arithmetic invariant checks on both PDFs)
      7. Parse_Warnings       (when any ingestion/duplicate/scan warning occurs)
      8. Raw reference sheets & Gazette_Course_Scheme
    """
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        _write_aligned_comparison_sheet(
            writer,
            "Result_Gazette_Data",
            result["df_gz_aligned"],
            result["mismatch_cells"],
            result["gz_comments"],
            result["reval_updated_cells"],
        )
        _write_aligned_comparison_sheet(
            writer,
            "Grade_Sheet_Data",
            result["df_gs_aligned"],
            result["mismatch_cells"],
            result["gs_comments"],
            set(),
        )

        _style_flat_sheet(writer, "Verification_Summary", result["df_summary"])
        ws_sum = writer.sheets["Verification_Summary"]
        start_r = ws_sum.max_row + 3
        ws_sum.cell(row=start_r - 1, column=1, value="Field-Wise Mismatch Breakdown").font = Font(
            name="Calibri", size=12, bold=True, color="1F2937"
        )
        df_fld = result["df_field_summary"]
        hdr_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="1F2937")
        thin_side = Side(style="thin", color="D9D9D9")
        thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        for ci, col_n in enumerate(df_fld.columns, start=1):
            hc = ws_sum.cell(row=start_r, column=ci, value=col_n)
            hc.fill = hdr_fill
            hc.font = hdr_font
            hc.border = thin_border
            hc.alignment = Alignment(horizontal="center", vertical="center")
        for r_off, (_, f_row) in enumerate(df_fld.iterrows(), start=1):
            for ci, col_n in enumerate(df_fld.columns, start=1):
                c = ws_sum.cell(row=start_r + r_off, column=ci, value=f_row[col_n])
                c.border = thin_border
                c.alignment = Alignment(horizontal="left" if ci == 1 else "center", vertical="center")

        df_rep = result["df_report"]
        if df_rep.empty:
            df_rep = pd.DataFrame([{"Status": "All matched records passed 100% of verification checks with zero discrepancies."}])
        _style_flat_sheet(writer, "Verification_Report", df_rep)

        if result["has_reval"] and not result["df_reval_log"].empty:
            _style_flat_sheet(writer, "Reval_Changes_Log", result["df_reval_log"])

        df_math = result.get("df_math_audit", pd.DataFrame())
        if df_math.empty:
<<<<<<< HEAD
            df_math = pd.DataFrame([{"Status": "All arithmetic, F-grade credit/GP, and grading-scale invariant checks passed 100%."}])
=======
            df_math = pd.DataFrame([{"Status": "All IA+TH=Total, Grand Total, Percentage, GP*C=CG, and SGPA invariant checks passed."}])
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
        _style_flat_sheet(writer, "Math_&_Extraction_Audit", df_math)

        df_warn = result.get("df_warnings", pd.DataFrame())
        if not df_warn.empty:
            _style_flat_sheet(writer, "Parse_Warnings", df_warn)

        if not result["df_raw_gz"].empty:
            _style_flat_sheet(writer, "Raw_Gazette_Full", result["df_raw_gz"])
        if not result["df_raw_rv"].empty:
            _style_flat_sheet(writer, "Raw_Reval_Full", result["df_raw_rv"])
        if not result["df_raw_gs"].empty:
            _style_flat_sheet(writer, "Raw_GradeSheet_Full", result["df_raw_gs"])
        if not result["df_p2"].empty:
            _style_flat_sheet(writer, "Gazette_Course_Scheme", result["df_p2"])
        if not result["df_internal_audit"].empty:
            _style_flat_sheet(writer, "Gazette_Internal_Audit", result["df_internal_audit"])

    output.seek(0)
    return output


# ==============================================================================
# SECTION 7: INTERACTIVE HTML PREVIEW & STREAMLIT UI
# ==============================================================================


def _render_aligned_html(
    df: pd.DataFrame,
    mismatch_cells: set[tuple[int, str]],
    comments_map: dict[tuple[int, str], list[str]],
    reval_updated_cells: set[tuple[int, str]],
    show_reval_tint: bool = False,
) -> None:
    """Render a 2-row merged-header HTML preview table with Red/Yellow mismatches & hover tooltips."""
    if df.empty:
        st.info("No records available.")
        return

    cols = list(df.columns)
    _, header_spans = _compute_header_groups(cols)
    thick_cols = {cols[sp["end_col"] - 1] for sp in header_spans if sp["group_type"] == "subject"}
    if "Result Declared Date" in cols:
        thick_cols.add("Result Declared Date")
    elif "Exam Session" in cols:
        thick_cols.add("Exam Session")
    if "Result Status" in cols:
        thick_cols.add("Result Status")

    html = [
        """
        <style>
        .gs-gz-wrap { width:100%; overflow-x:auto; max-height:460px; border:1px solid #cbd5e1; border-radius:6px; margin-bottom:12px; background:#ffffff; }
        .gs-gz-tbl { border-collapse:collapse; font-family:Calibri,sans-serif; font-size:12.5px; width:100%; white-space:nowrap; }
        .gs-gz-tbl th { color:#1f2937; padding:6px 9px; text-align:center; border:1px solid #cbd5e1; font-weight:700; }
        .gs-gz-tbl thead tr:first-child th { position:sticky; top:0; z-index:3; }
        .gs-gz-tbl thead tr:nth-child(2) th { position:sticky; top:30px; z-index:2; }
        .gz-th-id { background:#D9E1F2; }
        .gz-th-sub { background:#E2EFDA; }
        .gz-th-marks { background:#FFF2CC; }
        .gz-th-audit { background:#FCE4D6; }
        .gs-gz-tbl td { padding:5px 9px; text-align:center; border:1px solid #e2e8f0; color:#0F172A; background:#ffffff; }
        .gz-left { text-align:left !important; }
        .gz-thick { border-right:3px solid #5B7B9A !important; }
        .gz-mismatch { background:#FF0000 !important; color:#FFFF00 !important; font-weight:700 !important; cursor:help; }
        .gz-reval { background:#E8F8F5 !important; cursor:help; }
        .gz-note { background:#FFFBEB !important; cursor:help; }
        .gz-ok { background:#E9F7EF !important; color:#145A32 !important; font-weight:700; }
        </style>
        <div class="gs-gz-wrap"><table class="gs-gz-tbl"><thead><tr>
        """
    ]

    for sp in header_spans:
        span_len = sp["end_col"] - sp["start_col"] + 1
        end_col_name = cols[sp["end_col"] - 1]
        t_cls = " gz-thick" if end_col_name in thick_cols else ""
        if sp["group_type"] == "subject":
            html.append(f'<th colspan="{span_len}" class="gz-th-sub{t_cls}">{sp["group_label"]}</th>')
        else:
            col = sp["group_label"]
            if col in ("Match Status", "Mismatched Fields"):
                cls_n = "gz-th-audit"
            elif col in ("Total Marks Obt.", "Max Total Marks", "Percentage", "Sem Credits Earned", "SGPA", "Sem Grade", "Result Status", "CGPA", "Final Grade"):
                cls_n = "gz-th-marks"
            else:
                cls_n = "gz-th-id"
            html.append(f'<th rowspan="2" class="{cls_n}{t_cls}">{col}</th>')

    html.append("</tr><tr>")
    for sp in header_spans:
        if sp["group_type"] == "subject":
            for it in sp["items"]:
                t_cls = " gz-thick" if it["col_name"] in thick_cols else ""
                html.append(f'<th class="gz-th-sub{t_cls}">{it["sub_label"]}</th>')
    html.append("</tr></thead><tbody>")

    for df_idx, row in df.iterrows():
        html.append("<tr>")
        for col in cols:
            val = row[col] if pd.notna(row[col]) else ""
            classes = []
            if col in thick_cols:
                classes.append("gz-thick")
            if col in ("Candidate Full Name", "Programme", "Mismatched Fields", "Record Source") or "Course Title" in col:
                classes.append("gz-left")

            notes = comments_map.get((df_idx, col), [])
            title_attr = ""
            if notes:
                escaped = (
                    "&#10;".join(notes)
                    .replace('"', "&quot;")
                    .replace("<", "&lt;")
                    .replace(">", "&gt;")
                )
                title_attr = f' title="{escaped}"'

            if (df_idx, col) in mismatch_cells:
                classes.append("gz-mismatch")
            elif col == "Match Status" and str(val) == "Matched":
                classes.append("gz-ok")
            elif show_reval_tint and (df_idx, col) in reval_updated_cells:
                classes.append("gz-reval")
            elif notes:
                classes.append("gz-note")

            cls_str = f' class="{" ".join(classes)}"' if classes else ""
            safe_val = html_lib.escape(str(val))
            html.append(f"<td{cls_str}{title_attr}>{safe_val}</td>")
        html.append("</tr>")

    html.append("</tbody></table></div>")
    st.markdown("".join(html), unsafe_allow_html=True)


TOOL_ABOUT_MD = """
**What this tool does**

<<<<<<< HEAD
1. **Backward-Compatible Dual Extraction:** Automatically handles both **legacy 9-column CBCS / Consolidated Sem VI PDFs** (via `Modules.Grade_Sheet_to_Excel` & `Modules.Result_Gazette_to_Excel`) and **new 10-column NEP 2020 / NCrF SAP SmartForms PDFs** (auto-deduplicating doubled APAAR IDs, stitching multi-line Programme titles, collapsing spaced percentages, and parsing borderless pipe-delimited Gazettes).
2. **Accurate Revaluation Overlay:** Applies optional Reval Gazette changes over the Result Gazette, clears stale Percentage/Credits/SGPA/Grade when a student flips to `Unsuccessful`, separates `Reval Gazette (Updated)` from `Reval Gazette (No Change)`, and logs every change in `Reval_Changes_Log`.
3. **1-to-1 Alignment & Strict Checks:** Aligns students (`SAP No` / `PRN No` / `Roll No`) and subjects (`Subject Code`), cross-checking **Result Declaration Date**, **NCrF Level** (including one-sided omissions), **female `/` prefix**, marks, grades, credits, SGPA, and CGPA.
4. **Non-Destructive Math & Grading-Scale Audit:** Independently checks `CA+ESE=Total`, `Grand Total`, `Percentage`, `GP×C=CG`, `SGPA`, `F`-grade zero credits/GP, and passing grades against the Gazette's own printed grading scale without altering printed values.
=======
1. **Extracts** student records, subjects, marks, grades, credits, SGPA, NCrF Level, and result status from **Result Gazette PDF(s)**, optional **Reval Gazette PDF(s)**, and **Grade Sheet PDF(s)** (supports both **10-column NEP 2020** and **9-column CBCS** SAP SmartForms PDFs).
2. **Cleans SAP PDF quirks automatically** — deduplicates double-drawn APAAR IDs, stitches multi-line Programme titles, collapses spaced percentages, and parses borderless pipe-delimited Gazette pages.
3. **Applies Revaluation Updates** (if a Reval Gazette is uploaded) on top of the Result Gazette while tracking pre-reval vs. reval changes in `Reval_Changes_Log`.
4. **Aligns 1-to-1** every student (`SAP No` / `PRN No` / `Roll No`) and every subject (`Subject Code`) so `Result_Gazette_Data` and `Grade_Sheet_Data` share the exact same rows and columns.
5. **Highlights Mismatches** on **both** sheets using **Solid Red Fill + Bold Yellow Text** with hover comments showing exact values, and runs a non-destructive math check (`IA+TH=Total`, `Grand Total`, `Percentage`, `GP×C=CG`, `SGPA`).

**Excel Workbook Sheets**

- `Result_Gazette_Data` & `Grade_Sheet_Data`: 1-to-1 aligned extraction sheets with pastel headers, text-formatted IDs, Red/Yellow mismatch highlights, and hover comments.
- `Verification_Summary`: Match rate, student counts, math audit count, and field-wise discrepancy breakdown.
- `Verification_Report`: Filterable discrepancy log detailing every mismatch.
- `Reval_Changes_Log`: *(When Reval Gazette is uploaded)* Pre-Reval vs. Reval vs. Grade Sheet verification table.
- `Math_&_Extraction_Audit`: Independent arithmetic invariant checks across both PDFs.
- `Parse_Warnings`: *(When any warning occurs)* Scanned-page, duplicate SAP, or cohort-overlap alerts.
- `Raw_Gazette_Full`, `Raw_Reval_Full`, `Raw_GradeSheet_Full`, `Gazette_Course_Scheme`: Unaligned reference extractions.
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
"""


def _safe_filename_slug(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("_")[:60] or "Cohort"


def show() -> None:
    """Main Streamlit view function invoked by app.py router."""
    st.title("🔍 GradeSheet to Gazette Verifier")
    st.caption(
<<<<<<< HEAD
        "Cross-verify Result Gazette & optional Reval Gazette PDFs 1-to-1 against issued Student Grade Sheets (NEP 2020 & Legacy CBCS) with Red/Yellow mismatch highlighting."
=======
        "Cross-verify Result Gazette & optional Reval Gazette PDFs 1-to-1 against issued Student Grade Sheets (NEP 2020 & CBCS) with Red/Yellow mismatch highlighting."
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
    )

    with st.expander("ℹ️ User Guide & Workbook Structure", expanded=False):
        st.markdown(TOOL_ABOUT_MD)

    c_u1, c_u2, c_u3 = st.columns(3)
    with c_u1:
        rg_files = st.file_uploader(
            "1. Upload Result Gazette PDF(s) *",
            type=["pdf"],
            accept_multiple_files=True,
            key="gs_gz_rg_uploader",
        )
    with c_u2:
        rv_files = st.file_uploader(
            "2. Upload Reval Gazette PDF(s) (Optional)",
            type=["pdf"],
            accept_multiple_files=True,
            key="gs_gz_rv_uploader",
        )
    with c_u3:
        gs_files = st.file_uploader(
            "3. Upload Grade Sheet PDF(s) *",
            type=["pdf"],
            accept_multiple_files=True,
            key="gs_gz_gs_uploader",
        )

    opt_c1, opt_c2, opt_c3 = st.columns(3)
    with opt_c1:
        ignore_svkm_diffs = st.checkbox(
            "Ignore standard SVKM format differences (hover comments)",
            value=True,
            help="Handles PwD '~', Unsuccessful '--' aggregate marks, grace '+N' vs total, '®' markers, hyphenated CC titles, scheme suffix '(CBCS)', and leading zeros via hover comments.",
            key="gs_gz_ignore_diffs",
        )
    with opt_c2:
        strict_female_slash = st.checkbox(
            "Enforce female '/' prefix match strictly",
            value=True,
            help="Flags missing '/' female prefix between Gazette and Grade Sheet as a Red Mismatch.",
            key="gs_gz_strict_slash",
        )
    with opt_c3:
        run_internal_audit = st.checkbox(
<<<<<<< HEAD
            "Run math & grading-scale invariant audit",
=======
            "Run non-destructive math invariant audit (IA+TH, GT, %, GP×C, SGPA)",
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
            value=True,
            key="gs_gz_internal_audit",
        )

    if not rg_files or not gs_files:
        st.info("Upload at least one **Result Gazette PDF** and one **Grade Sheet PDF** (plus an optional **Reval Gazette PDF**) to run verification.")
        return

    with st.spinner("Extracting PDFs and running 1-to-1 verification..."):
        rg_bundles = [
            cached_extract_gazette(_file_sha256(f.getvalue()), f.getvalue(), f.name, "Result Gazette")
            for f in rg_files
        ]
        rv_bundles = [
            cached_extract_gazette(_file_sha256(f.getvalue()), f.getvalue(), f.name, "Reval Gazette")
            for f in (rv_files or [])
        ]
        gs_bundles = [
            cached_extract_gradesheet(_file_sha256(f.getvalue()), f.getvalue(), f.name)
            for f in gs_files
        ]

        cohorts = pair_cohorts(rg_bundles, rv_bundles, gs_bundles)
        results = [
            align_and_verify_cohort(
                c,
                strict_literal_mode=not ignore_svkm_diffs,
                strict_female_slash=strict_female_slash,
                run_internal_audit=run_internal_audit,
            )
            for c in cohorts
        ]

    if not results:
        st.warning("No verifiable student cohorts could be built from the uploaded files.")
        return

    if len(results) > 1:
        zip_buf = io.BytesIO()
        stamp = datetime.now().strftime("%d-%m-%Y_%H%M")
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for idx, res in enumerate(results):
                xls_bytes = save_verification_excel(res).getvalue()
                fname = f"{idx + 1:02d}_{_safe_filename_slug(res['cohort_name'])}_Verified.xlsx"
                zf.writestr(fname, xls_bytes)
        zip_buf.seek(0)
        st.download_button(
            label=f"⬇️ Download All {len(results)} Verified Workbooks (ZIP)",
            data=zip_buf,
            file_name=f"GradeSheet_Gazette_Verification_{stamp}.zip",
            mime="application/zip",
            key="gs_gz_zip_dl",
        )

    cohort_labels = [
        f"{r['cohort_name']} ({r['stats']['mismatched_cells']} mismatch{'es' if r['stats']['mismatched_cells'] != 1 else ''})"
        for r in results
    ]
    cohort_tabs = st.tabs(cohort_labels) if len(results) > 1 else [st.container()]

    for c_idx, (tab, res) in enumerate(zip(cohort_tabs, results)):
        with tab:
            stt = res["stats"]
            if len(results) > 1:
                st.subheader(f"📘 {res['cohort_name']}")

            k1, k2, k3, k4, k5 = st.columns(5)
            k1.metric("Matched Students", stt["matched"])
            k2.metric("100% Verified Clean", stt["clean"])
            k3.metric("Students w/ Mismatches", stt["mismatched_students"])
            k4.metric("Mismatched Cells", stt["mismatched_cells"])
            k5.metric(
                "Reval Updates Applied" if res["has_reval"] else "Match Rate",
                stt["reval_updates"] if res["has_reval"] else f"{stt['match_rate']:.1f}%",
            )

            if stt["only_gz"] or stt["only_gs"]:
                st.warning(
                    f"Unmatched records detected: **{stt['only_gz']}** only in Gazette, **{stt['only_gs']}** only in Grade Sheet."
                )
            if stt["warnings"]:
                st.warning(
                    f"**{stt['warnings']}** PDF ingestion/pairing warning(s) detected. Review the **Parse Warnings** tab below."
                )
            if stt["math_issues"]:
                st.error(
<<<<<<< HEAD
                    f"**{stt['math_issues']}** mathematical / grading-scale anomaly(ies) detected. Review the **Math Audit** tab below."
=======
                    f"**{stt['math_issues']}** mathematical invariant anomaly(ies) detected. Review the **Math Audit** tab below."
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
                )

            sub_tab_names = [
                "📊 Aligned Comparison",
                "🚨 Verification Report",
                "🧮 Math Audit",
                "📈 Summary",
            ]
            if res["has_reval"]:
                sub_tab_names.insert(2, "🔄 Reval Log")
            if not res["df_warnings"].empty:
                sub_tab_names.append(f"⚠️ Parse Warnings ({len(res['df_warnings'])})")

            sub_tabs = st.tabs(sub_tab_names)
            tab_ptr = 0

            with sub_tabs[tab_ptr]:
                flt_c1, flt_c2 = st.columns([3, 1])
                with flt_c1:
                    search_q = st.text_input(
                        "Search by SAP No / Roll No / Name",
                        key=f"gs_gz_search_{c_idx}",
                    )
                with flt_c2:
                    only_mm = st.checkbox(
                        "🔍 Show Only Mismatches",
                        value=False,
                        key=f"gs_gz_only_mm_{c_idx}",
                    )

                df_gz_view = res["df_gz_aligned"]
                df_gs_view = res["df_gs_aligned"]
                mask = pd.Series(True, index=df_gz_view.index)
                if only_mm:
                    mask &= df_gz_view["Match Status"] != "Matched"
                if search_q:
                    q_low = search_q.strip().lower()
                    mask &= df_gz_view.apply(
                        lambda r: q_low in f"{r['SAP No']} {r['Roll No']} {r['Candidate Full Name']}".lower(),
                        axis=1,
                    )

                st.markdown("##### 📄 1. Result Gazette Data (with Reval Overlay if uploaded)")
                _render_aligned_html(
                    df_gz_view[mask],
                    res["mismatch_cells"],
                    res["gz_comments"],
                    res["reval_updated_cells"],
                    show_reval_tint=True,
                )
                st.markdown("##### 🎓 2. Grade Sheet Data (1-to-1 Aligned)")
                _render_aligned_html(
                    df_gs_view[mask],
                    res["mismatch_cells"],
                    res["gs_comments"],
                    set(),
                    show_reval_tint=False,
                )
            tab_ptr += 1

            with sub_tabs[tab_ptr]:
                if res["df_report"].empty:
                    st.success("Zero discrepancies found! Result Gazette and Grade Sheet match 100%.")
                else:
                    st.dataframe(res["df_report"], use_container_width=True)
            tab_ptr += 1

            if res["has_reval"]:
                with sub_tabs[tab_ptr]:
                    if res["df_reval_log"].empty:
                        st.info("Reval Gazette uploaded, but no differences vs. Result Gazette were detected.")
                    else:
                        st.dataframe(res["df_reval_log"], use_container_width=True)
                tab_ptr += 1

            with sub_tabs[tab_ptr]:
                if res["df_math_audit"].empty:
<<<<<<< HEAD
                    st.success("All arithmetic, F-grade credit/GP, and grading-scale invariant checks passed 100%.")
=======
                    st.success("All mathematical invariant checks (IA+TH=Total, Grand Total, %, GP×C=CG, SGPA) passed 100%.")
>>>>>>> 2bc53698978d020514d714130945b01649296cb7
                else:
                    st.dataframe(res["df_math_audit"], use_container_width=True)
            tab_ptr += 1

            with sub_tabs[tab_ptr]:
                sc1, sc2 = st.columns(2)
                with sc1:
                    st.markdown("##### Verification Summary")
                    st.dataframe(res["df_summary"], use_container_width=True)
                with sc2:
                    st.markdown("##### Field-Wise Mismatch Breakdown")
                    st.dataframe(res["df_field_summary"], use_container_width=True)
            tab_ptr += 1

            if not res["df_warnings"].empty:
                with sub_tabs[tab_ptr]:
                    st.dataframe(res["df_warnings"], use_container_width=True)

            excel_io = save_verification_excel(res)
            dl_name = f"{_safe_filename_slug(res['cohort_name'])}_GradeSheet_Gazette_Verified.xlsx"
            st.download_button(
                label=f"⬇️ Download Verified Excel ({dl_name})",
                data=excel_io.getvalue(),
                file_name=dl_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"gs_gz_dl_{c_idx}",
            )


def main() -> None:
    """Entry point alias."""
    show()


if __name__ == "__main__":
    st.set_page_config(
        page_title="GradeSheet to Gazette Verifier",
        page_icon="🔍",
        layout="wide",
    )
    show()
