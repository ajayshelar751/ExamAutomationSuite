"""
==================================================
QUESTIONWISE CHECKER (MULTI-FILE & GMR INTEGRATED)
==================================================

PURPOSE
--------------------------------------------------
This Streamlit tool helps exam staff:

1. Switch between two analysis modes via a top-level toggle:
   - Moderation Analysis: Legacy/standard workflow across all students, outputting
     Cleaned File, Formatted File, College ZIP, and Consolidated Multi-Sheet Excel.
   - Revaluation Analysis: Filters strictly to students having Reval 1 and/or
     Reval 2 rows (retaining their Examiner and Moderator baseline rows), applies
     the complete Moderator rule set dynamically to Reval 1 (vs Moderator, or vs
     Examiner if Moderator is absent) and Reval 2 (vs Reval 1), fills Reval 1 rows
     in soft pastel purple and Reval 2 rows in soft pastel orange, applies
     row-specific SAP ID color coding, suppresses 100% Moderation alerts, and
     outputs only the Formatted File and Consolidated Multi-Sheet Excel.
2. Open password-protected or unprotected Excel mark sheets exported from
   the examination system (supports multiple uploads simultaneously).
3. Optionally upload a VGMR Excel file to match records by PRN/Student Number
   and Subject Code/Modulecode to fetch 'Internal Marks' (Internal Total Obtained),
   'Total Max Marks' (from Composite AGR type), 'Semester Total Max Marks' (from
   Semester Total AGR type), 'Semester Marks' (Grades value from "Semester Total
   Marks" AGR type rows - shown only on Moderator rows, or on an Examiner row
   with no corresponding Moderator record), calculate 'Total Marks Obtained',
   and derive 'Grade' dynamically based on percentage criteria.
4. Clean the raw export (remove blank/footer rows, drop unused columns).
5. Sort records so each student's rows appear in a fixed order:
   Examiner -> Moderator -> Reval 1 -> Reval 2.
6. Calculate 'Change %':
   - Moderation Analysis: Moderator vs Examiner.
   - Revaluation Analysis: Moderator vs Examiner, Reval 1 vs Moderator (or Examiner
     if no Moderator row), Reval 2 vs Reval 1 (fallback: Moderator -> Examiner).
7. Check paper eligibility for 100% moderation (Moderation Analysis only) if >10%
   mark change occurs in >50% of moderated answer books.
8. Export processed output Excel files with full conditional formatting, thick
   group borders, sub-question best-k excluded marks, and validation comments.
==================================================
"""

from datetime import datetime
import io
import math
import os
import re
import zipfile

import msoffcrypto
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import streamlit as st


# Precompiled regular expressions reused across rows/columns for speed.
_RE_MAX_MARKS = re.compile(r"[\(\[]\s*([\d.]+)\s*[\)\]]\s*$")
_RE_STRIP_MAX = re.compile(r"\s*[\(\[]\s*[\d.]+\s*[\)\]]\s*$")
_RE_LEAD_NUM = re.compile(r"^\d+\s*[\)\.]\s*")
_RE_TRAIL_DOT = re.compile(r"\.+\s*$")
_RE_Q_LABEL = re.compile(
    r"^Q\s*\.?\s*(\d+)(?:(?:\s*\.\s*|\s*|-)?([A-Za-z]+|[IVXLCDMivxlcdm]+|\d+))?(?:(?:\s*\.\s*|\s*|-)?([A-Za-z]+|[IVXLCDMivxlcdm]+|\d+))?$"
)
_RE_PLUS_PREFIX = re.compile(r"^\+\s*")
_RE_INT_STR = re.compile(r"\s*\d+(\.0+)?\s*")
_RE_PAREN_NUM = re.compile(r"\(([\d.]+)\)")
_RE_SEMESTER_WORD = re.compile(r"(?i)\bsemester\b")
_NON_NUMERIC_TOKENS = frozenset({"", "NA", "NAN", "NONE", "ABSENT", "UFM", "AB"})


def _st_cache_data(**kwargs):
    """Wraps st.cache_data when running inside Streamlit; no-op fallback otherwise."""
    cache_fn = getattr(st, "cache_data", None)
    if callable(cache_fn):
        return cache_fn(**kwargs)

    def _decorator(fn):
        return fn

    return _decorator


# ==================================================
# CONFIGURATION
# ==================================================

# Candidate passwords tried (in order) against any password-protected upload.
# decrypt_and_load() stops at the first one that successfully opens the file.
PASSWORDS = [
    "Exam@108",
    "UPG@123",
    "Exam@105"
]

# Canonical set of "known" (non-question) columns that always appear in a
# processed sheet. Anything NOT in this list is treated as a question-mark
# column (NOTE: TotalObtainedScore is intentionally omitted here so that
# _apply_change_highlighting_and_group_borders highlights it alongside
# question columns; pure question columns exclude it explicitly).
FIXED_COLUMNS = [
    "SrNo",
    "ExamAssingment_ID",
    "Subject Name-Subject code",
    "OnScreenID",
    "SubjectName",
    "Semester",
    "RollNo",
    "PRNNumber",
    "Name",
    "CampusName",
    "UserType",
    "MarkAttendance",
    "Email",
    "Semester Total Max Marks",
    "Semester Marks",
    "Internal Marks",
    "Total Max Marks",
    "Total Marks Obtained",
    "Grade",
    "Change %",
    "Excluded Extra Marks",
]

# Columns to drop from the original standard clean downloaded Excel files.
# This is the "legacy" export: no GMR-derived columns, no Change %.
COLUMNS_TO_DROP_STANDARD = [
    "Semester",
    "ExamAssingment_ID",
    "OnScreenID",
    "RollNo",
    "Name",
    "UserType",
    "CampusName",
    "MarkAttendance",
    "Email",
    "Grade",
    "Internal Marks",
    "Total Max Marks",
    "Semester Total Max Marks",
    "Semester Marks",
    "Total Marks Obtained",
    "Change %",
    "Excluded Extra Marks",
]

# Columns to drop from the formatted downloaded Excel files.
# This export keeps UserType, GMR columns, Grade, Change %, etc. - it only
# drops the columns nobody needs to see (identifiers/admin metadata).
# NOTE: "ExamAssingment_ID" is intentionally NOT dropped here - the Formatted File and the
# Consolidated Multi-Sheet Excel show it right next to SAP ID (see process_data_for_download).
COLUMNS_TO_DROP_FORMATTED = [
    "Semester",
    "OnScreenID",
    "RollNo",
    "Name",
    "CampusName",
    "MarkAttendance",
]

# Columns hidden from the on-screen Streamlit preview tables (kept in the
# underlying DataFrame / exported Excel files - this only affects display).
PREVIEW_HIDDEN_COLUMNS = [
    "OnScreenID",
    "RollNo",
    "Name",
    "CampusName",
    "Subject Name-Subject code",
    "SubjectName",
    "Semester",
]

# Defines the fixed row order within each student's record block.
# Lower number = appears first. Anything not listed here (shouldn't happen)
# falls back to 99 via .fillna(99) in clean_and_sort().
USER_TYPE_ORDER = {
    "Examiner": 1,
    "Moderator": 2,
    "Reval 1": 3,
    "Reval 2": 4,
}

# Row background colours (CSS strings) used only in the Streamlit preview
# tables (see highlight_rows/style_preview) to visually distinguish
# Moderator/Reval rows from the Examiner row above them.
ROW_COLOURS = {
    "Moderator": "background-color:#143d22;color:#ffffff;",  # Explicit white text for high contrast in light & dark mode
    "Reval 1": "background-color:#162456;color:white;",
    "Reval 2": "background-color:#290245;color:white;",
}

INCREASE_STYLE = "color:#00E676;font-weight:bold;"  # Bright green: mark went up / grade improved
DECREASE_STYLE = "color:#FF4500;font-weight:bold;"  # Red: mark went down / grade degraded

# Ordinal rank of each grade letter, used purely for comparison (e.g. did a
# reviewer's Grade rank higher or lower than the baseline's Grade).
GRADE_RANKS = {
    "O": 8,
    "A+": 7,
    "A": 6,
    "B+": 5,
    "B": 4,
    "C": 3,
    "P": 2,
    "F": 1
}


# --- Extra Excel formatting settings (Formatted File + Consolidated Excel only) ---
QUESTION_COL_WIDTH = 10        # Fixed width for question-wise mark columns (~75 px).
EXCEL_ROW_HEIGHT = 21          # Fixed height in points for header + data rows (~28 px).


HEADER_ROW_HEIGHT = 45         # Header row height in points (~60 px).
TOTAL_SCORE_LABEL = "Total Obtained Score"   # Display label for 'TotalObtainedScore' in the two formatted exports.
ASSIGNMENT_ID_LABEL = "Assignment ID"         # Display label for 'ExamAssingment_ID' in the two formatted exports.

# Fixed widths (keyed by the column name as it appears in the formatted export).
FIXED_COLUMN_WIDTHS = {
    "SrNo": 5,
    "Subject code": 11.57,
    "SubjectName": 30,
    "SAP ID": 12,
    "UserType": 10,
    "ExamAssingment_ID": 13,     # Shown as "Assignment ID" (renamed last, see _apply_enhanced_formatting).
    "TotalObtainedScore": 9,
}

# Row fills by UserType (Excel hex codes).
MODERATOR_ROW_FILL = "E2EFDA"   # Soft pastel green (Moderation + Revaluation modes)
REVAL1_ROW_FILL = "E8DCF4"      # Soft pastel purple (Revaluation Analysis mode)
REVAL2_ROW_FILL = "FDE4CF"      # Soft pastel orange (Revaluation Analysis mode)

# Tan, Background 2, Darker 50% - fills rows of students that only have an Examiner row.
EXAMINER_ONLY_FILL = "948A54"

# Red fill on the SAP ID cell of the baseline + reviewer rows when the reviewer value is "NA"
# or 0 for any question the baseline awarded non-zero marks for (overrides the score-change colour).
NA_MISMATCH_SAP_FILL = "FF0000"

# SAP ID colour-coding by the change in Total Obtained Score (Baseline -> Reviewer).
# Magnitude tiers use the absolute Change % of the reviewer row:
#   <= first limit -> light, <= second limit -> medium, above -> dark.
CHANGE_TIER_LIMITS = (5.0, 10.0)
SAP_INCREASE_FILLS = ["C3E6C3", "8FD18F", "5DBB63"]   # pastel green: light / medium / darker
SAP_DECREASE_FILLS = ["F8CBCB", "F19999", "E86A6A"]   # pastel red:   light / medium / darker
SAP_NO_CHANGE_FILL = "BDD7EE"                         # pastel blue


# ==================================================
# SHARED COLUMN & BASELINE HELPERS
# ==================================================
def _get_pure_question_columns(df_or_cols):
    """Returns only actual question-mark columns, excluding TotalObtainedScore and metadata."""
    cols = df_or_cols.columns.tolist() if hasattr(df_or_cols, "columns") else list(df_or_cols)
    non_question = (
        set(FIXED_COLUMNS)
        | set(COLUMNS_TO_DROP_FORMATTED)
        | {"SAP ID", "Subject code", "TotalObtainedScore"}
    )
    return [c for c in cols if c not in non_question]


def _get_baseline_row(group, user_type, reval_mode=False):
    """
    Resolves the baseline row (index, Series) against which a reviewer row is compared.

    - In Moderation Analysis mode (reval_mode=False):
      Always compares against Examiner (frozen legacy behavior).
    - In Revaluation Analysis mode (reval_mode=True):
      * Moderator -> Examiner
      * Reval 1   -> Moderator if present, else Examiner
      * Reval 2   -> Reval 1 if present, else Moderator if present, else Examiner
    """
    u_type = str(user_type).strip()
    if u_type == "Examiner":
        return None, None

    ut_series = group["UserType"].astype(str).str.strip()

    if not reval_mode:
        candidates = ["Examiner"]
    elif u_type == "Moderator":
        candidates = ["Examiner"]
    elif u_type == "Reval 1":
        candidates = ["Moderator", "Examiner"]
    elif u_type == "Reval 2":
        candidates = ["Reval 1", "Moderator", "Examiner"]
    else:
        candidates = ["Examiner"]

    for cand in candidates:
        matched = group[ut_series == cand]
        if not matched.empty:
            return matched.index[0], matched.iloc[0]

    return None, None


def filter_reval_students(df):
    """
    Returns a DataFrame containing ONLY rows belonging to students (PRNNumber)
    who have at least one 'Reval 1' and/or 'Reval 2' row, preserving all of their
    rows (Examiner, Moderator if present, Reval 1, Reval 2) in sorted order.
    """
    if df.empty or "PRNNumber" not in df.columns or "UserType" not in df.columns:
        return df.iloc[0:0].copy()

    reval_mask = df["UserType"].astype(str).str.strip().str.lower().isin(["reval 1", "reval 2"])
    reval_prns = set(df.loc[reval_mask, "PRNNumber"].unique())
    if not reval_prns:
        return df.iloc[0:0].copy()

    return df[df["PRNNumber"].isin(reval_prns)].reset_index(drop=True)


# ==================================================
# SUB-QUESTION GROUPING, BEST-K INFERENCE & EXTRA MARKS
# ==================================================
def parse_question_column_info(col_name):
    """
    Parses a question column header across variations such as:
      - "1) Q1.a (5.00)", "Q1 (10)", "Q.1A (5)", "Q.1.A", "Q.1a", "Q.1.a", "Q.1.I", "Q.1.i"
      - "2) Q2A. (8.00)" (trailing dot tolerated)
      - "Q1A", "Q1B", "Q1C", "Q1.1", "Q1.2", "Q1.3", "Q1 1", "Q1 2", "Q1 3"
      - "Q1 A", "Q1 B", "Q1 C", "Q1a", "Q1b", "Q1c", "Q1 a", "Q1 b", "Q1 c"
      - "Q1 i", "Q1 ii", "Q1 iii", "Q1i", "Q1ii", "Q1iii"
      - Compound sub-parts like "1) Q1A.i (10.00)", "2) Q1B.i (10.00)", "7) Q4A (5.00)"
    Returns dict with col, main_q, sub_part, max_marks, or None if not a question column.
    """
    s = str(col_name).strip()
    m_max = _RE_MAX_MARKS.search(s)
    max_marks = float(m_max.group(1)) if m_max else None

    s_body = _RE_STRIP_MAX.sub("", s).strip()
    s_body = _RE_LEAD_NUM.sub("", s_body).strip()
    # Allow optional trailing dot(s) after question/sub-part label (e.g., "2) Q2A. (8.00)").
    s_body = _RE_TRAIL_DOT.sub("", s_body).strip()

    m_q = _RE_Q_LABEL.match(s_body)
    if not m_q:
        return None

    part1 = m_q.group(2)
    part2 = m_q.group(3)
    if part1 and part2:
        sub_part = f"{part1}.{part2}"
    else:
        sub_part = part1 or part2

    return {
        "col": col_name,
        "main_q": f"Q{int(m_q.group(1))}",
        "sub_part": sub_part,
        "max_marks": max_marks,
    }


def _parse_numeric_mark(val):
    """Returns float mark if cell is non-blank, non-NA, and numeric; else None."""
    if val is None:
        return None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return None if math.isnan(val) else float(val)
    s = str(val).strip()
    if not s or s.upper() in _NON_NUMERIC_TOKENS:
        return None
    if s[0] == "+":
        s = s[1:].lstrip()
    try:
        num = float(s)
        return None if math.isnan(num) else num
    except (ValueError, TypeError):
        return None


def _build_question_groups(question_columns):
    """Parses question column headers once into (groups_by_main_q, ungrouped_cols)."""
    groups = {}
    ungrouped_cols = []
    for col in question_columns:
        info = parse_question_column_info(col)
        if info is not None:
            groups.setdefault(info["main_q"], []).append(col)
        else:
            ungrouped_cols.append(col)
    return groups, ungrouped_cols


def infer_subquestion_best_k_map(df, question_columns):
    """
    Automatically infers how many sub-questions count (best_k) for each main
    question group (e.g. Q1, Q2, Q3) from the question headers and, when
    needed, by checking candidate k values against TotalObtainedScore.
    Uses precomputed per-row sorted prefix sums for O(1) candidate evaluation.
    """
    groups = {}
    for col in question_columns:
        info = parse_question_column_info(col)
        if info is not None:
            groups.setdefault(info["main_q"], []).append(info)

    best_k_map = {}
    ambiguous_groups = {}

    for main_q, items in groups.items():
        sub_items = [x for x in items if x["sub_part"]]
        if not sub_items:
            best_k_map[main_q] = len(items)
            continue

        n_subs = len(sub_items)
        sub_maxes = [x["max_marks"] for x in sub_items if x["max_marks"] is not None and x["max_marks"] > 0]
        main_items = [x for x in items if not x["sub_part"]]
        main_maxes = [x["max_marks"] for x in main_items if x["max_marks"] is not None and x["max_marks"] > 0]

        if main_maxes and sub_maxes:
            k_inf = int(round(main_maxes[0] / sub_maxes[0]))
            best_k_map[main_q] = max(1, min(k_inf, n_subs))
            continue

        if n_subs >= 2 and len(sub_maxes) == n_subs and len(set(sub_maxes)) == 1:
            ambiguous_groups[main_q] = [x["col"] for x in sub_items]
            best_k_map[main_q] = max(1, n_subs - 1)
            continue

        best_k_map[main_q] = n_subs

    if ambiguous_groups and "TotalObtainedScore" in df.columns:
        # Extract valid rows (where TotalObtainedScore is numeric) once.
        tot_raw = df["TotalObtainedScore"].tolist()
        valid_row_positions = []
        valid_tots = []
        for pos, val in enumerate(tot_raw):
            t = _parse_numeric_mark(val)
            if t is not None:
                valid_row_positions.append(pos)
                valid_tots.append(t)

        n_valid = len(valid_row_positions)
        if n_valid == 0:
            return best_k_map

        # Pre-parse every referenced question column once into numeric lists for valid rows.
        needed_cols = {x["col"] for items in groups.values() for x in items if x["col"] in df.columns}
        parsed_cols = {}
        for col in needed_cols:
            col_vals = df[col].tolist()
            parsed_cols[col] = [_parse_numeric_mark(col_vals[pos]) for pos in valid_row_positions]

        def _build_prefix_table(col_list):
            """Returns list (one per valid row) of prefix sums of descending non-None marks."""
            present = [parsed_cols[c] for c in col_list if c in parsed_cols]
            table = []
            for r in range(n_valid):
                vals = [arr[r] for arr in present if arr[r] is not None]
                if len(vals) > 1:
                    vals.sort(reverse=True)
                pref = [0.0]
                acc = 0.0
                for v in vals:
                    acc += v
                    pref.append(acc)
                table.append(pref)
            return table

        # Prefix sums for all items per main_q (used for both uniform u_k and fixed other groups).
        all_group_prefixes = {
            mq: _build_prefix_table([x["col"] for x in items])
            for mq, items in groups.items()
        }
        # Prefix sums specifically for ambiguous sub_items (identical to all_group_prefixes when no main item exists).
        amb_prefixes = {}
        for mq, q_cols in ambiguous_groups.items():
            full_cols = [x["col"] for x in groups[mq]]
            amb_prefixes[mq] = all_group_prefixes[mq] if q_cols == full_cols else _build_prefix_table(q_cols)

        # Pass 1: Uniform best_k across all ambiguous groups.
        max_n_subs = max(len(c) for c in ambiguous_groups.values())
        best_uniform_k = None
        best_uniform_matches = -1

        fixed_group_names = [mq for mq in groups if mq not in ambiguous_groups]
        amb_group_names = list(ambiguous_groups.keys())

        # Precompute fixed (non-ambiguous) sum per valid row once.
        fixed_row_sums = [0.0] * n_valid
        for mq in fixed_group_names:
            k_fix = best_k_map[mq]
            prefs = all_group_prefixes[mq]
            for r in range(n_valid):
                p = prefs[r]
                fixed_row_sums[r] += p[k_fix] if k_fix < len(p) else p[-1]

        for u_k in range(1, max_n_subs + 1):
            matches = 0
            for r in range(n_valid):
                subtotal = fixed_row_sums[r]
                for mq in amb_group_names:
                    p = all_group_prefixes[mq][r]
                    subtotal += p[u_k] if u_k < len(p) else p[-1]
                if abs(subtotal - valid_tots[r]) <= 0.5001:
                    matches += 1
            if matches > best_uniform_matches:
                best_uniform_matches = matches
                best_uniform_k = u_k

        if best_uniform_k is not None and best_uniform_matches > 0:
            for mq, q_cols in ambiguous_groups.items():
                best_k_map[mq] = min(best_uniform_k, len(q_cols))

        # Pass 2: Per-group coordinate refinement.
        all_group_names = list(groups.keys())
        for mq, q_cols in ambiguous_groups.items():
            n_subs = len(q_cols)
            best_matches = -1
            chosen_k = best_k_map[mq]

            # Sum of all OTHER groups using current best_k_map (computed once per mq).
            other_sums = [0.0] * n_valid
            for omq in all_group_names:
                if omq == mq:
                    continue
                k_o = best_k_map[omq]
                prefs = all_group_prefixes[omq]
                for r in range(n_valid):
                    p = prefs[r]
                    other_sums[r] += p[k_o] if k_o < len(p) else p[-1]

            c_prefs = amb_prefixes[mq]
            for cand_k in range(1, n_subs + 1):
                matches = 0
                for r in range(n_valid):
                    p = c_prefs[r]
                    c_sum = p[cand_k] if cand_k < len(p) else p[-1]
                    if abs((other_sums[r] + c_sum) - valid_tots[r]) <= 0.5001:
                        matches += 1
                if matches > best_matches:
                    best_matches = matches
                    chosen_k = cand_k

            best_k_map[mq] = chosen_k

    return best_k_map


def _fmt_num_clean(num):
    """Formats numeric mark cleanly without trailing .0 when whole."""
    r = round(float(num), 2)
    return str(int(r)) if float(r).is_integer() else f"{r:g}"


def predict_semester_total_max_marks(df, question_columns=None, best_k_map=None):
    """
    Predicts subject-wide Semester Total Max Marks from non-excluded question
    bracket max values (e.g. (5.00)) when VGMR is not provided.
    Returns float total or None if no bracket max values are found.
    """
    q_cols = (
        question_columns
        if question_columns is not None
        else _get_pure_question_columns(df)
    )
    if not q_cols:
        return None
    if best_k_map is None:
        best_k_map = infer_subquestion_best_k_map(df, q_cols)

    groups = {}
    ungrouped = []
    for col in q_cols:
        info = parse_question_column_info(col)
        if info is not None:
            groups.setdefault(info["main_q"], []).append(info)
        else:
            ungrouped.append(col)

    total = 0.0
    found_any = False

    for col in ungrouped:
        m = _RE_MAX_MARKS.search(str(col))
        if m:
            total += float(m.group(1))
            found_any = True

    for main_q, items in groups.items():
        sub_items = [x for x in items if x["sub_part"] and x["max_marks"] is not None and x["max_marks"] > 0]
        main_items = [x for x in items if not x["sub_part"] and x["max_marks"] is not None and x["max_marks"] > 0]

        if sub_items:
            k = min(best_k_map.get(main_q, len(sub_items)), len(sub_items))
            top_sub_maxes = sorted([x["max_marks"] for x in sub_items], reverse=True)[:k]
            total += sum(top_sub_maxes)
            found_any = True
        elif main_items:
            total += sum(x["max_marks"] for x in main_items)
            found_any = True

    return round(total, 2) if found_any else None


def apply_predicted_semester_total_max_marks(df, question_columns=None, best_k_map=None):
    """
    When VGMR is not provided (or Semester Total Max Marks is blank on rows),
    fills a single subject-wide predicted value formatted with '!' on both
    sides (e.g., '!30!') across all rows in Semester Total Max Marks.
    """
    df = df.copy()
    if "Semester Total Max Marks" not in df.columns:
        return df

    q_cols = (
        question_columns
        if question_columns is not None
        else _get_pure_question_columns(df)
    )
    predicted = predict_semester_total_max_marks(df, q_cols, best_k_map=best_k_map)
    if predicted is None:
        return df

    pred_str = f"!{_fmt_num_clean(predicted)}!"
    sem_str = df["Semester Total Max Marks"].astype(str).str.strip()
    mask_blank = sem_str == ""
    if mask_blank.all():
        df["Semester Total Max Marks"] = pred_str
    elif mask_blank.any():
        df.loc[mask_blank, "Semester Total Max Marks"] = pred_str

    return df


def _finalize_row_excluded_result(tot, counted_sum, total_extra, excluded_cols):
    """Shared rounding & output formatter for single-row excluded marks."""
    diff_tot_counted = round(tot - counted_sum, 4)
    is_round_up = (
        (diff_tot_counted > 0)
        and (diff_tot_counted <= 0.5 + 1e-6)
        and (abs((diff_tot_counted * 4) - round(diff_tot_counted * 4)) <= 1e-4)
    )
    is_round_down = (
        (diff_tot_counted < 0)
        and (abs(diff_tot_counted) < 0.5 - 1e-6)
        and (abs((abs(diff_tot_counted) * 4) - round(abs(diff_tot_counted) * 4)) <= 1e-4)
    )
    is_valid_rounding = is_round_up or is_round_down

    if total_extra <= 1e-9:
        if is_round_up:
            return f"({_fmt_num_clean(diff_tot_counted)})", excluded_cols, counted_sum, True
        if is_round_down:
            return f"({_fmt_num_clean(abs(diff_tot_counted))})", excluded_cols, counted_sum, True
        return "", excluded_cols, counted_sum, False

    if abs(total_extra - 0.5) <= 1e-6:
        return "", set(), counted_sum, is_valid_rounding

    rounded = round(total_extra, 2)
    val_out = int(rounded) if float(rounded).is_integer() else rounded
    return val_out, excluded_cols, counted_sum, is_valid_rounding


def compute_row_excluded_extra_marks(row, df, question_columns, best_k_map=None, parsed_groups=None):
    """
    Computes total excluded extra marks and the non-excluded (counted) sub-question
    sum for a single row across all main question groups.
    If non-excluded total is less by 0.5 than TotalObtainedScore (rounded up to
    nearest greater number), shows "(0.5)" in Excluded Extra Marks and treats it
    as valid rounding rather than an error.
    Returns (extra_marks_or_blank, excluded_col_names_set, counted_sum_or_none, is_half_round_up).
    """
    tot = _parse_numeric_mark(row.get("TotalObtainedScore"))
    if tot is None:
        return "", set(), None, False

    if best_k_map is None:
        best_k_map = infer_subquestion_best_k_map(df, question_columns)

    if parsed_groups is None:
        groups, ungrouped_cols = _build_question_groups(question_columns)
    else:
        groups, ungrouped_cols = parsed_groups

    total_extra = 0.0
    counted_sum = 0.0
    excluded_cols = set()

    for col in ungrouped_cols:
        m_val = _parse_numeric_mark(row.get(col))
        if m_val is not None:
            counted_sum += m_val

    for main_q, q_cols in groups.items():
        k = best_k_map.get(main_q, len(q_cols))
        scored = []
        for col in q_cols:
            m_val = _parse_numeric_mark(row.get(col))
            if m_val is not None:
                scored.append((m_val, col))

        if len(scored) <= k:
            counted_sum += sum(v for v, _ in scored)
            continue

        scored.sort(key=lambda x: x[0], reverse=True)
        counted_sum += sum(val for val, _ in scored[:k])
        for val, ex_col in scored[k:]:
            excluded_cols.add(ex_col)
            total_extra += val

    return _finalize_row_excluded_result(tot, counted_sum, total_extra, excluded_cols)


def compute_all_rows_excluded_extra_marks(df, question_columns=None, best_k_map=None):
    """
    Fast batch computation of excluded extra marks for every row in `df`.
    Parses question headers once and reads column lists directly (avoiding df.iterrows()).
    Returns a list of (ex_val, excluded_cols_set, counted_sum, is_valid_rounding) aligned to df rows.
    """
    n_rows = len(df)
    if n_rows == 0:
        return []

    q_cols = (
        question_columns
        if question_columns is not None
        else _get_pure_question_columns(df)
    )
    if "TotalObtainedScore" not in df.columns:
        return [("", set(), None, False) for _ in range(n_rows)]

    if best_k_map is None:
        best_k_map = infer_subquestion_best_k_map(df, q_cols)

    groups, ungrouped_cols = _build_question_groups(q_cols)
    tot_list = [_parse_numeric_mark(v) for v in df["TotalObtainedScore"].tolist()]

    # Pre-extract numeric arrays for every present question column once.
    present_cols = set(df.columns)
    ungrouped_arrays = [
        [_parse_numeric_mark(v) for v in df[col].tolist()]
        for col in ungrouped_cols if col in present_cols
    ]
    group_specs = []
    for main_q, g_cols in groups.items():
        k = best_k_map.get(main_q, len(g_cols))
        col_arrays = [
            (col, [_parse_numeric_mark(v) for v in df[col].tolist()])
            for col in g_cols if col in present_cols
        ]
        group_specs.append((k, col_arrays))

    results = []
    for r in range(n_rows):
        tot = tot_list[r]
        if tot is None:
            results.append(("", set(), None, False))
            continue

        counted_sum = 0.0
        total_extra = 0.0
        excluded_cols = set()

        for arr in ungrouped_arrays:
            m_val = arr[r]
            if m_val is not None:
                counted_sum += m_val

        for k, col_arrays in group_specs:
            scored = []
            for col, arr in col_arrays:
                m_val = arr[r]
                if m_val is not None:
                    scored.append((m_val, col))

            if len(scored) <= k:
                for val, _ in scored:
                    counted_sum += val
                continue

            scored.sort(key=lambda x: x[0], reverse=True)
            for val, _ in scored[:k]:
                counted_sum += val
            for val, ex_col in scored[k:]:
                excluded_cols.add(ex_col)
                total_extra += val

        results.append(_finalize_row_excluded_result(tot, counted_sum, total_extra, excluded_cols))

    return results


def add_excluded_extra_marks_column(df, question_columns=None, best_k_map=None, return_details=False):
    """
    Adds 'Excluded Extra Marks' column right after 'Change %' (or 'TotalObtainedScore').
    When `return_details=True`, returns `(df, excluded_details_list)` so downstream
    Excel styling can reuse the precomputed values without recalculating.
    """
    df = df.copy()
    q_cols = (
        question_columns
        if question_columns is not None
        else _get_pure_question_columns(df)
    )
    if best_k_map is None:
        best_k_map = infer_subquestion_best_k_map(df, q_cols)

    details = compute_all_rows_excluded_extra_marks(df, q_cols, best_k_map=best_k_map)
    df["Excluded Extra Marks"] = [item[0] for item in details]

    cols = df.columns.tolist()
    cols.remove("Excluded Extra Marks")
    if "Change %" in cols:
        cols.insert(cols.index("Change %") + 1, "Excluded Extra Marks")
    elif "TotalObtainedScore" in cols:
        cols.insert(cols.index("TotalObtainedScore") + 1, "Excluded Extra Marks")
    else:
        cols.append("Excluded Extra Marks")
    df = df[cols]

    if return_details:
        return df, details
    return df


# ==================================================
# STEP 1: DECRYPT + LOAD UPLOADED FILES
# ==================================================
def _read_excel_from_bytes(raw_bytes):
    """Reads an unencrypted Excel workbook from bytes directly."""
    buf = io.BytesIO(raw_bytes)
    if raw_bytes[:4] == b"PK\x03\x04":
        return pd.read_excel(buf, engine="openpyxl", dtype=object, keep_default_na=False)
    return pd.read_excel(buf, dtype=object, keep_default_na=False)


def _decrypt_ole2_in_memory(raw_bytes):
    """Attempts in-memory decryption using PASSWORDS without writing temp files to disk."""
    for password in PASSWORDS:
        try:
            in_buf = io.BytesIO(raw_bytes)
            office_file = msoffcrypto.OfficeFile(in_buf)
            office_file.load_key(password=password)

            decrypted_buf = io.BytesIO()
            office_file.decrypt(decrypted_buf)
            decrypted_buf.seek(0)

            df = pd.read_excel(decrypted_buf, engine="openpyxl", dtype=object, keep_default_na=False)
            return df, password
        except Exception:
            continue
    return None, None


def decrypt_and_load(uploaded_file):
    """
    Loads unprotected or password-protected Excel files using magic-byte sniffing
    and in-memory decryption (avoiding redundant failed reads and disk temp files).

    Returns:
        (DataFrame, label) on success, where `label` is either
        "Unprotected (Direct)" or the password that worked.
        (None, None) if the file could not be opened by any means.
    """
    if isinstance(uploaded_file, (bytes, bytearray)):
        raw_bytes = bytes(uploaded_file)
    else:
        uploaded_file.seek(0)
        raw_bytes = uploaded_file.read()

    if not raw_bytes:
        return None, None

    magic = raw_bytes[:4]

    # Case 1: Standard unencrypted .xlsx (ZIP container starts with PK).
    if magic == b"PK\x03\x04":
        try:
            return _read_excel_from_bytes(raw_bytes), "Unprotected (Direct)"
        except Exception:
            return None, None

    # Case 2: OLE2 compound document (ÐÏà) — encrypted .xlsx/.xls OR plain legacy .xls.
    if magic == b"\xd0\xcf\x11\xe0":
        df, used_pw = _decrypt_ole2_in_memory(raw_bytes)
        if df is not None:
            return df, used_pw
        try:
            return _read_excel_from_bytes(raw_bytes), "Unprotected (Direct)"
        except Exception:
            return None, None

    # Case 3: Any other header — try direct read first, then in-memory decryption.
    try:
        return _read_excel_from_bytes(raw_bytes), "Unprotected (Direct)"
    except Exception:
        return _decrypt_ole2_in_memory(raw_bytes)


def load_gmr_file(gmr_file):
    """Loads GMR file directly or decrypts if password protected."""
    if gmr_file is None:
        return None
    df, _ = decrypt_and_load(gmr_file)
    return df


# ==================================================
# STEP 2: CLEAN, SORT, & GMR LOOKUP MATCHING
# ==================================================
def clean_and_sort(df):
    """Clean up raw Questionwise export and sort rows."""
    df = df.copy()
    df.columns = df.columns.astype(str).str.strip()  # Guard against stray whitespace in exported headers.

    # Drop rows with a blank PRNNumber - these are usually spacer/footer rows in the raw export.
    if "PRNNumber" in df.columns:
        df = df[df["PRNNumber"].astype(str).str.strip() != ""]

    df = df.dropna(how="all")  # Drop fully-empty rows (e.g. trailing blank lines in the sheet).

    # The export appends a "Count: N" footer row - strip it out using whichever
    # column is available to check ("SrNo" preferred, else the first column).
    if "SrNo" in df.columns:
        df = df[~df["SrNo"].astype(str).str.contains("Count:", case=False, na=False)]
    else:
        first_col = df.columns[0]
        df = df[~df[first_col].astype(str).str.contains("Count:", case=False, na=False)]

    # PRNNumber should be numeric - coerce and drop anything that isn't
    # (defensive cleanup in case a stray text row slipped through above).
    if "PRNNumber" in df.columns:
        df["PRNNumber"] = pd.to_numeric(df["PRNNumber"], errors="coerce")
        df = df[df["PRNNumber"].notna()]

    # Sort so each student's rows appear in a fixed order: Examiner -> Moderator -> Reval 1 -> Reval 2.
    if "PRNNumber" in df.columns and "UserType" in df.columns:
        df["SortOrder"] = df["UserType"].astype(str).str.strip().map(USER_TYPE_ORDER).fillna(99)
        df = df.sort_values(by=["PRNNumber", "SortOrder"]).drop(columns=["SortOrder"])

    df = df.reset_index(drop=True)
    return df


def calculate_grade(total_obtained, total_max):
    """Calculates Grade based on percentage of Total Obtained vs Total Max Marks."""
    try:
        obtained = float(total_obtained)
        max_m = float(total_max)

        if max_m <= 0:
            return ""  # Avoid division by zero / nonsensical percentages.

        pct = (obtained / max_m) * 100.0

        # Standard percentage-to-grade ladder, checked from highest to lowest.
        if pct >= 90:
            return "O"
        elif pct >= 80:
            return "A+"
        elif pct >= 70:
            return "A"
        elif pct >= 60:
            return "B+"
        elif pct >= 55:
            return "B"
        elif pct >= 50:
            return "C"
        elif pct >= 40:
            return "P"
        else:
            return "F"
    except (ValueError, TypeError):
        # total_obtained/total_max were blank, "AB", "NA", etc. - no grade can be derived.
        return ""


def apply_gmr_lookup(df, gmr_df):
    """
    Performs lookup matching between Questionwise and GMR data:
    - Internal Marks: from rows where AGR type contains "Internal Total"
    - Total Max Marks: MAX Marks from rows where AGR type contains "Composite "
    - Semester Total Max Marks: MAX Marks from rows where AGR type contains "Semester Total"
    - Semester Marks: Grades from "Semester Total Marks" rows (kept on Moderator rows, or
      Examiner rows with no corresponding Moderator record - unchanged across modes)
    - Total Marks Obtained: TotalObtainedScore + Internal Marks
    - Grade: Calculated based on percentage criteria
    """
    df = df.copy()

    # Always create these columns (even with no GMR file) so downstream code
    # (reorder_gmr_columns, exports, previews) can assume they exist.
    df["Internal Marks"] = ""
    df["Total Max Marks"] = ""
    df["Semester Total Max Marks"] = ""
    df["Semester Marks"] = ""
    df["Total Marks Obtained"] = ""
    df["Grade"] = ""

    if gmr_df is None or gmr_df.empty:
        return df  # No GMR file uploaded - leave the GMR columns blank.

    gmr_clean = gmr_df.copy()
    gmr_clean.columns = gmr_clean.columns.astype(str).str.strip()

    # Bail out quietly if the GMR file doesn't have the columns we need to match on.
    required_gmr_cols = ["Student Number", "Modulecode", "AGR type", "Grades"]
    if not all(col in gmr_clean.columns for col in required_gmr_cols):
        return df

    # --- Build a composite lookup key (PRN + Subject code) on both sides ---
    df_key = (
        df["PRNNumber"].astype(str).str.strip() +
        df["Subject Name-Subject code"].astype(str).str.strip()
    )

    gmr_clean["LookupKey"] = (
        gmr_clean["Student Number"].astype(str).str.strip() +
        gmr_clean["Modulecode"].astype(str).str.strip()
    )

    # 1. Fetch Internal Marks (GMR rows whose AGR type mentions "Internal Total").
    internal_df = gmr_clean[
        gmr_clean["AGR type"].astype(str).str.contains("Internal Total", case=False, na=False)
    ]
    internal_obtained_map = dict(zip(internal_df["LookupKey"], internal_df["Grades"]))
    df["Internal Marks"] = df_key.map(internal_obtained_map).fillna("")

    # 2. Fetch Total Max Marks from Composite AGR type.
    composite_max_map = {}
    if "MAX Marks" in gmr_clean.columns:
        composite_df = gmr_clean[
            gmr_clean["AGR type"].astype(str).str.contains("Composite ", case=False, na=False)
        ]
        composite_max_map = dict(zip(composite_df["LookupKey"], composite_df["MAX Marks"]))
    df["Total Max Marks"] = df_key.map(composite_max_map).fillna("")

    # 3. Fetch Semester Total Max Marks from Semester Total AGR type.
    sem_total_max_map = {}
    if "MAX Marks" in gmr_clean.columns:
        sem_total_df = gmr_clean[
            gmr_clean["AGR type"].astype(str).str.contains("Semester Total", case=False, na=False)
        ]
        sem_total_max_map = dict(zip(sem_total_df["LookupKey"], sem_total_df["MAX Marks"]))
    df["Semester Total Max Marks"] = df_key.map(sem_total_max_map).fillna("")

    # 3b. Fetch Semester Marks (Grades column) from GMR rows whose AGR type
    # contains "Semester Total Marks" (e.g. "Semester Total Marks(60 )").
    # Kept on Moderator rows, or Examiner rows with no corresponding Moderator record.
    sem_marks_df = gmr_clean[
        gmr_clean["AGR type"].astype(str).str.contains("Semester Total Marks", case=False, na=False)
    ]
    sem_marks_map = dict(zip(sem_marks_df["LookupKey"], sem_marks_df["Grades"]))
    raw_semester_marks = df_key.map(sem_marks_map).fillna("")

    if "UserType" in df.columns and "PRNNumber" in df.columns and "Subject Name-Subject code" in df.columns:
        module_key = (
            df["PRNNumber"].astype(str).str.strip() +
            "||" +
            df["Subject Name-Subject code"].astype(str).str.strip()
        )
        moderator_module_keys = set(
            module_key[df["UserType"].astype(str).str.strip() == "Moderator"]
        )

        df["Semester Marks"] = [
            raw_sem if (u_type == "Moderator" or (u_type == "Examiner" and m_key not in moderator_module_keys)) else ""
            for u_type, m_key, raw_sem in zip(
                df["UserType"].astype(str).str.strip().tolist(),
                module_key.tolist(),
                raw_semester_marks.tolist(),
            )
        ]

    # 4. Calculate Total Marks Obtained = TotalObtainedScore (exam script) + Internal Marks (GMR).
    tot_scores_list = df["TotalObtainedScore"].tolist() if "TotalObtainedScore" in df.columns else [""] * len(df)
    int_marks_list = df["Internal Marks"].tolist()
    total_obtained_list = []
    for tot_score, int_marks in zip(tot_scores_list, int_marks_list):
        tot_s = str(tot_score).strip()
        int_s = str(int_marks).strip()
        if tot_s == "" and int_s == "":
            total_obtained_list.append("")
            continue
        try:
            val_tot = float(tot_s)
        except (ValueError, TypeError):
            val_tot = 0.0
        try:
            val_int = float(int_s[1:].lstrip() if int_s.startswith("+") else int_s)
        except (ValueError, TypeError):
            val_int = 0.0
        total_obtained_list.append(val_tot + val_int)

    df["Total Marks Obtained"] = total_obtained_list

    # 5. Calculate Grade from the newly computed Total Marks Obtained / Total Max Marks.
    df["Grade"] = [
        calculate_grade(obt, mx)
        for obt, mx in zip(total_obtained_list, df["Total Max Marks"].tolist())
    ]

    return df


def calculate_paper_max_marks(df):
    """Extracts sum of question max marks from question column headers."""
    question_columns = _get_pure_question_columns(df)
    total_q_max = 0.0
    for col in question_columns:
        match = re.search(r"\(([\d.]+)\)", col)
        if match:
            try:
                total_q_max += float(match.group(1))
            except ValueError:
                pass
    return total_q_max


def _build_index_groups(values):
    """Groups row positions 0..N-1 by value while preserving first-seen order."""
    groups = {}
    for idx, val in enumerate(values):
        key = ("__NAN__",) if (isinstance(val, float) and math.isnan(val)) else val
        groups.setdefault(key, []).append(idx)
    return list(groups.values())


def _resolve_baseline_pos(group_positions, ut_list, user_type, reval_mode=False):
    """Fast list-based equivalent of _get_baseline_row() returning baseline row position or None."""
    u_type = user_type
    if u_type == "Examiner":
        return None
    if not reval_mode:
        candidates = ("Examiner",)
    elif u_type == "Moderator":
        candidates = ("Examiner",)
    elif u_type == "Reval 1":
        candidates = ("Moderator", "Examiner")
    elif u_type == "Reval 2":
        candidates = ("Reval 1", "Moderator", "Examiner")
    else:
        candidates = ("Examiner",)

    for cand in candidates:
        for pos in group_positions:
            if ut_list[pos] == cand:
                return pos
    return None


def calculate_moderator_change_pct(df, reval_mode=False):
    """
    Calculates Change % using Semester Total Max Marks (with fallback chain):
    - Moderation Analysis (reval_mode=False):
      Only Moderator rows, comparing Moderator against Examiner (frozen behavior).
    - Revaluation Analysis (reval_mode=True):
      Moderator (vs Examiner), Reval 1 (vs Moderator if present else Examiner),
      and Reval 2 (vs Reval 1, fallback Moderator -> Examiner).
    """
    df = df.copy()
    n_rows = len(df)
    change_vals = [""] * n_rows

    if "PRNNumber" not in df.columns or "UserType" not in df.columns or "TotalObtainedScore" not in df.columns:
        df["Change %"] = pd.Series(change_vals, index=df.index, dtype="object")
        return df

    paper_q_max = calculate_paper_max_marks(df)
    target_types = ("Moderator", "Reval 1", "Reval 2") if reval_mode else ("Moderator",)

    ut_list = [str(v).strip() for v in df["UserType"].tolist()]
    tot_list = df["TotalObtainedScore"].tolist()
    sem_max_list = df["Semester Total Max Marks"].tolist() if "Semester Total Max Marks" in df.columns else [""] * n_rows
    tot_max_list = df["Total Max Marks"].tolist() if "Total Max Marks" in df.columns else [""] * n_rows

    for group_positions in _build_index_groups(df["PRNNumber"].tolist()):
        for u_type in target_types:
            review_pos = None
            for pos in group_positions:
                if ut_list[pos] == u_type:
                    review_pos = pos
                    break
            if review_pos is None:
                continue

            base_pos = _resolve_baseline_pos(group_positions, ut_list, u_type, reval_mode=reval_mode)
            if base_pos is None:
                continue

            try:
                base_score = float(tot_list[base_pos])
                rev_score = float(tot_list[review_pos])

                # Denominator selection, in priority order:
                # 1. Semester Total Max Marks (VGMR or predicted !value!).
                sem_max_marks = 0.0
                sem_max_val = str(sem_max_list[review_pos]).strip().strip("!")
                if sem_max_val != "":
                    try:
                        sem_max_marks = float(sem_max_val)
                    except ValueError:
                        sem_max_marks = 0.0

                # 2. Fallback to Total Max Marks.
                if sem_max_marks <= 0:
                    tot_max_val = str(tot_max_list[review_pos]).strip()
                    if tot_max_val != "":
                        try:
                            sem_max_marks = float(tot_max_val)
                        except ValueError:
                            sem_max_marks = 0.0

                # 3. Fallback to sum of question max marks from column headers.
                if sem_max_marks <= 0:
                    sem_max_marks = paper_q_max

                if sem_max_marks > 0:
                    change_vals[review_pos] = round(((rev_score - base_score) / sem_max_marks) * 100.0, 2)
            except (ValueError, TypeError):
                continue

    df["Change %"] = pd.Series(change_vals, index=df.index, dtype="object")
    return df


def reorder_gmr_columns(df):
    """
    Reorders GMR and calculated columns right after TotalObtainedScore in the exact sequence:
    Semester Total Max Marks, Semester Marks, Internal Marks, Total Max Marks, Total Marks Obtained, Grade, Change %, Email
    """
    df = df.copy()
    target_tail = [
        "Semester Total Max Marks",
        "Semester Marks",
        "Internal Marks",
        "Total Max Marks",
        "Total Marks Obtained",
        "Grade",
        "Change %",
        "Email",
    ]
    if "TotalObtainedScore" in df.columns:
        cols = df.columns.tolist()
        tot_idx = cols.index("TotalObtainedScore")
        head = cols[:tot_idx + 1]
        tail = [c for c in target_tail if c in cols]
        remaining = [c for c in cols if c not in head and c not in tail]
        df = df[head + tail + remaining]
    return df


# ==================================================
# STEP 2B: PROCESS DATA FOR OUTPUT EXCEL DOWNLOAD
# ==================================================
def process_data_for_download(df, include_all_usertypes=False):
    """Applies download-specific transformations to DataFrame (vectorized / list-based)."""
    download_df = df.copy()

    if not include_all_usertypes:
        # --- "Standard" export: only Examiner + (filtered) Moderator rows ---
        if "UserType" in download_df.columns:
            ut_lower = download_df["UserType"].astype(str).str.strip().str.lower()
            download_df = download_df[~ut_lower.isin(["reval 1", "reval 2"])]

        if "PRNNumber" in download_df.columns and "UserType" in download_df.columns:
            ut_lower = download_df["UserType"].astype(str).str.strip().str.lower()
            moderator_prns = set(download_df.loc[ut_lower == "moderator", "PRNNumber"])
            keep_mask = (~download_df["PRNNumber"].isin(moderator_prns)) | (ut_lower == "moderator")
            download_df = download_df[keep_mask]

    # Replace "AB" in TotalObtainedScore with a human-readable label based on attendance.
    if "TotalObtainedScore" in download_df.columns:
        scores_raw = download_df["TotalObtainedScore"].tolist()
        att_raw = (
            download_df["MarkAttendance"].tolist()
            if "MarkAttendance" in download_df.columns
            else [""] * len(download_df)
        )
        adjusted = []
        for s_val, a_val in zip(scores_raw, att_raw):
            score = str(s_val).strip()
            if score.upper() == "AB":
                adjusted.append("UFM" if str(a_val).strip().upper() == "UFM" else "ABSENT")
            else:
                adjusted.append(score)
        download_df["TotalObtainedScore"] = adjusted

    # Drop Unwanted Columns - which set depends on which export flavour this is.
    cols_to_remove = COLUMNS_TO_DROP_FORMATTED if include_all_usertypes else COLUMNS_TO_DROP_STANDARD
    download_df = download_df.drop(columns=cols_to_remove, errors="ignore")

    # Rename Columns to the labels expected in the exported file.
    rename_map = {}
    if "Subject Name-Subject code" in download_df.columns:
        rename_map["Subject Name-Subject code"] = "Subject code"
    if "PRNNumber" in download_df.columns:
        rename_map["PRNNumber"] = "SAP ID"
    if rename_map:
        download_df = download_df.rename(columns=rename_map)

    # Formatted / Consolidated exports only: place ExamAssingment_ID immediately after SAP ID
    if include_all_usertypes and "ExamAssingment_ID" in download_df.columns and "SAP ID" in download_df.columns:
        download_df["ExamAssingment_ID"] = [
            int(float(str(v).strip())) if _RE_INT_STR.fullmatch(str(v)) else v
            for v in download_df["ExamAssingment_ID"].tolist()
        ]
        ordered = [c for c in download_df.columns if c != "ExamAssingment_ID"]
        ordered.insert(ordered.index("SAP ID") + 1, "ExamAssingment_ID")
        download_df = download_df[ordered]

    if include_all_usertypes and "Excluded Extra Marks" in download_df.columns:
        ordered = [c for c in download_df.columns if c != "Excluded Extra Marks"]
        if "Change %" in ordered:
            ordered.insert(ordered.index("Change %") + 1, "Excluded Extra Marks")
        elif "TotalObtainedScore" in ordered:
            ordered.insert(ordered.index("TotalObtainedScore") + 1, "Excluded Extra Marks")
        else:
            ordered.append("Excluded Extra Marks")
        download_df = download_df[ordered]

    download_df = download_df.reset_index(drop=True)

    # Make SrNo Continuous (1, 2, 3, ...) since rows may have been dropped/filtered above.
    if "SrNo" in download_df.columns:
        download_df["SrNo"] = range(1, len(download_df) + 1)

    return download_df


# ==================================================
# STEP 3: DISPLAY FORMATTING HELPERS
# ==================================================
def format_value(value):
    """Formats values cleanly for preview display."""
    text = str(value).strip()

    if text == "" or text.upper() == "NA" or text.upper() == "NAN":
        return "" if text == "" else "NA"

    if (text.startswith("{") and text.endswith("}")) or (text.startswith("(") and text.endswith(")")):
        return text
    cleaned_text = re.sub(r"^\+\s*", "", text)

    try:
        number = float(cleaned_text)
        if number.is_integer():
            return str(int(number))
        return f"{number:g}"
    except (TypeError, ValueError):
        return text


def highlight_rows(data, question_columns, reval_mode=False, best_k_map=None):
    """Applies Excel-aligned CSS styles for Streamlit preview table safely."""
    styles = pd.DataFrame("", index=data.index, columns=data.columns)

    if reval_mode:
        excel_row_styles = {
            "Moderator": f"background-color:#{MODERATOR_ROW_FILL};color:#000000;",
            "Reval 1": f"background-color:#{REVAL1_ROW_FILL};color:#000000;",
            "Reval 2": f"background-color:#{REVAL2_ROW_FILL};color:#000000;",
        }
    else:
        excel_row_styles = {
            "Moderator": f"background-color:#{MODERATOR_ROW_FILL};color:#000000;",
            "Reval 1": "background-color:#162456;color:#ffffff;",
            "Reval 2": "background-color:#290245;color:#ffffff;",
        }

    # Pass 1: Row background colour based on UserType + Examiner-only tan fill.
    for idx in data.index:
        if "UserType" in data.columns:
            user_type = str(data.loc[idx, "UserType"]).strip()
            if user_type in excel_row_styles:
                styles.loc[idx, :] += excel_row_styles[user_type]

    if "PRNNumber" in data.columns and "UserType" in data.columns:
        for _, group in data.groupby("PRNNumber", dropna=False):
            utypes = set(group["UserType"].astype(str).str.strip())
            if utypes == {"Examiner"}:
                for idx in group.index:
                    styles.loc[idx, :] += f"background-color:#{EXAMINER_ONLY_FILL};color:#ffffff;"

    # Pass 2: cell-level green/red highlighting against baseline row.
    if "PRNNumber" in data.columns and "UserType" in data.columns:
        for _, group in data.groupby("PRNNumber", dropna=False):
            for idx in group.index:
                u_type = str(data.loc[idx, "UserType"]).strip()
                if u_type == "Examiner":
                    continue

                _, base_row = _get_baseline_row(group, u_type, reval_mode=reval_mode)
                if base_row is None:
                    continue

                for col in question_columns:
                    if col not in data.columns:
                        continue

                    base_value = str(base_row[col]).strip()
                    current_value = str(data.loc[idx, col]).strip()

                    if base_value == "" or base_value.upper() == "NA":
                        if reval_mode and base_value.upper() == "NA" and current_value != "" and current_value.upper() != "NA":
                            styles.loc[idx, col] += INCREASE_STYLE
                        continue

                    if current_value == "" or current_value.upper() == "NA":
                        styles.loc[idx, col] += DECREASE_STYLE
                        continue

                    try:
                        base_mark = float(base_value)
                        cur_mark = float(current_value)
                    except (TypeError, ValueError):
                        continue

                    if cur_mark > base_mark:
                        styles.loc[idx, col] += INCREASE_STYLE
                    elif cur_mark < base_mark:
                        styles.loc[idx, col] += DECREASE_STYLE

                if "Grade" in data.columns:
                    base_grade = str(base_row.get("Grade", "")).strip().upper()
                    cur_grade = str(data.loc[idx, "Grade"]).strip().upper()

                    if base_grade in GRADE_RANKS and cur_grade in GRADE_RANKS:
                        if GRADE_RANKS[cur_grade] > GRADE_RANKS[base_grade]:
                            styles.loc[idx, "Grade"] += INCREASE_STYLE
                        elif GRADE_RANKS[cur_grade] < GRADE_RANKS[base_grade]:
                            styles.loc[idx, "Grade"] += DECREASE_STYLE

                if "Total Marks Obtained" in data.columns:
                    base_tot_str = str(base_row.get("Total Marks Obtained", "")).strip()
                    cur_tot_str = str(data.loc[idx, "Total Marks Obtained"]).strip()
                    if base_tot_str != "" and cur_tot_str != "":
                        try:
                            base_tot = float(base_tot_str)
                            cur_tot = float(cur_tot_str)
                            if cur_tot > base_tot:
                                styles.loc[idx, "Total Marks Obtained"] += INCREASE_STYLE
                            elif cur_tot < base_tot:
                                styles.loc[idx, "Total Marks Obtained"] += DECREASE_STYLE
                        except (ValueError, TypeError):
                            pass

                if "Change %" in data.columns:
                    chg_str = str(data.loc[idx, "Change %"]).strip()
                    if chg_str != "":
                        try:
                            chg_val = float(chg_str)
                            if chg_val > 0:
                                styles.loc[idx, "Change %"] += INCREASE_STYLE
                            elif chg_val < 0:
                                styles.loc[idx, "Change %"] += DECREASE_STYLE
                        except (ValueError, TypeError):
                            pass

    # Pass 3: Semester Marks vs TotalObtainedScore comparison.
    if "Semester Marks" in data.columns and "TotalObtainedScore" in data.columns:
        for idx in data.index:
            sem_val_str = str(data.loc[idx, "Semester Marks"]).strip()
            if sem_val_str == "" or sem_val_str.upper() == "NA":
                continue

            tot_val_str = str(data.loc[idx, "TotalObtainedScore"]).strip()
            try:
                sem_val = float(re.sub(r"^\+\s*", "", sem_val_str))
                tot_val = float(tot_val_str)
            except (ValueError, TypeError):
                continue

            if sem_val == tot_val:
                styles.loc[idx, "Semester Marks"] += "background-color:#C6EFCE;color:#000000;"
            else:
                styles.loc[idx, "Semester Marks"] += "background-color:#ff0000;color:#ffff00;"

    pure_q_cols = [c for c in question_columns if c != "TotalObtainedScore"]
    if pure_q_cols:
        resolved_best_k = best_k_map if best_k_map is not None else infer_subquestion_best_k_map(data, pure_q_cols)
        for idx, row in data.iterrows():
            _, ex_cols, counted_sum, is_half_round_up = compute_row_excluded_extra_marks(
                row, data, pure_q_cols, best_k_map=resolved_best_k
            )
            for ex_col in ex_cols:
                if ex_col in styles.columns:
                    styles.loc[idx, ex_col] += "color:#0000FF;font-weight:bold;"
            if "TotalObtainedScore" in styles.columns and counted_sum is not None and not is_half_round_up:
                tot_num = _parse_numeric_mark(row.get("TotalObtainedScore"))
                if tot_num is not None and abs(counted_sum - tot_num) > 1e-6:
                    styles.loc[idx, "TotalObtainedScore"] += "background-color:#FF0000;color:#FFFF00;font-weight:bold;"

    if "TotalObtainedScore" in data.columns:
        styles.loc[:, "TotalObtainedScore"] += "font-weight:bold;"

    return styles


def _format_preview_dataframe_for_excel_mimic(df, question_columns, best_k_map=None):
    """Formats preview strings to closely match the formatted Excel output."""
    out = df.copy()
    pure_q_cols = [c for c in question_columns if c != "TotalObtainedScore"]
    if not pure_q_cols:
        return out
    resolved_best_k = best_k_map if best_k_map is not None else infer_subquestion_best_k_map(out, pure_q_cols)
    for idx, row in out.iterrows():
        ex_val, ex_cols, _, _ = compute_row_excluded_extra_marks(
            row, out, pure_q_cols, best_k_map=resolved_best_k
        )
        for ex_col in ex_cols:
            if ex_col in out.columns:
                raw_str = str(out.loc[idx, ex_col]).strip()
                if raw_str and not (raw_str.startswith("{") and raw_str.endswith("}")):
                    out.loc[idx, ex_col] = f"{{{raw_str}}}"
        if "Excluded Extra Marks" in out.columns and ex_val != "":
            out.loc[idx, "Excluded Extra Marks"] = str(ex_val)
    return out


def style_preview(df, question_columns, hide_columns=PREVIEW_HIDDEN_COLUMNS, reval_mode=False, best_k_map=None):
    """Builds styled interactive preview table mimicking formatted Excel."""
    styled_source = _format_preview_dataframe_for_excel_mimic(df, question_columns, best_k_map=best_k_map)
    display_df = styled_source.drop(columns=hide_columns, errors="ignore").copy()
    display_df.index = range(1, len(display_df) + 1)
    return (
        display_df.style
        .format(format_value)
        .apply(
            lambda data: highlight_rows(data, question_columns, reval_mode=reval_mode, best_k_map=best_k_map),
            axis=None,
        )
    )


# ==================================================
# STEP 4: SUMMARY STATISTICS & METADATA
# ==================================================
def count_reviewers(df, user_type):
    """Number of distinct students that have a row of the given UserType."""
    if "UserType" not in df.columns or "PRNNumber" not in df.columns:
        return 0
    return (
        df[df["UserType"].astype(str).str.strip().eq(user_type)]["PRNNumber"]
        .nunique()
    )


def score_change_summary(df, review_type, reval_mode=False):
    """
    Compares review_type TotalObtainedScore against its baseline row's TotalObtainedScore:
    - Moderation Analysis (reval_mode=False): always vs Examiner.
    - Revaluation Analysis (reval_mode=True):
      * Moderator vs Examiner
      * Reval 1 vs Moderator (or Examiner if no Moderator)
      * Reval 2 vs Reval 1 (fallback Moderator -> Examiner)
    """
    increased = decreased = unchanged = 0

    if "TotalObtainedScore" not in df.columns or "UserType" not in df.columns or "PRNNumber" not in df.columns:
        return increased, decreased, unchanged

    ut_list = [str(v).strip() for v in df["UserType"].tolist()]
    tot_list = df["TotalObtainedScore"].tolist()

    for group_positions in _build_index_groups(df["PRNNumber"].tolist()):
        review_pos = None
        for pos in group_positions:
            if ut_list[pos] == review_type:
                review_pos = pos
                break
        if review_pos is None:
            continue

        base_pos = _resolve_baseline_pos(group_positions, ut_list, review_type, reval_mode=reval_mode)
        if base_pos is None:
            continue

        try:
            base_score = float(tot_list[base_pos])
            review_score = float(tot_list[review_pos])
        except (TypeError, ValueError):
            continue

        if review_score > base_score:
            increased += 1
        elif review_score < base_score:
            decreased += 1
        else:
            unchanged += 1

    return increased, decreased, unchanged


def compute_moderation_10pct_metrics(df):
    """
    Computes:
    - Moderator Count
    - Count of Moderator records with |Change %| > 10%
    - Change % (>10%) ratio & percentage
    - Eligibility for 100% Moderation (>50% threshold)
    """
    if "Change %" not in df.columns or "UserType" not in df.columns:
        return 0, 0, 0.0, False

    mod_rows = df[df["UserType"].astype(str).str.strip() == "Moderator"]
    mod_count = len(mod_rows)

    if mod_count == 0:
        return 0, 0, 0.0, False

    count_gt_10pct = 0
    for val in mod_rows["Change %"]:
        try:
            if abs(float(val)) > 10.0:
                count_gt_10pct += 1
        except (ValueError, TypeError):
            continue

    ratio_gt_10pct = (count_gt_10pct / mod_count) if mod_count > 0 else 0.0
    is_eligible_100pct_moderation = ratio_gt_10pct > 0.50

    return mod_count, count_gt_10pct, ratio_gt_10pct, is_eligible_100pct_moderation


def build_paper_info(df):
    """Builds header info line for display."""
    if df.empty:
        return ""

    semester = str(df.iloc[0].get("Semester", "")).strip()
    subject_code = str(df.iloc[0].get("Subject Name-Subject code", "")).strip()
    subject_name = str(df.iloc[0].get("SubjectName", "")).strip()

    return f"{semester}  -  {subject_code}  -  {subject_name}"


def generate_output_filename(df, idx=1, prefix="", include_date=True):
    """Generates dynamic Excel filename (with optional DD-MM-YY date suffix)."""
    date_suffix = f"_{datetime.now().strftime('%d-%m-%y')}" if include_date else ""

    if df.empty:
        return f"{prefix}Questionwise_Output_{idx}{date_suffix}.xlsx"

    subject_name = str(df.iloc[0].get("SubjectName", "Subject")).strip()
    semester_raw = str(df.iloc[0].get("Semester", "Semester")).strip()

    semester_short = re.sub(r"(?i)\bsemester\b", "Sem", semester_raw).strip()

    unique_prns = df["PRNNumber"].nunique() if "PRNNumber" in df.columns else len(df)

    filename = f"{prefix}{subject_name}_{semester_short}_{unique_prns}{date_suffix}.xlsx"
    return filename


# ==================================================
# STEP 5: EXCEL GENERATION & STYLING
# ==================================================
def sanitize_sheet_name(subject_identifier):
    """Sanitizes SubjectName / Subject Code into a valid Excel sheet name (max 31 chars)."""
    if not subject_identifier:
        return "Questionwise Data"

    name = str(subject_identifier)
    name = re.sub(r"\[[^\]]*\]", "", name)
    name = re.sub(r"[\\/?*\[\]:]", "", name)
    name = re.sub(r"\s+", " ", name).strip()

    if not name:
        name = "Questionwise Data"

    return name[:31]


def get_sheet_name_for_df(df, default_idx=1):
    """Retrieves sheet name based on 'Subject Name-Subject code' or 'SubjectName'."""
    if not df.empty:
        if "SubjectName" in df.columns and str(df.iloc[0]["SubjectName"]).strip():
            return sanitize_sheet_name(df.iloc[0]["SubjectName"])
        if "Subject Name-Subject code" in df.columns and str(df.iloc[0]["Subject Name-Subject code"]).strip():
            return sanitize_sheet_name(df.iloc[0]["Subject Name-Subject code"])
    return f"Sheet_{default_idx}"


def add_sheet_popup_validation(worksheet, is_eligible):
    """
    Applies Data Validation Input Message to cell A1.
    When a user clicks on/selects cell A1 in Excel, a dynamic floating notification pop-up appears.
    """
    if not is_eligible:
        return

    dv = DataValidation(
        type="custom",
        formula1="TRUE",
        allow_blank=True,
        showInputMessage=True,
        showErrorMessage=False,
        promptTitle="⚠️ 100% Moderation Alert",
        prompt="The 10% change in marks is observed in more than 50% of the moderated answer books. The paper is eligible for 100% Moderation."
    )
    worksheet.add_data_validation(dv)
    dv.add(worksheet["A1"])


# --------------------------------------------------
# Shared Excel-styling helpers
# --------------------------------------------------

def _thin_border():
    """Returns a Border with a thin black line on all four sides."""
    side = Side(style="thin", color="000000")
    return Border(left=side, right=side, top=side, bottom=side)


def _center_column_indices(cols, explicit_center_names):
    """
    Works out the 1-based column indices that should be center-aligned.

    Two rules combine:
      1. Any column whose name is in `explicit_center_names`.
      2. Every column from 'SAP ID' to 'TotalObtainedScore' inclusive - this
         is always the block of per-question mark columns.
    """
    indices = [i for i, name in enumerate(cols, start=1) if name in explicit_center_names]

    if "SAP ID" in cols and "TotalObtainedScore" in cols:
        sap_idx = cols.index("SAP ID") + 1
        tot_idx = cols.index("TotalObtainedScore") + 1
        indices.extend(range(sap_idx, tot_idx + 1))

    return set(indices)


def _autosize_or_fixed_width_columns(
    worksheet, fixed_width_cols=None, fixed_width=15, df=None, padding=3, min_width=10
):
    """
    Sets a fixed width for any column named in `fixed_width_cols`; every other
    column auto-sizes to fit its longest cell value (+`padding`, `min_width` minimum).
    When `df` is supplied, widths are computed directly from the DataFrame without
    walking openpyxl cell objects.
    """
    fixed_width_cols = fixed_width_cols or set()
    if df is not None:
        cols = df.columns.tolist()
        for col_idx, col_name in enumerate(cols, start=1):
            col_letter = get_column_letter(col_idx)
            col_name_str = str(col_name).strip()
            if col_name_str in fixed_width_cols:
                worksheet.column_dimensions[col_letter].width = fixed_width
            else:
                max_len = len(col_name_str)
                for val in df[col_name].tolist():
                    if val is not None:
                        v_len = len(str(val))
                        if v_len > max_len:
                            max_len = v_len
                worksheet.column_dimensions[col_letter].width = max(max_len + padding, min_width)
        return

    for col in worksheet.columns:
        col_letter = get_column_letter(col[0].column)
        col_name = str(col[0].value).strip()

        if col_name in fixed_width_cols:
            worksheet.column_dimensions[col_letter].width = fixed_width
        else:
            max_len = 0
            for cell in col:
                if cell.value is not None:
                    v_len = len(str(cell.value))
                    if v_len > max_len:
                        max_len = v_len
            worksheet.column_dimensions[col_letter].width = max(max_len + padding, min_width)


def _apply_grid_styling(
    worksheet,
    cols,
    center_col_indices,
    total_score_col_idx,
    download_df=None,
    user_type_col_idx=None,
    row_fills_by_type=None,
    header_height=None,
    data_row_height=None,
):
    """
    Applies the shared per-cell formatting pass used by every exported sheet:
      - thin border on every cell (shared Border instance)
      - bold, grey, wrapped & centered header row (row 1)
      - bold font on the 'TotalObtainedScore' column (shared Font instance)
      - center alignment on `center_col_indices`, vertical-middle on all other data cells
      - optional row heights set in the same pass (eliminating a second full-sheet traversal)
      - (formatted sheets only) row fill mapped by lowercase UserType from `row_fills_by_type`.
    """
    thin_border = _thin_border()
    bold_font = Font(bold=True)
    grey_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    center_wrap_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    center_align = Alignment(horizontal="center", vertical="center")
    vcenter_align = Alignment(vertical="center")

    ut_lower_list = None
    if row_fills_by_type and user_type_col_idx is not None and download_df is not None:
        ut_lower_list = [str(v).strip().lower() for v in download_df["UserType"].tolist()]

    n_data = len(ut_lower_list) if ut_lower_list is not None else 0
    row_dims = worksheet.row_dimensions

    for row in worksheet.iter_rows(
        min_row=1, max_row=worksheet.max_row, min_col=1, max_col=worksheet.max_column
    ):
        r_num = row[0].row
        if r_num == 1:
            if header_height is not None:
                row_dims[1].height = header_height
            for cell in row:
                cell.border = thin_border
                cell.font = bold_font
                cell.fill = grey_fill
                cell.alignment = center_wrap_align
            continue

        if data_row_height is not None:
            row_dims[r_num].height = data_row_height

        row_fill = None
        if ut_lower_list is not None:
            row_idx = r_num - 2
            if 0 <= row_idx < n_data:
                row_fill = row_fills_by_type.get(ut_lower_list[row_idx])

        for cell in row:
            cell.border = thin_border
            if row_fill is not None:
                cell.fill = row_fill
            if total_score_col_idx and cell.column == total_score_col_idx:
                cell.font = bold_font
            cell.alignment = center_align if cell.column in center_col_indices else vcenter_align


def _apply_header_highlight_fills(worksheet, cols, orange_header_cols, dark_grey_header_cols, col_idx_map=None):
    """
    Overrides the default grey header-row fill (set by _apply_grid_styling)
    for specific header cells only:
      - `orange_header_cols` get a medium orange, 60% lighter fill (FCE4D6)
      - `dark_grey_header_cols` get a 35% darker grey fill (999999)
    """
    col_idx_map = col_idx_map or {c: i + 1 for i, c in enumerate(cols)}
    orange_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    dark_grey_fill = PatternFill(start_color="999999", end_color="999999", fill_type="solid")

    for col_name in orange_header_cols:
        col_idx = col_idx_map.get(col_name)
        if col_idx is not None:
            worksheet.cell(row=1, column=col_idx).fill = orange_fill

    for col_name in dark_grey_header_cols:
        col_idx = col_idx_map.get(col_name)
        if col_idx is not None:
            worksheet.cell(row=1, column=col_idx).fill = dark_grey_fill


def _apply_change_highlighting_and_group_borders(
    worksheet, download_df, cols, bright_green_font, red_font, reval_mode=False,
    col_idx_map=None, col_data=None, sap_groups=None, ut_list=None
):
    """
    For every student (grouped by 'SAP ID'), compares each reviewer row
    (Moderator / Reval 1 / Reval 2) against its baseline row and:
      - colors question marks (including TotalObtainedScore), Grade,
        Total Marks Obtained and Change % cells green if improved, red if
        dropped or a mark disappeared
      - draws a medium-thickness bottom border under the student's last row
        so each student's block is visually separated on the sheet
    """
    if "UserType" not in download_df.columns or "SAP ID" not in download_df.columns:
        return

    col_idx_map = col_idx_map or {c: i + 1 for i, c in enumerate(cols)}
    col_data = col_data or {c: download_df[c].tolist() for c in cols}
    ut_list = ut_list if ut_list is not None else [str(v).strip() for v in col_data["UserType"]]
    sap_groups = sap_groups if sap_groups is not None else _build_index_groups(col_data["SAP ID"])

    thin_side = Side(style="thin", color="000000")
    medium_side = Side(style="medium", color="000000")
    group_bottom_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=medium_side)

    # Includes TotalObtainedScore intentionally so it receives green/red font highlighting too.
    non_q_set = set(FIXED_COLUMNS) | set(COLUMNS_TO_DROP_FORMATTED)
    q_col_specs = [(col_idx_map[c], col_data[c]) for c in cols if c not in non_q_set]

    grade_col_idx = col_idx_map.get("Grade")
    grade_data = col_data.get("Grade")
    tot_obt_col_idx = col_idx_map.get("Total Marks Obtained")
    tot_obt_data = col_data.get("Total Marks Obtained")
    chg_col_idx = col_idx_map.get("Change %")
    chg_data = col_data.get("Change %")

    max_col = worksheet.max_column

    for group_positions in sap_groups:
        if not reval_mode:
            if not any(ut_list[p] == "Examiner" for p in group_positions):
                continue

        for row_idx in group_positions:
            u_type = ut_list[row_idx]
            if u_type == "Examiner":
                continue

            base_idx = _resolve_baseline_pos(group_positions, ut_list, u_type, reval_mode=reval_mode)
            if base_idx is None:
                continue

            excel_row_num = row_idx + 2

            # --- Question-wise marks (and TotalObtainedScore) ---
            for c_idx, q_vals in q_col_specs:
                base_val_str = str(q_vals[base_idx]).strip()
                if base_val_str == "" or base_val_str.upper() == "NA":
                    continue

                cur_val_str = str(q_vals[row_idx]).strip()
                if cur_val_str == "" or cur_val_str.upper() == "NA":
                    worksheet.cell(row=excel_row_num, column=c_idx).font = red_font
                    continue

                try:
                    base_val = float(base_val_str)
                    cur_val = float(cur_val_str)
                    if cur_val > base_val:
                        worksheet.cell(row=excel_row_num, column=c_idx).font = bright_green_font
                    elif cur_val < base_val:
                        worksheet.cell(row=excel_row_num, column=c_idx).font = red_font
                except (ValueError, TypeError):
                    pass

            # --- Grade (rank comparison) ---
            if grade_col_idx is not None:
                base_grade = str(grade_data[base_idx]).strip().upper()
                cur_grade = str(grade_data[row_idx]).strip().upper()
                if base_grade in GRADE_RANKS and cur_grade in GRADE_RANKS:
                    if GRADE_RANKS[cur_grade] > GRADE_RANKS[base_grade]:
                        worksheet.cell(row=excel_row_num, column=grade_col_idx).font = bright_green_font
                    elif GRADE_RANKS[cur_grade] < GRADE_RANKS[base_grade]:
                        worksheet.cell(row=excel_row_num, column=grade_col_idx).font = red_font

            # --- Total Marks Obtained ---
            if tot_obt_col_idx is not None:
                base_tot_str = str(tot_obt_data[base_idx]).strip()
                cur_tot_str = str(tot_obt_data[row_idx]).strip()
                if base_tot_str != "" and cur_tot_str != "":
                    try:
                        base_tot = float(base_tot_str)
                        cur_tot = float(cur_tot_str)
                        if cur_tot > base_tot:
                            worksheet.cell(row=excel_row_num, column=tot_obt_col_idx).font = bright_green_font
                        elif cur_tot < base_tot:
                            worksheet.cell(row=excel_row_num, column=tot_obt_col_idx).font = red_font
                    except (ValueError, TypeError):
                        pass

            # --- Change % (sign-based) ---
            if chg_col_idx is not None:
                chg_str = str(chg_data[row_idx]).strip()
                if chg_str != "":
                    try:
                        chg_val = float(chg_str)
                        if chg_val > 0:
                            worksheet.cell(row=excel_row_num, column=chg_col_idx).font = bright_green_font
                        elif chg_val < 0:
                            worksheet.cell(row=excel_row_num, column=chg_col_idx).font = red_font
                    except (ValueError, TypeError):
                        pass

        # Thick bottom border under this student's last row, marking the end of their block.
        last_row_num = group_positions[-1] + 2
        for c_idx in range(1, max_col + 1):
            worksheet.cell(row=last_row_num, column=c_idx).border = group_bottom_border


def _apply_semester_marks_highlighting(
    worksheet, download_df, cols, green_fill, red_fill, col_idx_map=None, col_data=None
):
    """
    For every row where 'Semester Marks' is populated (Moderator rows, or an
    Examiner row with no corresponding Moderator record), compares it against
    that same row's TotalObtainedScore and flags mismatches in red/yellow with comment.
    """
    if "Semester Marks" not in download_df.columns or "TotalObtainedScore" not in download_df.columns:
        return

    col_idx_map = col_idx_map or {c: i + 1 for i, c in enumerate(cols)}
    col_data = col_data or {c: download_df[c].tolist() for c in cols}

    sem_col_idx = col_idx_map["Semester Marks"]
    sem_vals = col_data["Semester Marks"]
    tot_vals = col_data["TotalObtainedScore"]
    yellow_bold_font = Font(bold=True, color="FFFF00")

    for row_idx, (sem_raw, tot_raw) in enumerate(zip(sem_vals, tot_vals)):
        sem_val_str = str(sem_raw).strip()
        if sem_val_str == "" or sem_val_str.upper() == "NA":
            continue

        tot_val_str = str(tot_raw).strip()
        try:
            sem_val = float(sem_val_str[1:].lstrip() if sem_val_str.startswith("+") else sem_val_str)
            tot_val = float(tot_val_str)
        except (ValueError, TypeError):
            continue

        if sem_val != tot_val:
            cell = worksheet.cell(row=row_idx + 2, column=sem_col_idx)
            cell.fill = red_fill
            cell.font = yellow_bold_font
            cell.comment = Comment(
                f"Semester Marks ({_fmt_num_clean(sem_val)}) does not match Total Obtained Score ({_fmt_num_clean(tot_val)}).",
                "Questionwise Checker",
            )


def _to_float_or_none(value):
    """Parses a cell value (allowing a leading '+') into a float, or None if blank / non-numeric."""
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return None if math.isnan(value) else float(value)
    s = str(value).strip()
    if not s:
        return None
    if s[0] == "+":
        s = s[1:].lstrip()
    try:
        num = float(s)
        return None if math.isnan(num) else num
    except (ValueError, TypeError):
        return None


def _apply_total_and_grade_validation(worksheet, download_df, cols, col_idx_map=None, col_data=None):
    """
    Excel-only validation highlights (red fill + bold yellow font):
      - Total Marks Obtained must equal Semester Marks + Internal Marks
      - Grade must equal the grade derived from Total Marks Obtained / Total Max Marks
    """
    col_idx_map = col_idx_map or {c: i + 1 for i, c in enumerate(cols)}
    col_data = col_data or {c: download_df[c].tolist() for c in cols}

    has_total = "Total Marks Obtained" in col_idx_map
    if not has_total:
        return

    can_check_total = "Semester Marks" in col_idx_map and "Internal Marks" in col_idx_map
    can_check_grade = "Grade" in col_idx_map and "Total Max Marks" in col_idx_map
    if not can_check_total and not can_check_grade:
        return

    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    yellow_bold_font = Font(bold=True, color="FFFF00")

    tot_obt_col_idx = col_idx_map["Total Marks Obtained"]
    tot_obt_list = col_data["Total Marks Obtained"]
    sem_list = col_data.get("Semester Marks")
    int_list = col_data.get("Internal Marks")
    grade_col_idx = col_idx_map.get("Grade")
    grade_list = col_data.get("Grade")
    tot_max_list = col_data.get("Total Max Marks")

    for row_idx, raw_tot_obt in enumerate(tot_obt_list):
        total_obtained = _to_float_or_none(raw_tot_obt)
        if total_obtained is None:
            continue

        if can_check_total:
            semester = _to_float_or_none(str(sem_list[row_idx]).strip("!"))
            if semester is not None:
                internal = _to_float_or_none(int_list[row_idx])
                expected_total = semester + (internal or 0.0)
                if abs(expected_total - total_obtained) > 0.005:
                    cell = worksheet.cell(row=row_idx + 2, column=tot_obt_col_idx)
                    cell.fill = red_fill
                    cell.font = yellow_bold_font
                    cell.comment = Comment(
                        f"Total Marks Obtained ({_fmt_num_clean(total_obtained)}) != Semester Marks + Internal Marks ({_fmt_num_clean(expected_total)}).",
                        "Questionwise Checker",
                    )

        if can_check_grade:
            shown_grade = str(grade_list[row_idx]).strip()
            if shown_grade != "":
                expected_grade = calculate_grade(total_obtained, tot_max_list[row_idx])
                if expected_grade != "" and shown_grade.upper() != expected_grade.upper():
                    cell = worksheet.cell(row=row_idx + 2, column=grade_col_idx)
                    cell.fill = red_fill
                    cell.font = yellow_bold_font
                    cell.comment = Comment(
                        f"Grade '{shown_grade}' does not match calculated grade '{expected_grade}' from marks percentage.",
                        "Questionwise Checker",
                    )


def _is_zero_after_marks(baseline_val, reviewer_val):
    """True when the reviewer awarded 0 for a question where the baseline awarded non-zero marks."""
    base_num = _to_float_or_none(baseline_val)
    rev_num = _to_float_or_none(reviewer_val)
    if base_num is None or rev_num is None:
        return False
    return rev_num == 0 and base_num != 0


# Pre-allocated PatternFill objects for the 7 SAP ID score-change tiers.
_SAP_NO_CHANGE_PATTERN = PatternFill(
    start_color=SAP_NO_CHANGE_FILL, end_color=SAP_NO_CHANGE_FILL, fill_type="solid"
)
_SAP_INCREASE_PATTERNS = tuple(
    PatternFill(start_color=c, end_color=c, fill_type="solid") for c in SAP_INCREASE_FILLS
)
_SAP_DECREASE_PATTERNS = tuple(
    PatternFill(start_color=c, end_color=c, fill_type="solid") for c in SAP_DECREASE_FILLS
)


def _change_fill(diff, change_pct):
    """
    Picks a pre-allocated SAP ID fill from the Baseline -> Reviewer score change.
    diff > 0  -> pastel green (light/medium/darker by |Change %|)
    diff < 0  -> pastel red   (light/medium/darker by |Change %|)
    diff == 0 -> pastel blue
    A missing/non-numeric Change % falls back to the lightest tier.
    """
    if diff == 0:
        return _SAP_NO_CHANGE_PATTERN

    try:
        magnitude = abs(float(str(change_pct).strip()))
    except (ValueError, TypeError):
        magnitude = 0.0

    low, high = CHANGE_TIER_LIMITS
    tier = 0 if magnitude <= low else (1 if magnitude <= high else 2)
    return (_SAP_INCREASE_PATTERNS if diff > 0 else _SAP_DECREASE_PATTERNS)[tier]


def _apply_enhanced_formatting(
    worksheet, download_df, cols, bright_green_font, reval_mode=False, best_k_map=None,
    col_idx_map=None, col_data=None, sap_groups=None, ut_list=None, precomputed_excluded=None
):
    """
    Extra formatting pass for the Formatted File / Consolidated Excel. Runs LAST,
    after all existing styling and column auto-sizing:
      - fixed column widths (question columns + SrNo/Subject code/SubjectName/SAP ID/UserType/score)
      - single combined pass over student groups for:
          * NA / 0 mismatch yellow fill and NA->marks bright green bold font
          * Tan fill on rows of Examiner-only students
          * SAP ID fill by score change (student-block in Moderation, row-specific in Revaluation)
          * Red SAP ID fill on the exact (baseline, reviewer) row pair where NA/0 mismatch occurred
      - Total Marks Obtained / Grade validation highlights (red fill + bold yellow font)
      - thick vertical borders between main question groups and around the score column
      - excluded sub-question {values} (reusing precomputed excluded info when provided)
      - predicted Semester Total Max Marks (!number!) bold gray styling
      - rename 'TotalObtainedScore' and 'ExamAssingment_ID' header labels last
    """
    col_idx_map = col_idx_map or {c: i + 1 for i, c in enumerate(cols)}
    col_data = col_data or {c: download_df[c].tolist() for c in cols}
    question_cols = _get_pure_question_columns(cols)

    # 1. Fixed widths: question-wise mark columns, then the named columns.
    for q_col in question_cols:
        worksheet.column_dimensions[get_column_letter(col_idx_map[q_col])].width = QUESTION_COL_WIDTH
    for col_name, width in FIXED_COLUMN_WIDTHS.items():
        c_idx = col_idx_map.get(col_name)
        if c_idx is not None:
            worksheet.column_dimensions[get_column_letter(c_idx)].width = width

    # 2, 3, 4, 5 & 5b. Combined single pass over student groups.
    has_sap_and_ut = "UserType" in col_idx_map and "SAP ID" in col_idx_map
    if has_sap_and_ut:
        ut_list = ut_list if ut_list is not None else [str(v).strip() for v in col_data["UserType"]]
        sap_groups = sap_groups if sap_groups is not None else _build_index_groups(col_data["SAP ID"])
        sap_col_idx = col_idx_map["SAP ID"]
        max_col = worksheet.max_column

        yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        tan_fill = PatternFill(start_color=EXAMINER_ONLY_FILL, end_color=EXAMINER_ONLY_FILL, fill_type="solid")
        red_sap_fill = PatternFill(start_color=NA_MISMATCH_SAP_FILL, end_color=NA_MISMATCH_SAP_FILL, fill_type="solid")

        checked_types = ("Moderator", "Reval 1", "Reval 2") if reval_mode else ("Moderator",)
        q_col_specs = [(col_idx_map[c], col_data[c]) for c in question_cols]
        has_tot_score = "TotalObtainedScore" in col_idx_map
        tot_data = col_data.get("TotalObtainedScore")
        chg_data = col_data.get("Change %")

        for group_positions in sap_groups:
            # 4. Examiner-only students -> Tan fill across the whole row.
            if all(ut_list[p] == "Examiner" for p in group_positions):
                for row_idx in group_positions:
                    r_num = row_idx + 2
                    for col_idx in range(1, max_col + 1):
                        cell = worksheet.cell(row=r_num, column=col_idx)
                        if cell.fill is None or cell.fill.fill_type is None:
                            cell.fill = tan_fill
                continue

            # 2 & 3. Reviewer vs Baseline "NA" and 0-after-marks handling.
            red_sap_rows = set()
            if q_col_specs:
                for row_idx in group_positions:
                    u_type = ut_list[row_idx]
                    if u_type not in checked_types:
                        continue

                    base_idx = _resolve_baseline_pos(group_positions, ut_list, u_type, reval_mode=reval_mode)
                    if base_idx is None:
                        continue

                    excel_row_num = row_idx + 2
                    na_hit = False

                    for c_idx, q_vals in q_col_specs:
                        base_val = str(q_vals[base_idx]).strip()
                        rev_val = str(q_vals[row_idx]).strip()
                        base_upper = base_val.upper()
                        rev_upper = rev_val.upper()

                        if base_val != "" and base_upper != "NA" and (
                            rev_upper == "NA" or _is_zero_after_marks(base_val, rev_val)
                        ):
                            worksheet.cell(row=excel_row_num, column=c_idx).fill = yellow_fill
                            na_hit = True
                        elif base_upper == "NA" and rev_val != "" and rev_upper != "NA":
                            worksheet.cell(row=excel_row_num, column=c_idx).font = bright_green_font

                    if na_hit:
                        red_sap_rows.add(base_idx)
                        red_sap_rows.add(row_idx)

            # 5. SAP ID colour by score change.
            if has_tot_score:
                if not reval_mode:
                    ex_pos = next((p for p in group_positions if ut_list[p] == "Examiner"), None)
                    mod_pos = next((p for p in group_positions if ut_list[p] == "Moderator"), None)
                    if ex_pos is not None and mod_pos is not None:
                        try:
                            ex_score = float(tot_data[ex_pos])
                            mod_score = float(tot_data[mod_pos])
                            chg_val = chg_data[mod_pos] if chg_data is not None else ""
                            fill = _change_fill(mod_score - ex_score, chg_val)
                            for row_idx in group_positions:
                                worksheet.cell(row=row_idx + 2, column=sap_col_idx).fill = fill
                        except (ValueError, TypeError):
                            pass
                else:
                    examiner_colored = False
                    for row_idx in group_positions:
                        u_type = ut_list[row_idx]
                        if u_type not in ("Moderator", "Reval 1", "Reval 2"):
                            continue

                        base_idx = _resolve_baseline_pos(group_positions, ut_list, u_type, reval_mode=True)
                        if base_idx is None:
                            continue

                        try:
                            base_score = float(tot_data[base_idx])
                            cur_score = float(tot_data[row_idx])
                        except (ValueError, TypeError):
                            continue

                        chg_val = chg_data[row_idx] if chg_data is not None else ""
                        fill = _change_fill(cur_score - base_score, chg_val)
                        worksheet.cell(row=row_idx + 2, column=sap_col_idx).fill = fill

                        if not examiner_colored and ut_list[base_idx] == "Examiner":
                            worksheet.cell(row=base_idx + 2, column=sap_col_idx).fill = fill
                            examiner_colored = True

            # 5b. Red SAP ID overrides score-change fill on NA/0 mismatch row pairs.
            for row_idx in red_sap_rows:
                worksheet.cell(row=row_idx + 2, column=sap_col_idx).fill = red_sap_fill

    # 5c. Total Marks Obtained (= Semester Marks + Internal Marks) and Grade validation.
    _apply_total_and_grade_validation(worksheet, download_df, cols, col_idx_map=col_idx_map, col_data=col_data)

    # 6. Thick vertical borders (top/bottom of each cell are preserved, cached Border objects).
    thick_side = Side(style="thick", color="000000")
    border_cache = {}
    max_row = worksheet.max_row

    def _thick_vertical(col_idx, left=False, right=False):
        for r in range(1, max_row + 1):
            cell = worksheet.cell(row=r, column=col_idx)
            b = cell.border
            key = (
                b.left.style if b.left else None,
                b.right.style if b.right else None,
                b.top.style if b.top else None,
                b.bottom.style if b.bottom else None,
                left,
                right,
            )
            new_b = border_cache.get(key)
            if new_b is None:
                new_b = Border(
                    left=thick_side if left else b.left,
                    right=thick_side if right else b.right,
                    top=b.top,
                    bottom=b.bottom,
                )
                border_cache[key] = new_b
            cell.border = new_b

    # 6a. Between main question groups (Q1 | Q2 | Q3 | ... across all numbering styles).
    q_groups_spans = []
    prev_key = None
    for q_col in question_cols:
        col_idx = col_idx_map[q_col]
        q_info = parse_question_column_info(q_col)
        key = q_info["main_q"] if q_info else q_col
        if q_groups_spans and key == prev_key and col_idx == q_groups_spans[-1][1] + 1:
            q_groups_spans[-1][1] = col_idx
        else:
            q_groups_spans.append([col_idx, col_idx])
        prev_key = key
    for g_i, (first_idx, last_idx) in enumerate(q_groups_spans):
        if g_i > 0:
            _thick_vertical(first_idx, left=True)
        if g_i < len(q_groups_spans) - 1:
            _thick_vertical(last_idx, right=True)

    # 6b. Both sides of the Total Obtained Score column.
    tot_col_idx = col_idx_map.get("TotalObtainedScore")
    if tot_col_idx is not None:
        _thick_vertical(tot_col_idx, left=True, right=True)

    # 5d. Indicate excluded (uncounted) sub-question values in {} preserving original string format
    #     with blue font, show (0.25)/(0.5) when rounded, and validate non-excluded sum == TotalObtainedScore.
    if question_cols:
        error_red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
        blue_bold_font = Font(bold=True, color="0000FF")
        yellow_error_bold_font = Font(bold=True, color="FFFF00")
        ex_extra_col_idx = col_idx_map.get("Excluded Extra Marks")
        tot_data = col_data.get("TotalObtainedScore")

        if precomputed_excluded is not None and len(precomputed_excluded) == len(download_df):
            excluded_rows = precomputed_excluded
        else:
            resolved_best_k = (
                best_k_map if best_k_map is not None else infer_subquestion_best_k_map(download_df, question_cols)
            )
            excluded_rows = compute_all_rows_excluded_extra_marks(
                download_df, question_cols, best_k_map=resolved_best_k
            )

        for row_idx, (ex_val, ex_cols, counted_sum, is_half_round_up) in enumerate(excluded_rows):
            r_num = row_idx + 2
            for ex_col in ex_cols:
                c_idx = col_idx_map.get(ex_col)
                if c_idx is not None:
                    cell = worksheet.cell(row=r_num, column=c_idx)
                    raw_str = str(col_data[ex_col][row_idx]).strip()
                    if raw_str == "":
                        raw_str = str(cell.value or "").strip()
                    if raw_str and not (raw_str.startswith("{") and raw_str.endswith("}")):
                        cell.value = f"{{{raw_str}}}"
                    cell.font = blue_bold_font

            if ex_extra_col_idx is not None and ex_val != "":
                worksheet.cell(row=r_num, column=ex_extra_col_idx).value = str(ex_val)

            if tot_col_idx is not None and counted_sum is not None and not is_half_round_up:
                tot_num = _parse_numeric_mark(tot_data[row_idx])
                if tot_num is not None and abs(counted_sum - tot_num) > 1e-6:
                    tot_cell = worksheet.cell(row=r_num, column=tot_col_idx)
                    tot_cell.fill = error_red_fill
                    tot_cell.font = yellow_error_bold_font
                    tot_cell.comment = Comment(
                        f"Total Obtained Score ({_fmt_num_clean(tot_num)}) != Non-Excluded Sub-Question Total ({_fmt_num_clean(counted_sum)}).",
                        "Questionwise Checker",
                    )

    # 5e. Bold gray text on predicted Semester Total Max Marks (!number!).
    sem_max_col_idx = col_idx_map.get("Semester Total Max Marks")
    if sem_max_col_idx is not None:
        gray_bold_font = Font(bold=True, color="7F7F7F")
        sem_max_data = col_data["Semester Total Max Marks"]
        for row_idx, val in enumerate(sem_max_data):
            c_txt = str(val or "").strip()
            if c_txt.startswith("!") and c_txt.endswith("!"):
                worksheet.cell(row=row_idx + 2, column=sem_max_col_idx).font = gray_bold_font

    # 8. Rename the header labels last (all column lookups above use the original names).
    if tot_col_idx is not None:
        worksheet.cell(row=1, column=tot_col_idx).value = TOTAL_SCORE_LABEL
    assign_col_idx = col_idx_map.get("ExamAssingment_ID")
    if assign_col_idx is not None:
        worksheet.cell(row=1, column=assign_col_idx).value = ASSIGNMENT_ID_LABEL


def _style_formatted_worksheet(
    worksheet, df, download_df, reval_mode=False, best_k_map=None, precomputed_excluded=None
):
    """
    Shared styling pipeline for both individual Formatted Excel files and
    each sheet of the Consolidated Multi-Sheet Excel workbook.
    """
    worksheet.views.sheetView[0].showGridLines = False
    worksheet.freeze_panes = "G2"          # Freeze header row + first 6 identifying columns (incl. ExamAssingment_ID).

    row_fills_by_type = {
        "moderator": PatternFill(start_color=MODERATOR_ROW_FILL, end_color=MODERATOR_ROW_FILL, fill_type="solid"),
    }
    if reval_mode:
        row_fills_by_type["reval 1"] = PatternFill(
            start_color=REVAL1_ROW_FILL, end_color=REVAL1_ROW_FILL, fill_type="solid"
        )
        row_fills_by_type["reval 2"] = PatternFill(
            start_color=REVAL2_ROW_FILL, end_color=REVAL2_ROW_FILL, fill_type="solid"
        )

    bright_green_font = Font(color="00B050", bold=True)
    red_font = Font(color="FF4500", bold=True)
    sem_marks_green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    sem_marks_red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    cols = download_df.columns.tolist()
    col_idx_map = {c: i + 1 for i, c in enumerate(cols)}
    col_data = {c: download_df[c].tolist() for c in cols}
    ut_list = [str(v).strip() for v in col_data["UserType"]] if "UserType" in col_data else None
    sap_groups = _build_index_groups(col_data["SAP ID"]) if "SAP ID" in col_data else None

    fixed_10_cols = {
        "Semester Total Max Marks", "Semester Marks", "Internal Marks",
        "Total Max Marks", "Total Marks Obtained", "Grade", "Change %", "Excluded Extra Marks"
    }
    align_center_col_names = {
        "SrNo", "Subject code", "Grade", "Internal Marks", "Semester Marks",
        "Total Max Marks", "Semester Total Max Marks", "Total Marks Obtained", "Change %", "Excluded Extra Marks"
    }

    center_col_indices = _center_column_indices(cols, align_center_col_names)
    total_score_col_idx = col_idx_map.get("TotalObtainedScore")
    user_type_col_idx = (col_idx_map["UserType"] - 1) if "UserType" in col_idx_map else None

    # Basic styling + UserType row fills + final row heights + vertical-middle alignment (single pass).
    _apply_grid_styling(
        worksheet, cols, center_col_indices, total_score_col_idx,
        download_df=download_df, user_type_col_idx=user_type_col_idx, row_fills_by_type=row_fills_by_type,
        header_height=HEADER_ROW_HEIGHT, data_row_height=EXCEL_ROW_HEIGHT,
    )

    # Green/red change highlighting + thick per-student borders.
    _apply_change_highlighting_and_group_borders(
        worksheet, download_df, cols, bright_green_font, red_font, reval_mode=reval_mode,
        col_idx_map=col_idx_map, col_data=col_data, sap_groups=sap_groups, ut_list=ut_list,
    )

    # Semester Marks vs TotalObtainedScore match/mismatch cell fill (unchanged across modes).
    _apply_semester_marks_highlighting(
        worksheet, download_df, cols, sem_marks_green_fill, sem_marks_red_fill,
        col_idx_map=col_idx_map, col_data=col_data,
    )

    # Header cell fills: GMR/Change % columns -> medium orange (60% lighter);
    # TotalObtainedScore -> 35% darker grey.
    _apply_header_highlight_fills(worksheet, cols, fixed_10_cols, {"TotalObtainedScore"}, col_idx_map=col_idx_map)

    # Interactive pop-up Data Validation message (Moderation Analysis only; suppressed in Revaluation Analysis).
    if not reval_mode:
        _, _, _, is_eligible = compute_moderation_10pct_metrics(df)
        add_sheet_popup_validation(worksheet, is_eligible)

    # Auto-size columns from DataFrame, except the GMR/Change % block which gets a fixed width of 10.
    _autosize_or_fixed_width_columns(worksheet, fixed_width_cols=fixed_10_cols, fixed_width=10, df=download_df)

    # Extra formatting (question widths, NA/score-change highlights, borders, excluded marks).
    _apply_enhanced_formatting(
        worksheet, download_df, cols, bright_green_font, reval_mode=reval_mode, best_k_map=best_k_map,
        col_idx_map=col_idx_map, col_data=col_data, sap_groups=sap_groups, ut_list=ut_list,
        precomputed_excluded=precomputed_excluded,
    )


def to_excel_bytes(df):
    """
    Standard clean output for individual Cleaned File & College ZIP (Moderation Analysis only):
      - No GMR columns or 'Excluded Extra Marks'
      - Question columns fixed to width 10; all other columns auto-fitted without filter dropdowns
      - Wrapped header row height (45 pt) so width-10 question labels stay readable
    """
    download_df = process_data_for_download(df, include_all_usertypes=False)
    buffer = io.BytesIO()

    sheet_name = "Questionwise Data"
    if not df.empty and "SubjectName" in df.columns:
        subj = str(df.iloc[0]["SubjectName"]).strip()
        if subj:
            sheet_name = sanitize_sheet_name(subj)

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        download_df.to_excel(writer, index=False, sheet_name=sheet_name)

        worksheet = writer.sheets[sheet_name]

        worksheet.views.sheetView[0].showGridLines = False
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = None  # Ensure AutoFilter is explicitly disabled.

        cols = download_df.columns.tolist()
        question_cols = set(_get_pure_question_columns(cols))
        center_col_indices = _center_column_indices(cols, {"SrNo", "Subject code"})
        total_score_col_idx = cols.index("TotalObtainedScore") + 1 if "TotalObtainedScore" in cols else None

        _apply_grid_styling(
            worksheet, cols, center_col_indices, total_score_col_idx,
            header_height=HEADER_ROW_HEIGHT, data_row_height=EXCEL_ROW_HEIGHT,
        )
        _autosize_or_fixed_width_columns(
            worksheet,
            fixed_width_cols=question_cols,
            fixed_width=QUESTION_COL_WIDTH,
            df=download_df,
            padding=2,
            min_width=6,
        )

    return buffer.getvalue()


def to_excel_bytes_formatted(df, reval_mode=False, best_k_map=None, precomputed_excluded=None):
    """
    Formatted output Excel containing all kept UserTypes, GMR columns, Change %,
    Excluded Extra Marks, conditional formatting, borders, and validation comments.
    """
    download_df = process_data_for_download(df, include_all_usertypes=True)
    buffer = io.BytesIO()

    sheet_name = get_sheet_name_for_df(df)

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        download_df.to_excel(writer, index=False, sheet_name=sheet_name)
        worksheet = writer.sheets[sheet_name]
        _style_formatted_worksheet(
            worksheet, df, download_df,
            reval_mode=reval_mode, best_k_map=best_k_map, precomputed_excluded=precomputed_excluded,
        )

    return buffer.getvalue()


def create_consolidated_multi_sheet_excel(dfs_list, reval_mode=False):
    """
    Clubs all processed dataframes into a single Excel workbook with separate
    formatted sheets named by SubjectName / Subject Code.
    Each entry in `dfs_list` may be:
      - `(df, orig_name)`
      - `(df, orig_name, best_k_map)`
      - `(df, orig_name, best_k_map, precomputed_excluded)`
    """
    buffer = io.BytesIO()
    used_sheet_names = set()

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for idx, item in enumerate(dfs_list, start=1):
            if len(item) == 4:
                df, _, best_k_map, precomputed_excluded = item
            elif len(item) == 3:
                df, _, best_k_map = item
                precomputed_excluded = None
            else:
                df, _ = item
                best_k_map = None
                precomputed_excluded = None

            download_df = process_data_for_download(df, include_all_usertypes=True)

            # Ensure sheet names are unique within the workbook (Excel forbids duplicates).
            base_sheet_name = get_sheet_name_for_df(df, idx)
            sheet_name = base_sheet_name
            counter = 1
            while sheet_name in used_sheet_names:
                sheet_name = f"{base_sheet_name[:28]}_{counter}"
                counter += 1
            used_sheet_names.add(sheet_name)

            download_df.to_excel(writer, index=False, sheet_name=sheet_name)
            worksheet = writer.sheets[sheet_name]
            _style_formatted_worksheet(
                worksheet, df, download_df,
                reval_mode=reval_mode, best_k_map=best_k_map, precomputed_excluded=precomputed_excluded,
            )

    return buffer.getvalue()


def create_zip_file(excel_files):
    """Creates a ZIP archive containing multiple Excel file bytes with unique entry names."""
    zip_buffer = io.BytesIO()
    seen_names = {}
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
        for filename, file_bytes in excel_files:
            key = filename.lower()
            if key not in seen_names:
                seen_names[key] = 1
                unique_name = filename
            else:
                seen_names[key] += 1
                stem, ext = os.path.splitext(filename)
                unique_name = f"{stem}_{seen_names[key]}{ext}"
            zip_file.writestr(unique_name, file_bytes)
    return zip_buffer.getvalue()


# ==================================================
# CACHED PROCESSING LAYER (STREAMLIT PERFORMANCE)
# ==================================================
@_st_cache_data(max_entries=10, ttl=1800, show_spinner=False)
def _load_gmr_cached(gmr_bytes):
    """Caches VGMR decryption & parsing across Streamlit reruns."""
    if not gmr_bytes:
        return None
    df, _ = decrypt_and_load(gmr_bytes)
    return df


@_st_cache_data(max_entries=60, ttl=1800, show_spinner=False)
def _process_single_file_cached(file_bytes, file_name, gmr_bytes, is_reval_mode, today_str):
    """
    End-to-end cached processing for one uploaded Questionwise Excel file.
    Avoids re-decrypting, re-computing best_k / excluded marks, and rebuilding Excel
    outputs on every button click or expander toggle.
    """
    try:
        df, used_password = decrypt_and_load(file_bytes)
        if df is None:
            return {"status": "error", "message": f"`{file_name}`: Unable to open. Password not recognised."}

        df = clean_and_sort(df)
        if df.empty:
            return {"status": "warning", "message": f"`{file_name}`: No valid student rows found."}

        if "PRNNumber" not in df.columns or "UserType" not in df.columns:
            return {"status": "error", "message": f"`{file_name}`: Missing required 'PRNNumber' or 'UserType' columns."}

        gmr_df = _load_gmr_cached(gmr_bytes) if gmr_bytes else None

        # Infer best_k_map on the FULL paper BEFORE any Revaluation student filtering
        # so sub-question counting and predicted Semester Total Max Marks stay 100% accurate.
        pure_question_columns = _get_pure_question_columns(df)
        full_best_k_map = infer_subquestion_best_k_map(df, pure_question_columns)

        # Apply GMR lookup, predicted Semester Total Max Marks, Change %, reorder, and Excluded Extra Marks ONCE.
        df = apply_gmr_lookup(df, gmr_df)
        df = apply_predicted_semester_total_max_marks(df, pure_question_columns, best_k_map=full_best_k_map)
        df = calculate_moderator_change_pct(df, reval_mode=is_reval_mode)
        df = reorder_gmr_columns(df)
        df, full_excluded_details = add_excluded_extra_marks_column(
            df, pure_question_columns, best_k_map=full_best_k_map, return_details=True
        )

        total_students_all = df["PRNNumber"].nunique()

        if is_reval_mode:
            reval_mask = df["UserType"].astype(str).str.strip().str.lower().isin(["reval 1", "reval 2"])
            reval_prns = set(df.loc[reval_mask, "PRNNumber"].unique())
            if not reval_prns:
                return {
                    "status": "info",
                    "message": (
                        f"**{build_paper_info(df)}** (`{file_name}`): No students with Reval 1 or Reval 2 rows found "
                        f"(out of {total_students_all} total students). Skipped."
                    ),
                }
            keep_mask = df["PRNNumber"].isin(reval_prns)
            active_df = df[keep_mask].reset_index(drop=True)
            active_excluded = [d for d, keep in zip(full_excluded_details, keep_mask.tolist()) if keep]
        else:
            active_df = df
            active_excluded = full_excluded_details

        # --- Summary statistics ---
        total_students = active_df["PRNNumber"].nunique()
        moderation_count = count_reviewers(active_df, "Moderator")
        reval1_count = count_reviewers(active_df, "Reval 1")
        reval2_count = count_reviewers(active_df, "Reval 2")

        moderator_positive, moderator_negative, moderator_no_change = score_change_summary(
            active_df, "Moderator", reval_mode=is_reval_mode
        )
        reval1_positive, reval1_negative, reval1_no_change = score_change_summary(
            active_df, "Reval 1", reval_mode=is_reval_mode
        )
        reval2_positive, reval2_negative, reval2_no_change = score_change_summary(
            active_df, "Reval 2", reval_mode=is_reval_mode
        )

        subject_name = str(active_df.iloc[0].get("SubjectName", "")).strip() or file_name
        semester_raw = str(active_df.iloc[0].get("Semester", "")).strip()
        semester_short = _RE_SEMESTER_WORD.sub("Sem", semester_raw).strip()
        paper_info = build_paper_info(active_df)

        result_entry = {
            "orig_name": file_name,
            "used_password": used_password,
            "paper_info": paper_info,
            "subject_name": subject_name,
            "semester_short": semester_short,
            "total_students_all": total_students_all,
            "total_students": total_students,
            "moderation_count": moderation_count,
            "reval1_count": reval1_count,
            "reval2_count": reval2_count,
            "moderator_positive": moderator_positive,
            "moderator_negative": moderator_negative,
            "moderator_no_change": moderator_no_change,
            "reval1_positive": reval1_positive,
            "reval1_negative": reval1_negative,
            "reval1_no_change": reval1_no_change,
            "reval2_positive": reval2_positive,
            "reval2_negative": reval2_negative,
            "reval2_no_change": reval2_no_change,
            "mod_cnt": 0,
            "cnt_gt_10": 0,
            "ratio_gt_10": 0.0,
            "is_eligible": False,
            "out_filename": None,
            "out_bytes_clean": None,
            "out_filename_fmt": None,
            "out_bytes_fmt": None,
        }

        if not is_reval_mode:
            mod_cnt, cnt_gt_10, ratio_gt_10, is_eligible = compute_moderation_10pct_metrics(active_df)
            # Cleaned File & College ZIP: NO date in filename, NO 'Excluded Extra Marks', Q-cols width 10, no filter.
            out_bytes_clean = to_excel_bytes(active_df)
            out_filename = generate_output_filename(active_df, include_date=False)

            # Formatted File: KEEP date in filename and full formatting (reusing precomputed excluded marks).
            out_bytes_fmt = to_excel_bytes_formatted(
                active_df, reval_mode=False, best_k_map=full_best_k_map, precomputed_excluded=active_excluded
            )
            out_filename_fmt = generate_output_filename(active_df, prefix="Formatted_", include_date=True)

            result_entry.update({
                "mod_cnt": mod_cnt,
                "cnt_gt_10": cnt_gt_10,
                "ratio_gt_10": ratio_gt_10,
                "is_eligible": is_eligible,
                "out_filename": out_filename,
                "out_bytes_clean": out_bytes_clean,
                "out_filename_fmt": out_filename_fmt,
                "out_bytes_fmt": out_bytes_fmt,
            })
        else:
            # Revaluation Formatted File: KEEP date in filename.
            out_bytes_fmt = to_excel_bytes_formatted(
                active_df, reval_mode=True, best_k_map=full_best_k_map, precomputed_excluded=active_excluded
            )
            out_filename_fmt = generate_output_filename(active_df, prefix="Reval_Formatted_", include_date=True)

            result_entry.update({
                "out_filename_fmt": out_filename_fmt,
                "out_bytes_fmt": out_bytes_fmt,
            })

        return {
            "status": "ok",
            "result_entry": result_entry,
            "active_df": active_df,
            "best_k_map": full_best_k_map,
            "excluded_details": active_excluded,
        }

    except Exception as error:
        return {"status": "error", "message": f"Error processing file `{file_name}`: {error}"}


@_st_cache_data(max_entries=20, ttl=1800, show_spinner=False)
def _build_zip_cached(excel_files_tuple):
    """Caches ZIP archive assembly across Streamlit reruns."""
    return create_zip_file(excel_files_tuple)


@_st_cache_data(max_entries=20, ttl=1800, show_spinner=False)
def _build_consolidated_cached(file_payloads_tuple, gmr_bytes, is_reval_mode, today_str):
    """Caches Consolidated Multi-Sheet Excel workbook generation across Streamlit reruns."""
    dfs_for_multi_sheet = []
    for f_bytes, f_name in file_payloads_tuple:
        cached = _process_single_file_cached(f_bytes, f_name, gmr_bytes, is_reval_mode, today_str)
        if cached.get("status") == "ok":
            dfs_for_multi_sheet.append((
                cached["active_df"],
                f_name,
                cached["best_k_map"],
                cached["excluded_details"],
            ))
    if not dfs_for_multi_sheet:
        return b""
    return create_consolidated_multi_sheet_excel(dfs_for_multi_sheet, reval_mode=is_reval_mode)


# ==================================================
# MAIN ENTRY POINT
# ==================================================
def show():
    """Render the Questionwise Checker page in Streamlit (compact Option A layout)."""
    st.title("📝 Questionwise Checker")
    st.caption("Upload password-protected or unprotected Excel files.")

    # Analysis Mode Toggle.
    analysis_mode = st.radio(
        "Analysis Mode",
        options=["Moderation Analysis", "Revaluation Analysis"],
        horizontal=True,
        help=(
            "Moderation Analysis: Standard workflow for all students (Cleaned, Formatted, ZIP & Consolidated outputs). "
            "Revaluation Analysis: Filters to students with Reval 1 and/or Reval 2 rows and generates Formatted & Consolidated outputs only."
        ),
    )
    is_reval_mode = (analysis_mode == "Revaluation Analysis")

    # Side-by-side Upload Controls.
    col_up1, col_up2 = st.columns(2)

    with col_up1:
        uploaded_files = st.file_uploader(
            "Upload Questionwise Excel/Excels",
            type=["xlsx"],
            accept_multiple_files=True
        )

    with col_up2:
        gmr_file = st.file_uploader(
            "Upload VGMR Excel",
            type=["xlsx", "xls"]
        )

    if not uploaded_files:
        st.markdown("---")
        render_help_section()
        return

    # Load GMR File if present (cached on bytes so reruns are instant).
    gmr_bytes = gmr_file.getvalue() if gmr_file is not None else None
    if gmr_bytes is not None:
        gmr_df = _load_gmr_cached(gmr_bytes)
        if gmr_df is not None:
            st.caption("✅ VGMR File uploaded and loaded successfully.")
        else:
            st.warning("⚠️ Could not load VGMR Excel file.")

    # --------------------------------------------------
    # PASS 1: Process all uploaded files upfront (cached per file) so
    # Bulk Downloads and the Overview Table render immediately at the top.
    # --------------------------------------------------
    processed_results = []
    file_notices = []
    processed_outputs_clean = []
    valid_file_payloads = []

    today_str = datetime.now().strftime("%d-%m-%y")
    total_files = len(uploaded_files)

    with st.status(f"Processing {total_files} file(s)...", expanded=False) as status:
        for idx, uploaded_file in enumerate(uploaded_files, start=1):
            st.write(f"({idx}/{total_files}) Processing `{uploaded_file.name}`...")
            f_bytes = uploaded_file.getvalue()

            outcome = _process_single_file_cached(
                f_bytes, uploaded_file.name, gmr_bytes, is_reval_mode, today_str
            )

            if outcome["status"] != "ok":
                file_notices.append((outcome["status"], f"File {idx}: {outcome['message']}"))
                continue

            entry = dict(outcome["result_entry"])
            entry["idx"] = idx
            processed_results.append(entry)
            valid_file_payloads.append((f_bytes, uploaded_file.name))

            if not is_reval_mode and entry["out_bytes_clean"] is not None:
                processed_outputs_clean.append((entry["out_filename"], entry["out_bytes_clean"]))

        status.update(
            label=f"✅ Processed {len(processed_results)} of {total_files} file(s)",
            state="complete",
            expanded=False,
        )

    # --------------------------------------------------
    # PASS 2: Top-Down Compact UI (Bulk Actions -> Overview -> Smart Expanders)
    # --------------------------------------------------
    for level, msg in file_notices:
        if level == "error":
            st.error(msg)
        elif level == "warning":
            st.warning(msg)
        else:
            st.info(msg)

    if processed_results:
        # --- Sticky Top Summary & Bulk Download Bar ---
        with st.container(border=True):
            if not is_reval_mode:
                alerts_count = sum(1 for r in processed_results if r["is_eligible"])
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Files Processed", len(processed_results))
                m2.metric("Total Students", sum(r["total_students"] for r in processed_results))
                m3.metric("Moderated Scripts", sum(r["moderation_count"] for r in processed_results))
                m4.metric("100% Mod Alerts", alerts_count)

                if processed_outputs_clean:
                    zip_filename = f"Questionwise_Processed_{datetime.now().strftime('%d-%m-%y_%H%M%S')}.zip"
                    zip_bytes = _build_zip_cached(tuple(processed_outputs_clean))

                    if len(valid_file_payloads) > 1:
                        bulk_col1, bulk_col2 = st.columns(2)
                        with bulk_col1:
                            st.download_button(
                                label="📦 Download Question wise Excels for College (ZIP)",
                                data=zip_bytes,
                                file_name=zip_filename,
                                mime="application/zip",
                                key="dl_zip_all",
                                use_container_width=True,
                                type="primary",
                            )
                        with bulk_col2:
                            multi_sheet_bytes = _build_consolidated_cached(
                                tuple(valid_file_payloads), gmr_bytes, False, today_str
                            )
                            multi_sheet_filename = f"Consolidated_Questionwise_{datetime.now().strftime('%d-%m-%y_%H%M%S')}.xlsx"
                            st.download_button(
                                label="📊 Download Consolidated Multi-Sheet Excel",
                                data=multi_sheet_bytes,
                                file_name=multi_sheet_filename,
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="dl_multi_sheet_all",
                                use_container_width=True,
                                type="primary",
                            )
                    else:
                        st.download_button(
                            label="📦 Download Question wise Excels for College (ZIP)",
                            data=zip_bytes,
                            file_name=zip_filename,
                            mime="application/zip",
                            key="dl_zip_all",
                            use_container_width=True,
                            type="primary",
                        )
            else:
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Files with Reval", len(processed_results))
                m2.metric("Reval Students", sum(r["total_students"] for r in processed_results))
                m3.metric("Reval 1 Scripts", sum(r["reval1_count"] for r in processed_results))
                m4.metric("Reval 2 Scripts", sum(r["reval2_count"] for r in processed_results))

                if len(valid_file_payloads) > 1:
                    multi_sheet_bytes = _build_consolidated_cached(
                        tuple(valid_file_payloads), gmr_bytes, True, today_str
                    )
                    multi_sheet_filename = f"Consolidated_Revaluation_Questionwise_{datetime.now().strftime('%d-%m-%y_%H%M%S')}.xlsx"
                    st.download_button(
                        label="📊 Download Consolidated Multi-Sheet Excel (Revaluation)",
                        data=multi_sheet_bytes,
                        file_name=multi_sheet_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_multi_sheet_reval_all",
                        use_container_width=True,
                        type="primary",
                    )

        # --- Compact Multi-Paper Overview Table ---
        st.markdown("##### 📋 Papers Overview")
        if not is_reval_mode:
            overview_rows = [
                {
                    "#": r["idx"],
                    "Subject": r["subject_name"],
                    "Sem": r["semester_short"],
                    "Students": r["total_students"],
                    "Mod": r["moderation_count"],
                    "R1": r["reval1_count"],
                    "R2": r["reval2_count"],
                    "Mod (+ / - / =)": f"+{r['moderator_positive']} / -{r['moderator_negative']} / ={r['moderator_no_change']}",
                    ">10% Change": f"{r['cnt_gt_10']}/{r['mod_cnt']} ({r['ratio_gt_10'] * 100:.1f}%)",
                    "100% Mod?": "⚠️ Yes" if r["is_eligible"] else "No",
                }
                for r in processed_results
            ]
        else:
            overview_rows = [
                {
                    "#": r["idx"],
                    "Subject": r["subject_name"],
                    "Sem": r["semester_short"],
                    "Reval / Total": f"{r['total_students']} / {r['total_students_all']}",
                    "Mod": r["moderation_count"],
                    "R1": r["reval1_count"],
                    "R2": r["reval2_count"],
                    "R1 (+ / - / =)": f"+{r['reval1_positive']} / -{r['reval1_negative']} / ={r['reval1_no_change']}",
                    "R2 (+ / - / =)": f"+{r['reval2_positive']} / -{r['reval2_negative']} / ={r['reval2_no_change']}",
                }
                for r in processed_results
            ]

        overview_df = pd.DataFrame(overview_rows)
        st.dataframe(overview_df, hide_index=True, use_container_width=True)

        # --- Per-File Details & Individual Downloads (Smart Expanders) ---
        st.markdown("##### 📂 Individual Paper Details & Downloads")
        auto_expand_all = len(processed_results) <= 2

        for r in processed_results:
            should_expand = auto_expand_all or (not is_reval_mode and r["is_eligible"])

            if not is_reval_mode:
                alert_prefix = "⚠️ 100% MOD | " if r["is_eligible"] else ""
                exp_label = (
                    f"{alert_prefix}📁 {r['idx']}. {r['paper_info']}  —  "
                    f"Students: {r['total_students']} | Mod: {r['moderation_count']} | "
                    f">10%: {r['ratio_gt_10'] * 100:.1f}%"
                )
            else:
                exp_label = (
                    f"📁 {r['idx']}. {r['paper_info']}  —  "
                    f"Reval: {r['total_students']}/{r['total_students_all']} | "
                    f"R1: {r['reval1_count']} | R2: {r['reval2_count']}"
                )

            with st.expander(exp_label, expanded=should_expand):
                st.caption(f"Source file: `{r['orig_name']}`  •  Opened using: `{r['used_password']}`")

                if not is_reval_mode:
                    # Individual Download Buttons placed right at the top of the expander.
                    dl_col1, dl_col2 = st.columns(2)
                    with dl_col1:
                        st.download_button(
                            label=f"📥 Download Cleaned File: {r['out_filename']}",
                            data=r["out_bytes_clean"],
                            file_name=r["out_filename"],
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"dl_single_clean_{r['idx']}",
                            use_container_width=True,
                        )
                    with dl_col2:
                        st.download_button(
                            label=f"🎨 Download Formatted File: {r['out_filename_fmt']}",
                            data=r["out_bytes_fmt"],
                            file_name=r["out_filename_fmt"],
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"dl_single_fmt_{r['idx']}",
                            use_container_width=True,
                        )

                    if r["is_eligible"]:
                        st.error(
                            "Above 10% change in marks is observed in more than 50% of the moderated answer books. "
                            "This module is eligible for 100% Moderation."
                        )

                    # --- 5 Summary Cards Grid (Moderation Analysis) ---
                    col1, col2, col3, col4, col5 = st.columns(5)

                    with col1:
                        st.info(
                            f"Total Students: {r['total_students']}\n\n"
                            f"Moderation Count: {r['moderation_count']}\n\n"
                            f"Reval 1 Count: {r['reval1_count']}\n\n"
                            f"Reval 2 Count: {r['reval2_count']}"
                        )

                    with col2:
                        st.success(
                            f"Positive Change in Marks:\n\n"
                            f"Moderation: {r['moderator_positive']}\n\n"
                            f"Reval 1: {r['reval1_positive']}\n\n"
                            f"Reval 2: {r['reval2_positive']}"
                        )

                    with col3:
                        st.error(
                            f"Negative Change in Marks:\n\n"
                            f"Moderation: {r['moderator_negative']}\n\n"
                            f"Reval 1: {r['reval1_negative']}\n\n"
                            f"Reval 2: {r['reval2_negative']}"
                        )

                    with col4:
                        st.warning(
                            f"No Change in Marks:\n\n"
                            f"Moderation: {r['moderator_no_change']}\n\n"
                            f"Reval 1: {r['reval1_no_change']}\n\n"
                            f"Reval 2: {r['reval2_no_change']}"
                        )

                    with col5:
                        pct_str = f"{r['ratio_gt_10'] * 100:.1f}%"
                        color_style = "color:#FF4500;" if r["is_eligible"] else "color:#9ACD32;"

                        st.markdown(
                            f"""
                            <div style="background-color:#586987;padding:12px;border-radius:8px;color:white;border:1px solid #334155;">
                                <span style="font-size:14px;font-weight:600;">Require 100% Moderation?</span><br/>
                                <span style="font-size:14px;">Change % > 10%: <b>{r['cnt_gt_10']} / {r['mod_cnt']}</b></span><br/>
                                <span style="font-size:48px;font-weight:bold;{color_style}">{pct_str}</span>
                            </div>
                            """,
                            unsafe_allow_html=True
                        )
                else:
                    # Individual Download Button placed right at the top of the expander.
                    st.download_button(
                        label=f"🎨 Download Formatted File: {r['out_filename_fmt']}",
                        data=r["out_bytes_fmt"],
                        file_name=r["out_filename_fmt"],
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"dl_single_reval_fmt_{r['idx']}",
                        use_container_width=True,
                    )

                    # --- 4 Summary Cards Grid (Revaluation Analysis - 100% Moderation Alert Suppressed) ---
                    col1, col2, col3, col4 = st.columns(4)

                    with col1:
                        st.info(
                            f"Reval Students: {r['total_students']} (of {r['total_students_all']})\n\n"
                            f"With Moderation: {r['moderation_count']}\n\n"
                            f"Reval 1 Count: {r['reval1_count']}\n\n"
                            f"Reval 2 Count: {r['reval2_count']}"
                        )

                    with col2:
                        st.success(
                            f"Positive Change in Marks:\n\n"
                            f"Moderation (vs Exam.): {r['moderator_positive']}\n\n"
                            f"Reval 1 (vs Base): {r['reval1_positive']}\n\n"
                            f"Reval 2 (vs Reval 1): {r['reval2_positive']}"
                        )

                    with col3:
                        st.error(
                            f"Negative Change in Marks:\n\n"
                            f"Moderation (vs Exam.): {r['moderator_negative']}\n\n"
                            f"Reval 1 (vs Base): {r['reval1_negative']}\n\n"
                            f"Reval 2 (vs Reval 1): {r['reval2_negative']}"
                        )

                    with col4:
                        st.warning(
                            f"No Change in Marks:\n\n"
                            f"Moderation (vs Exam.): {r['moderator_no_change']}\n\n"
                            f"Reval 1 (vs Base): {r['reval1_no_change']}\n\n"
                            f"Reval 2 (vs Reval 1): {r['reval2_no_change']}"
                        )

    # --- Tool Description / Help (collapsed by default) ---
    st.markdown("---")
    render_help_section()


def render_help_section():
    """
    Renders a collapsible 'Tool Description / Help' section at the bottom of
    the page in simple language with full color, border, and symbol details.
    """
    with st.expander("ℹ️ Tool Description / Help - click to expand", expanded=False):
        st.markdown(
            """
### What This Tool Does (In Simple Words)
The **Questionwise Checker** helps exam staff process question-wise mark sheets in two modes —
**Moderation Analysis** and **Revaluation Analysis** — match them with the **VGMR** file (when
provided), predict `Semester Total Max Marks` when VGMR is not uploaded, identify extra
sub-question marks that were not counted in the total, flag genuine score mismatches with
explanatory comments, and generate clean or formatted Excel files.

---
### Analysis Modes
1. **Moderation Analysis (Default)**:
   - Processes **all students** in each uploaded file using the standard moderation workflow.
   - Generates **Cleaned File** and **College ZIP** (standard college format without `Excluded Extra Marks` or date suffix), plus **Formatted File** and **Consolidated Multi-Sheet Excel** (with `Excluded Extra Marks`, full styling, and date in filenames).
   - Displays **Bulk Download Options** and an **Overview Table** right at the top for zero-scroll access, with per-paper smart expanders below.
   - Checks **100% Moderation Eligibility** (>10% change in >50% of moderated scripts) and shows
     the alert banner and Excel `A1` pop-up when eligible.
2. **Revaluation Analysis**:
   - Computes sub-question `best_k` and predicted `Semester Total Max Marks` on the **full paper first**,
     then filters outputs strictly to students who have **Reval 1** and/or **Reval 2** rows (retaining
     their `Examiner` and `Moderator` rows as comparison baselines).
   - Applies the exact same Moderator comparison and formatting rules dynamically:
     - **Moderator** compares against **Examiner**.
     - **Reval 1** compares against **Moderator** (or against **Examiner** if no Moderator row exists).
     - **Reval 2** compares against **Reval 1** (fallback: Moderator → Examiner).
   - Suppresses the 100% Moderation Eligibility alert/pop-up while keeping VGMR `Semester Marks` validation unchanged.
   - Generates **only** the **Formatted File** and **Consolidated Multi-Sheet Excel** (skipping files
     with zero Reval students).

---
### How Processing Works
1. **Upload Questionwise & Optional VGMR Excel Files**: Upload one or more Questionwise Excel
   files (protected or unprotected) and optionally one VGMR Excel file.
2. **Cleaning & Ordering**: Blank rows and `Count:` footer rows are removed. Rows per student are
   sorted as **Examiner → Moderator → Reval 1 → Reval 2**.
3. **Predicted `Semester Total Max Marks` (When VGMR Is Not Provided)**:
   - If VGMR is not uploaded (or `Semester Total Max Marks` is empty), the tool infers a single
     subject-wide `Semester Total Max Marks` from the non-excluded question bracket marks (for
     example, `2 × 5 + 2 × 5 + 2 × 5 = 30`).
   - That predicted value is written identically across all rows of the subject with `!` on both
     sides (e.g., `!30!`) in **bold gray text**.
4. **Sub-Question Grouping, Best-Of Selection & Excluded Extra Marks**:
   - Sub-questions across formats such as `Q1.a`, `Q1.b`, `Q1.c`, `Q.1.A`, `Q2A.`, `Q.1.I`, `Q.1.i`,
     `Q1A`, `Q1.1`, `Q1 1`, `Q1 A`, `Q1a`, `Q1 a`, `Q1 i`, `Q1i` are grouped under their main
     question (`Q1`, `Q2`, `Q3`, …).
   - The tool automatically determines `best_k` counted sub-questions per main question group on
     the full paper, keeps the highest marks, and treats smaller extra attempted marks as **excluded extra marks**.
   - Excluded sub-question cells are shown in curly brackets `{...}` keeping their original number
     format from Excel (for example, `{2.00}` or `{4.00}`).
5. **Half-Mark / Quarter-Mark Rounding (`0.25` / `0.5`) vs. Error Highlighting**:
   - **Round down (`< 0.5`, e.g., `18.25` → `18`)** and **Round up (`0.25` or `0.5`, e.g., `18.75` → `19` or `18.5` → `19`)**
     are treated as valid rounding and shown as `(0.25)` or `(0.5)` in **Excluded Extra Marks**.
   - **Mismatch Error**: If the non-excluded (counted) total does not equal `TotalObtainedScore`
     outside these rounding cases, `Total Obtained Score` is highlighted as an error with an
     explanatory cell comment in Excel.

---
### Complete Guide to Colors, Fonts, Borders & Symbols

#### 1. Error & Mismatch Highlights (Red Fill + Bold Yellow Font + Comment in Excel)
- **Red background (`#FF0000`) + Bold Yellow text (`#FFFF00`)**: Highlights a genuine validation or
  score mismatch on:
  - **Total Obtained Score**: Non-excluded question total does not match `TotalObtainedScore`
    (excluding valid `0.25` / `0.5` rounding cases).
  - **Semester Marks**: VGMR `Semester Marks` does not match that row's `TotalObtainedScore`.
  - **Total Marks Obtained**: Does not equal `Semester Marks + Internal Marks`.
  - **Grade**: Displayed grade does not match the grade derived from percentage marks.

#### 2. Excluded Extra Sub-Question Marks & Rounding Indicators
- **Curly brackets `{...}` + Bold Blue font (`#0000FF`)**: Marks a sub-question whose mark was **not**
  counted in the best-of total (e.g., `{2.00}`), preserving the original number format.
- **Parentheses `(0.25)` or `(0.5)` in Excluded Extra Marks**: Indicates a valid `0.25` or `0.5`
  rounding difference between counted marks and `TotalObtainedScore` (not an error).

#### 3. Predicted `Semester Total Max Marks`
- **Bold Gray font (`#7F7F7F`) with `!` on both sides (e.g., `!30!`)**: Shows the predicted
  `Semester Total Max Marks` when VGMR is not provided.

#### 4. Reviewer vs. Baseline Score Changes
- **Bright Green bold font (`#00B050`)**: Reviewer mark, total, grade, or `Change %` is higher/better
  than its baseline (or reviewer awarded marks where the baseline had `NA`).
- **Red/Orange-Red bold font (`#FF4500`)**: Reviewer mark, total, grade, or `Change %` is lower/worse
  than its baseline, or a mark given by the baseline is missing (`NA` or blank) for the reviewer.

#### 5. Row, Question & SAP ID Colors in Formatted & Consolidated Excel
- **Soft Pastel Green row fill (`#E2EFDA`)**: **Moderator** rows.
- **Soft Pastel Purple row fill (`#E8DCF4`)**: **Reval 1** rows (Revaluation Analysis mode).
- **Soft Pastel Orange row fill (`#FDE4CF`)**: **Reval 2** rows (Revaluation Analysis mode).
- **Tan / Olive-Brown row fill (`#948A54`)**: **Examiner-only** students (no Moderator or Reval row).
- **Yellow question cell fill (`#FFFF00`) + Red SAP ID fill (`#FF0000`)**: Reviewer entered `NA` or
  `0` on a question where the baseline awarded non-zero marks; SAP ID cells of both the baseline
  and reviewer rows for that pair are filled red.
- **SAP ID Color Scale**:
  - **Moderation Analysis**: Colored across the student block based on `Examiner → Moderator` change.
  - **Revaluation Analysis (Row-specific)**: Each stage row (`Examiner`/`Moderator`, `Reval 1`,
    `Reval 2`) is colored by its own transition against its baseline:
    - **Pastel Green shades (`#C3E6C3`, `#8FD18F`, `#5DBB63`)**: Score **increased** (up to 5%, 5%–10%, above 10%).
    - **Pastel Red shades (`#F8CBCB`, `#F19999`, `#E86A6A`)**: Score **decreased** (up to 5%, 5%–10%, above 10%).
    - **Pastel Blue (`#BDD7EE`)**: **No change**.

#### 6. Headers & Borders in Formatted & Consolidated Excel
- **Soft Peach / Light Orange headers (`#FCE4D6`)**: GMR columns, `Change %`, and `Excluded Extra Marks`.
- **Darker Grey header (`#999999`)**: `Total Obtained Score` header cell.
- **Medium horizontal bottom border**: Separates each student's row block.
- **Thick vertical borders**: Separate main question groups (`Q1`, `Q2`, `Q3`, …) and frame `Total Obtained Score`.
            """
        )