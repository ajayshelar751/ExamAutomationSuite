"""
================================================================================
GRADESHEET TO GAZETTE VERIFIER - SVKM EXAM AUTOMATION SUITE
================================================================================
Verifies Result Gazette PDFs (and optional Revaluation Gazette PDFs) against
issued Student Grade Sheet PDFs.

Key Capabilities:
  1. Reuses existing Grade Sheet & Result Gazette PDF parsers.
  2. Overlays optional Reval Gazette changes onto Result Gazette records while
     preserving pre-reval audit provenance (Reval_Changes_Log).
  3. Aligns Result_Gazette_Data and Grade_Sheet_Data 1-to-1 by student (SAP No /
     PRN / Roll No) and by Subject Code, ensuring identical row & column layout.
  4. Highlights every mismatching cell on BOTH sheets with solid Red fill
     (#FF0000) and bold Yellow font (#FFFF00) plus explanatory hover comments.
  5. Accepts known SVKM layout differences (PwD '~', Unsuccessful '--' aggregate
     marks, course vs. earned credits on failed courses, title casing, numeric
     zero-padding) by default while documenting notable ones via Excel comments.
"""

from __future__ import annotations

import html as html_lib
import io
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal
from typing import Any

import pandas as pd
import pdfplumber
import streamlit as st
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Ensure project root is importable when executed standalone
_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_ROOT = os.path.abspath(os.path.join(_THIS_DIR, "..", ".."))
if _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

from Modules.Grade_Sheet_to_Excel.grade_sheet_to_excel import (
    SUBJECT_CODE_RE,
    clean_val,
    parse_grade_sheet_page,
)
from Modules.Result_Gazette_to_Excel.result_gazette_to_excel import (
    _cell_text,
    _compute_header_groups,
    generate_pastel_palette,
    normalize_grade_token,
    parse_mark_component,
    parse_page_1,
    parse_page_2,
    parse_result_pages,
    sem_rank,
    to_decimal,
    verify_and_audit_results,
)


# ==============================================================================
# SECTION 1: NORMALIZATION & EXTRACTION HELPERS
# ==============================================================================

_ROMAN_SEM_RE = re.compile(r"\bSemester\s+([IVXLCDM]+|\d+)\b", re.IGNORECASE)
_EXAM_MONTH_YEAR_RE = re.compile(
    r"\b(January|February|March|April|May|June|July|August|September|October|November|December)\s*,?\s*(\d{4})\b",
    re.IGNORECASE,
)


def _norm_ws(val: Any) -> str:
    """Collapse internal whitespace and strip ends."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    return re.sub(r"\s+", " ", str(val)).strip()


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


def _norm_semester(val: Any) -> str:
    s = _norm_ws(val)
    m = _ROMAN_SEM_RE.search(s)
    if m:
        return f"SEMESTER {m.group(1).upper()}"
    return s.upper()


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


def _parse_numeric_or_special(val: Any) -> dict[str, Any]:
    """
    Parse marks / percentage / credits / SGPA preserving special markers ($, #, ®, +).
    Returns a structured dict for both numeric equality and marker inspection.
    """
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


def _enrich_gs_raw_markers(page: Any, profile: dict[str, Any]) -> None:
    """
    `grade_sheet_to_excel.clean_val` strips '$', '~', '#' from subject marks.
    When a page carries adjustment markers, inspect its primary table once to
    recover exact raw CA / ESE / Total / Grade strings.
    """
    if (
        profile.get("Remark Adjustment Marked") != "Yes"
        and not any(s.get("Grace/Adjustment Marked") == "Yes" for s in profile.get("Subjects", []))
    ):
        return
    try:
        tables = page.extract_tables() or []
    except Exception:
        return
    if not tables:
        return

    raw_by_code = {}
    for row in tables[0]:
        if not row or not row[0]:
            continue
        code = clean_val(row[0]).replace("\n", " ")
        if not SUBJECT_CODE_RE.match(code):
            continue
        cells = [str(c or "").strip() for c in row]
        while len(cells) < 9:
            cells.append("")
        raw_by_code[code] = {
            "CA Marks Raw": _norm_ws(cells[4]),
            "ESE Marks Raw": _norm_ws(cells[6]),
            "Total Marks Raw": _norm_ws(cells[7]),
            "Grade Raw": _norm_ws(cells[8]),
        }

    for sub in profile.get("Subjects", []):
        raw_info = raw_by_code.get(sub["Subject Code"])
        if raw_info:
            sub.update(raw_info)


def extract_gazette_bundle(file_bytes: bytes, filename: str, role: str = "Result Gazette") -> dict[str, Any]:
    """
    Extract Page 1 metadata, Page 2 course scheme, and student records from a
    Result Gazette or Reval Gazette PDF.
    """
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        total_pages = len(pdf.pages)
        p1_text = pdf.pages[0].extract_text() or ""
        df_p1, exam_type = parse_page_1(p1_text)

        # Locate Page 2 course scheme dynamically (supports standard Page 2 or shifted cover)
        df_p2 = pd.DataFrame()
        for p_idx in range(min(3, total_pages)):
            cand_text = pdf.pages[p_idx].extract_text() or ""
            if p_idx == 1 or "COURSE DETAILS" in cand_text.upper() or "Course Code" in cand_text:
                cand_p2 = parse_page_2(pdf.pages[p_idx])
                if not cand_p2.empty:
                    df_p2 = cand_p2
                    break

        course_map = (
            dict(zip(df_p2["Course Code"], df_p2["Course Title"]))
            if not df_p2.empty and "Course Code" in df_p2.columns
            else {}
        )

        df_result = parse_result_pages(
            pdf.pages,
            course_title_map=course_map,
            exam_type=exam_type,
        )

        # Determine exact APAAR ID vs ABC ID label printed in result pages
        header_probe = ""
        for _pg in pdf.pages[: min(4, total_pages)]:
            header_probe += _pg.extract_text() or ""
        id_label = "APAAR ID" if re.search(r"APAAR\s*ID", header_probe, re.IGNORECASE) else "ABC ID"
        if id_label == "APAAR ID" and "ABC ID" in df_result.columns:
            df_result = df_result.rename(columns={"ABC ID": "APAAR ID"})

    p1_dict = dict(zip(df_p1["Property"], df_p1["Value"])) if not df_p1.empty else {}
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

    # Detect current semester token (highest Sem_X_* present in df_result)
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
        "df_result": df_result,
        "id_label": id_label,
        "current_sem": current_sem,
        "all_sems": sem_tokens,
        "sap_set": sap_set,
    }


def extract_gradesheet_bundle(file_bytes: bytes, filename: str) -> dict[str, Any]:
    """
    Extract all student Grade Sheet profiles from a Grade Sheet PDF.
    Preserves leading '/' on female candidate names and merges continuation pages
    sharing the same SAP No if a multi-page consolidated grade card occurs.
    """
    profiles_by_key: dict[str, dict[str, Any]] = {}
    ordered_keys: list[str] = []
    parse_warnings: list[dict[str, Any]] = []

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        total_pages = len(pdf.pages)
        for p_idx, page in enumerate(pdf.pages):
            p_num = p_idx + 1
            prof = parse_grade_sheet_page(page, p_num, filename)
            _enrich_gs_raw_markers(page, prof)

            # Reconstruct exact PDF printed '/' female marker stripped by grade_sheet_to_excel
            if prof.get("Gender") == "Female" and prof.get("Candidate Full Name"):
                prof["Printed Name"] = "/" + prof["Candidate Full Name"].lstrip("/")
            else:
                prof["Printed Name"] = prof.get("Candidate Full Name", "")

            if not prof.get("Candidate Full Name") or not prof.get("Subjects"):
                parse_warnings.append(
                    {
                        "Source File": filename,
                        "Page No": p_num,
                        "SAP No": prof.get("SAP No", ""),
                        "Student Name": prof.get("Candidate Full Name", ""),
                        "Issue": "Missing name" if not prof.get("Candidate Full Name") else "No subjects detected",
                    }
                )

            key = _norm_student_key(prof.get("SAP No"), prof.get("Uni PRN"), prof.get("Roll No"))
            if not key:
                key = f"PAGE:{filename}:{p_num}"

            if key in profiles_by_key:
                # Merge continuation page (e.g. second page carrying semester history)
                existing = profiles_by_key[key]
                existing_codes = {s["Subject Code"] for s in existing["Subjects"]}
                for sub in prof.get("Subjects", []):
                    if sub["Subject Code"] not in existing_codes:
                        existing["Subjects"].append(sub)
                        existing_codes.add(sub["Subject Code"])
                existing["Semester History"].update(prof.get("Semester History", {}))
                for f_key in (
                    "Marks Obtained", "Max Total Marks", "Percentage",
                    "Sem Credits Earned", "SGPA", "Sem Grade",
                    "Total Credits Earned", "CGPA", "Final Grade",
                    "Overall Percentage", "Result Remark",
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


@st.cache_data(show_spinner=False)
def cached_extract_gazette(file_bytes: bytes, filename: str, role: str) -> dict[str, Any]:
    return extract_gazette_bundle(file_bytes, filename, role=role)


@st.cache_data(show_spinner=False)
def cached_extract_gradesheet(file_bytes: bytes, filename: str) -> dict[str, Any]:
    return extract_gradesheet_bundle(file_bytes, filename)


# ==============================================================================
# SECTION 2: COHORT PAIRING & REVAL GAZETTE OVERLAY ENGINE
# ==============================================================================


def pair_cohorts(
    rg_bundles: list[dict[str, Any]],
    rv_bundles: list[dict[str, Any]],
    gs_bundles: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """
    Group uploaded Result Gazettes, Reval Gazettes, and Grade Sheets into verification
    cohorts. Supports 1-to-1 single programme pairs, split Grade Sheets for one Gazette,
    and batch multi-programme uploads matched by SAP No overlap & Programme name.
    """
    if not rg_bundles:
        return []

    if len(rg_bundles) == 1:
        rg = rg_bundles[0]
        all_gs_profiles = [p for b in gs_bundles for p in b["profiles"]]
        all_gs_warnings = [w for b in gs_bundles for w in b["parse_warnings"]]
        return [
            {
                "cohort_name": rg["p1_meta"].get("Programme") or rg["filename"].rsplit(".", 1)[0],
                "rg_bundle": rg,
                "rv_bundles": rv_bundles,
                "gs_profiles": all_gs_profiles,
                "gs_files": [b["filename"] for b in gs_bundles],
                "gs_warnings": all_gs_warnings,
            }
        ]

    # Multi-programme mode: create one cohort per Result Gazette
    cohorts = []
    for rg in rg_bundles:
        cohorts.append(
            {
                "cohort_name": rg["p1_meta"].get("Programme") or rg["filename"].rsplit(".", 1)[0],
                "rg_bundle": rg,
                "rv_bundles": [],
                "gs_profiles": [],
                "gs_files": [],
                "gs_warnings": [],
            }
        )

    def _best_cohort_for_saps(saps: set[str], prog_hint: str = "") -> int:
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
        return best_idx

    for rv in rv_bundles:
        idx = _best_cohort_for_saps(rv["sap_set"], rv["p1_meta"].get("Programme", ""))
        cohorts[idx]["rv_bundles"].append(rv)

    for gs in gs_bundles:
        gs_prog = gs["profiles"][0].get("Programme", "") if gs["profiles"] else ""
        idx = _best_cohort_for_saps(gs["sap_set"], gs_prog)
        cohorts[idx]["gs_profiles"].extend(gs["profiles"])
        cohorts[idx]["gs_files"].append(gs["filename"])
        cohorts[idx]["gs_warnings"].extend(gs["parse_warnings"])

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
) -> None:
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


def apply_reval_overlay(
    rg_bundle: dict[str, Any],
    rv_bundles: list[dict[str, Any]],
) -> tuple[dict[str, dict[str, Any]], dict[tuple[str, str], tuple[str, str]], list[dict[str, Any]], pd.DataFrame]:
    """
    Build normalized per-student effective Gazette records, applying any uploaded
    Reval Gazette updates over the base Result Gazette while retaining full
    Pre-Reval -> Reval provenance.
    """
    id_col = rg_bundle["id_label"]
    rg_df = rg_bundle["df_result"]
    rg_scheme = rg_bundle["scheme_map"]
    rg_meta = rg_bundle["p1_meta"]
    cur_sem = rg_bundle["current_sem"]

    students: dict[str, dict[str, Any]] = {}
    ordered_keys: list[str] = []

    def _row_to_student_rec(row: pd.Series, scheme: dict[str, dict[str, str]], meta: dict[str, str], sem_tok: str, source_tag: str, row_id_col: str) -> dict[str, Any]:
        sap_no = _norm_ws(row.get("SAP No", ""))
        roll_no = _norm_ws(row.get("Roll No", ""))
        prn_no = _norm_ws(row.get("PRN No", ""))
        apaar_id = _norm_ws(row.get(row_id_col, row.get("APAAR ID", row.get("ABC ID", ""))))
        sem_cred = _norm_ws(row.get(f"Sem_{sem_tok}_Credits", "")) if sem_tok else ""
        sem_sgpa = _norm_ws(row.get(f"Sem_{sem_tok}_SGPA", "")) if sem_tok else ""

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
            "Subjects": _extract_gazette_row_subjects(row, scheme),
            "Total Marks Obt.": _norm_ws(row.get("Total Marks Obt.", "")),
            "Max Total Marks": _norm_ws(row.get("Max Total Marks", "")),
            "Percentage": _norm_ws(row.get("Percentage", "")),
            "Sem Credits Earned": sem_cred,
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
        students[s_key] = _row_to_student_rec(row, rg_scheme, rg_meta, cur_sem, "Result Gazette", id_col)
        ordered_keys.append(s_key)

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
            base["Gazette Source"] = "Reval Gazette (Updated)"
            sap_no = base["SAP No"]
            roll_no = base["Roll No"]
            cand_name = base["Candidate Full Name"]

            # Overlay subjects by Subject Code
            base_sub_map = {s["Subject Code"]: s for s in base["Subjects"]}
            for rv_sub in rv_rec["Subjects"]:
                code = rv_sub["Subject Code"]
                if code in base_sub_map:
                    b_sub = base_sub_map[code]
                    for f_key in ("CA Marks", "ESE Marks", "Total Marks", "Grade", "Credits", "CA Max", "ESE Max", "GP", "CG"):
                        rv_val = rv_sub.get(f_key, "")
                        if rv_val != "" and rv_val != b_sub.get(f_key, ""):
                            _record_reval_change(
                                reval_changes, reval_updates_map,
                                s_key, sap_no, roll_no, cand_name, code,
                                f"{code} {f_key}", b_sub.get(f_key, ""), rv_val,
                            )
                            b_sub[f_key] = rv_val
                else:
                    base["Subjects"].append(rv_sub)
                    _record_reval_change(
                        reval_changes, reval_updates_map,
                        s_key, sap_no, roll_no, cand_name, code,
                        f"{code} Subject Added", "", rv_sub.get("Total Marks", ""),
                    )

            # Overlay summary & demographic fields wherever non-empty in Reval Gazette
            summary_fields = [
                "Roll No", "PRN No", "Candidate Full Name", "Gender", "APAAR ID",
                "Total Marks Obt.", "Max Total Marks", "Percentage",
                "Sem Credits Earned", "SGPA", "Sem Grade", "Result Status",
                "Total Credits Earned", "CGPA", "Final Grade", "Overall Percentage",
            ]
            for f_key in summary_fields:
                rv_val = rv_rec.get(f_key, "")
                if rv_val != "" and rv_val != base.get(f_key, ""):
                    _record_reval_change(
                        reval_changes, reval_updates_map,
                        s_key, sap_no, roll_no, cand_name, "Overall",
                        f_key, base.get(f_key, ""), rv_val,
                    )
                    base[f_key] = rv_val

            for hk, hv in rv_rec.get("Semester History", {}).items():
                if hv != "" and hv != base["Semester History"].get(hk, ""):
                    _record_reval_change(
                        reval_changes, reval_updates_map,
                        s_key, sap_no, roll_no, cand_name, "History",
                        hk, base["Semester History"].get(hk, ""), hv,
                    )
                    base["Semester History"][hk] = hv

    df_raw_rv = pd.concat(raw_rv_frames, ignore_index=True) if raw_rv_frames else pd.DataFrame()
    ordered_students = {k: students[k] for k in ordered_keys}
    return ordered_students, reval_updates_map, reval_changes, df_raw_rv


# ==============================================================================
# SECTION 3: 1-TO-1 ALIGNMENT & VERIFICATION ENGINE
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

    # Identify field category from column name
    sub_suffix = ""
    m_sub = re.match(r"^Sub\d+\s+(.*)$", col_name)
    if m_sub:
        sub_suffix = m_sub.group(1)

    # 1. Exact IDs (SAP No, Roll No, PRN No, APAAR/ABC ID) & Subject Code
    if col_name in ("SAP No", "Roll No", "PRN No", "APAAR ID", "ABC ID") or sub_suffix == "Code":
        if gz_s.upper() == gs_s.upper() and gz_s != "":
            return "MATCH", ""
        return "MISMATCH", f"Identifier mismatch: Gazette='{gz_s or 'Blank'}' vs Grade Sheet='{gs_s or 'Blank'}'."

    # 2. Gender
    if col_name == "Gender":
        if gz_s.upper() == gs_s.upper():
            return "MATCH", ""
        return "MISMATCH", f"Gender mismatch: Gazette='{gz_s or 'Blank'}' vs Grade Sheet='{gs_s or 'Blank'}'."

    # 3. Candidate Full Name (handles Female '/' and PwD '~')
    if col_name == "Candidate Full Name":
        gz_base, gz_slash, gz_tilde = _strip_name_markers(gz_s)
        gs_base, gs_slash, gs_tilde = _strip_name_markers(gs_s)
        if gz_base and gz_base == gs_base:
            diffs = []
            if gz_tilde != gs_tilde:
                diffs.append("PwD marker '~' is printed in Gazette but omitted on Grade Sheet")
            if gz_slash != gs_slash:
                diffs.append("female '/' prefix differs between Gazette and Grade Sheet")
            if not diffs:
                return "MATCH", ""
            note = "Accepted SVKM format difference: " + "; ".join(diffs) + "."
            if strict_literal_mode:
                return "MISMATCH", note
            return "ACCEPTED_DIFF", note
        return "MISMATCH", f"Candidate Name mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

    # 4. Metadata fields (Programme, Semester, Academic Year, Exam Session)
    if col_name == "Programme":
        if _norm_programme(gz_s, False) == _norm_programme(gs_s, False):
            return "MATCH", ""
        if _norm_programme(gz_s, True) == _norm_programme(gs_s, True):
            note = f"Accepted SVKM format difference: Scheme suffix differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
            return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
        return "MISMATCH", f"Programme mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

    if col_name == "Semester":
        if _norm_semester(gz_s) == _norm_semester(gs_s) and _norm_semester(gz_s):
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

    # 5. Course Title (Case-insensitive whitespace-collapsed match)
    if sub_suffix == "Course Title":
        if gz_s.upper() == gs_s.upper() and gz_s != "":
            return "MATCH", ""
        return "MISMATCH", f"Course Title mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

    # 6. Result Status / Remark (Successful vs SUCCESSFUL, $$ / $ lower-sem marker)
    if col_name == "Result Status":
        gz_st, gz_dol = _norm_status(gz_s)
        gs_st, gs_dol = _norm_status(gs_s)
        if gz_st == gs_st and gz_st != "":
            if gz_dol != gs_dol:
                note = f"Accepted SVKM format difference: Lower-semester marker differs (Gazette='{gz_s}' vs Grade Sheet='{gs_s}')."
                return ("MISMATCH" if strict_literal_mode else "ACCEPTED_DIFF"), note
            return "MATCH", ""
        return "MISMATCH", f"Result Status mismatch: Gazette='{gz_s}' vs Grade Sheet='{gs_s}'."

    # 7. Grade fields (Sub Grade, Sem Grade, Final Grade)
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

    # 8. Unsuccessful student Aggregate Marks ('--' on Grade Sheet vs 'Obt/Max' on Gazette)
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

    # 9. Numeric / Marks / Credits / Percentage / SGPA / CGPA fields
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
            # Distinguish harmless precision/padding ('4.0' vs '4', '80.00%' vs '80.00')
            # from notable token/symbol differences ('00' vs '0', '$', '#', '®', '17 +7' vs '24')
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
    "Programme", "Semester", "Academic Year", "Exam Session",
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
    """Populate common scalar & semester-history fields for either Gazette or Grade Sheet."""
    fields = _SCALAR_COMMON_FIELDS + (_CONSOLIDATED_FIELDS if has_consolidated else ())
    for f in fields:
        out_dict[f] = rec.get(f, "")
    out_dict[id_col_name] = rec.get("APAAR ID", "")
    for hk in sorted_hist_cols:
        out_dict[hk] = rec.get("Semester History", {}).get(hk, "")


def _populate_unmatched_subjects(out_dict: dict[str, Any], rec: dict[str, Any]) -> None:
    """Populate subject slots sequentially when student exists in only one document."""
    for idx_s, sub in enumerate(rec["Subjects"], start=1):
        for col_sfx, src_key in _SUBJECT_FIELD_MAP:
            out_dict[f"Sub{idx_s} {col_sfx}"] = sub.get(src_key, "")


def align_and_verify_cohort(
    cohort: dict[str, Any],
    strict_literal_mode: bool = False,
    run_internal_audit: bool = False,
) -> dict[str, Any]:
    """
    Overlay Reval Gazettes (if any), align Gazette and Grade Sheet records 1-to-1,
    verify every cell, and compile aligned DataFrames + audit reports + Excel highlight maps.
    """
    rg_bundle = cohort["rg_bundle"]
    rv_bundles = cohort["rv_bundles"]
    gs_profiles = cohort["gs_profiles"]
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
        gs_students[s_key] = rec
        gs_ordered_keys.append(s_key)

    # Combined deterministic row order: Gazette order first, then any Grade-Sheet-only students
    all_keys = list(eff_gz_students.keys()) + [k for k in gs_ordered_keys if k not in eff_gz_students]

    # Determine max subjects across aligned students & whether any consolidated history exists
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
            if any(r_obj.get(fc) for fc in ("Total Credits Earned", "CGPA", "Final Grade", "Overall Percentage")):
                has_consolidated = True
            all_hist_cols_set.update(r_obj.get("Semester History", {}).keys())

    def _hist_sort_key(col_name: str) -> tuple[int, str]:
        m = re.match(r"^Sem\s+([IVXLCDM\d]+)\s+(.*)$", col_name)
        if m:
            return (sem_rank(m.group(1)), m.group(2))
        return (99, col_name)

    sorted_hist_cols = sorted(all_hist_cols_set, key=_hist_sort_key)
    id_col_name = rg_bundle["id_label"]  # "APAAR ID" or "ABC ID"

    # Build canonical shared column schema for BOTH sheets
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
        shared_cols.extend(["Total Credits Earned", "CGPA", "Final Grade", "Overall Percentage"])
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

        # Determine student identity for reporting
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

        # Matched student: populate both aligned dictionaries
        matched_students_count += 1
        gz_out["Record Source"] = gz_r["Gazette Source"]
        gs_out["Record Source"] = "Grade Sheet"
        _populate_student_fields(gz_out, gz_r, id_col_name, sorted_hist_cols, has_consolidated)
        _populate_student_fields(gs_out, gs_r, id_col_name, sorted_hist_cols, has_consolidated)

        # Align subjects by Subject Code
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

        # Compare every comparable column in shared_cols
        student_mismatches = []
        student_accepted_notes = []

        for col_n in shared_cols:
            if col_n in NON_COMPARED_COLS:
                continue

            gz_v = gz_out[col_n]
            gs_v = gs_out[col_n]

            # Check if Reval Gazette updated this cell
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

        # Annotate Reval_Changes_Log entries with actual Grade Sheet verification status
        if has_reval and reval_changes:
            for ch in reval_changes:
                if ch["SAP No"] != rep_sap:
                    continue
                target_field = ch["Field"]
                # Resolve canonical column name for this change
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

    total_students = len(all_keys)
    total_mismatched_cells = len(
        {(r, c) for r, c in mismatch_cells if c not in NON_COMPARED_COLS}
    )
    match_rate = (
        round((clean_students_count / matched_students_count) * 100.0, 2)
        if matched_students_count > 0
        else 0.0
    )

    summary_rows = [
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

    # Raw Grade Sheet DataFrame for reference sheet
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
        }
        for i_s, sub in enumerate(p.get("Subjects", []), start=1):
            row_d[f"Sub{i_s} Code"] = sub.get("Subject Code", "")
            row_d[f"Sub{i_s} Title"] = sub.get("Course Title", "")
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

    df_internal_audit = pd.DataFrame()
    if run_internal_audit and not rg_bundle["df_result"].empty:
        _, df_internal_audit, _, _, _, _ = verify_and_audit_results(
            rg_bundle["df_result"], rg_bundle["df_p2"]
        )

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
        "df_raw_gz": rg_bundle["df_result"],
        "df_raw_rv": df_raw_rv,
        "df_raw_gs": df_raw_gs,
        "df_p1": rg_bundle["df_p1"],
        "df_p2": rg_bundle["df_p2"],
        "df_internal_audit": df_internal_audit,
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
            "match_rate": match_rate,
        },
    }


# ==============================================================================
# SECTION 4: STYLED EXCEL EXPORTER (RED FILL + YELLOW BOLD TEXT ON MISMATCHES)
# ==============================================================================

_ALIGNED_NUMERIC_COL_RE = re.compile(
    r"^(Sub\d+ (Credits|CA/IA Max|CA/IA Marks|ESE/TH Max|ESE/TH Marks|Total Marks)"
    r"|Sem\s+[IVXLCDM\d]+\s+(Credits|SGPA)"
    r"|Total Marks Obt\.|Max Total Marks|Percentage|Sem Credits Earned|SGPA"
    r"|Total Credits Earned|CGPA|Overall Percentage)$"
)
_ALIGNED_DECIMAL_COL_RE = re.compile(r"(SGPA|CGPA|Percentage|Credits)$")


def _coerce_aligned_numeric_for_excel(df: pd.DataFrame) -> pd.DataFrame:
    """Convert purely numeric strings to int/float while preserving '00', '--', 'AB', '$', etc."""
    out = df.copy()
    for c in out.columns:
        c_str = str(c)
        if not _ALIGNED_NUMERIC_COL_RE.match(c_str):
            continue
        keep_decimal = bool(_ALIGNED_DECIMAL_COL_RE.search(c_str))

        def _conv(v: Any, keep_decimal: bool = keep_decimal) -> Any:
            if isinstance(v, bool):
                return v
            if isinstance(v, str):
                t = v.strip().replace("%", "")
                if re.fullmatch(r"0\d+", t):
                    return v  # Keep zero-padded tokens like '00' verbatim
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
    Write `Result_Gazette_Data` or `Grade_Sheet_Data` with 2-row merged headers,
    pastel subject bands, Red-fill + Bold-Yellow-text mismatch highlighting, and
    Excel hover comments.
    """
    df_write = _coerce_aligned_numeric_for_excel(df)
    df_write.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1)
    ws = writer.sheets[sheet_name]
    ws.views.sheetView[0].showGridLines = False

    thin_side = Side(style="thin", color="D9D9D9")
    thick_right_side = Side(style="medium", color="1F4E79")

    fill_navy = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    fill_marks = PatternFill(start_color="2E4053", end_color="2E4053", fill_type="solid")
    fill_final = PatternFill(start_color="145A32", end_color="145A32", fill_type="solid")
    fill_audit = PatternFill(start_color="7B241C", end_color="7B241C", fill_type="solid")
    fill_reval_ok = PatternFill(start_color="E8F8F5", end_color="E8F8F5", fill_type="solid")
    fill_fail = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
    fill_ok_badge = PatternFill(start_color="E9F7EF", end_color="E9F7EF", fill_type="solid")
    fill_mismatch = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_sub_header = Font(name="Calibri", size=11, bold=True, color="1F1F1F")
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
    if "Exam Session" in col_index_map:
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
            sub_fill = pastel_fills.get(sp["group_key"], fill_navy)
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
                hdr_fill = fill_audit
            elif col_name in ("Total Credits Earned", "CGPA", "Final Grade", "Overall Percentage"):
                hdr_fill = fill_final
            elif col_name in summary_cols or re.match(r"^Sem\s+", col_name):
                hdr_fill = fill_marks
            else:
                hdr_fill = fill_navy

            r_side = thick_right_side if c1 in subject_end_cols else thin_side
            for r_h in (1, 2):
                hc = ws.cell(row=r_h, column=c1)
                hc.fill = hdr_fill
                hc.font = font_header
                hc.border = Border(left=thin_side, right=r_side, top=thin_side, bottom=thin_side)
                hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Data rows start at Excel row 3
    for row_idx in range(3, ws.max_row + 1):
        df_idx = row_idx - 3
        for col_idx, col_name in enumerate(cols_list, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            r_side = thick_right_side if col_idx in subject_end_cols else thin_side
            cell.border = Border(left=thin_side, right=r_side, top=thin_side, bottom=thin_side)

            if col_name in ("Candidate Full Name", "Programme", "Mismatched Fields", "Record Source") or "Course Title" in col_name:
                cell.alignment = Alignment(vertical="center", horizontal="left")
            else:
                cell.alignment = Alignment(vertical="center", horizontal="center")

            if isinstance(cell.value, float) and _ALIGNED_DECIMAL_COL_RE.search(col_name):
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
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 10), 52)


def _style_flat_sheet(writer: pd.ExcelWriter, sheet_name: str, df: pd.DataFrame) -> None:
    """Apply clean header styling, borders, freeze panes, and auto-widths to auxiliary sheets."""
    df.to_excel(writer, sheet_name=sheet_name, index=False)
    ws = writer.sheets[sheet_name]
    ws.views.sheetView[0].showGridLines = False
    ws.freeze_panes = "A2"

    thin_side = Side(style="thin", color="D9D9D9")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    hdr_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    crit_fill = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
    crit_font = Font(name="Calibri", size=11, bold=True, color="9C0006")
    ok_fill = PatternFill(start_color="E9F7EF", end_color="E9F7EF", fill_type="solid")
    ok_font = Font(name="Calibri", size=11, bold=True, color="145A32")

    cols = list(df.columns)
    for ci in range(1, len(cols) + 1):
        hc = ws.cell(row=1, column=ci)
        hc.fill = hdr_fill
        hc.font = hdr_font
        hc.border = thin_border
        hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for ri in range(2, ws.max_row + 1):
        for ci, cname in enumerate(cols, start=1):
            c = ws.cell(row=ri, column=ci)
            c.border = thin_border
            left_cols = {"Metric", "Description", "Field Category", "Candidate Full Name", "Field Name", "Value"}
            c.alignment = Alignment(
                vertical="center",
                horizontal="left" if cname in left_cols or "Title" in cname else "center",
                wrap_text=cname in ("Description", "Value"),
            )
            v_str = _cell_text(c.value)
            if cname == "Severity" and v_str == "Critical":
                c.fill = crit_fill
                c.font = crit_font
            elif cname == "Grade Sheet Matches Reval?":
                c.fill = ok_fill if v_str == "Yes" else crit_fill
                c.font = ok_font if v_str == "Yes" else crit_font

    for ci in range(1, len(cols) + 1):
        max_len = max((len(str(ws.cell(row=ri, column=ci).value or "")) for ri in range(1, ws.max_row + 1)), default=10)
        ws.column_dimensions[get_column_letter(ci)].width = min(max(max_len + 4, 12), 62)


def save_verification_excel(result: dict[str, Any]) -> io.BytesIO:
    """
    Build the complete formatted Excel workbook:
      1. Result_Gazette_Data  (extracted Result/Reval Gazette aligned 1-to-1)
      2. Grade_Sheet_Data     (extracted Grade Sheet aligned 1-to-1)
      3. Verification_Summary (metrics + field-wise breakdown)
      4. Verification_Report  (flat discrepancy table)
      5. Reval_Changes_Log    (when Reval Gazette is uploaded)
      6. Raw_Gazette_Full / Raw_Reval_Full / Raw_GradeSheet_Full / Gazette_Page2_Scheme
    """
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

        # Verification_Summary combines KPIs and field breakdown cleanly
        _style_flat_sheet(writer, "Verification_Summary", result["df_summary"])
        ws_sum = writer.sheets["Verification_Summary"]
        start_r = ws_sum.max_row + 3
        ws_sum.cell(row=start_r - 1, column=1, value="Field-Wise Mismatch Breakdown").font = Font(
            name="Calibri", size=12, bold=True, color="1B365D"
        )
        df_fld = result["df_field_summary"]
        hdr_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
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
# SECTION 5: INTERACTIVE HTML PREVIEW & STREAMLIT UI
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
    if "Exam Session" in cols:
        thick_cols.add("Exam Session")
    if "Result Status" in cols:
        thick_cols.add("Result Status")

    html = [
        """
        <style>
        .gs-gz-wrap { width:100%; overflow-x:auto; max-height:460px; border:1px solid #d3d3d3; border-radius:6px; margin-bottom:12px; }
        .gs-gz-tbl { border-collapse:collapse; font-family:Calibri,sans-serif; font-size:12.5px; width:100%; white-space:nowrap; }
        .gs-gz-tbl th { color:#fff; padding:6px 9px; text-align:center; border:1px solid #d9d9d9; font-weight:700; }
        .gs-gz-tbl thead tr:first-child th { position:sticky; top:0; z-index:3; }
        .gs-gz-tbl thead tr:nth-child(2) th { position:sticky; top:30px; z-index:2; }
        .gz-th-navy { background:#1B365D; }
        .gz-th-sub { background:#1A5276; }
        .gz-th-marks { background:#2E4053; }
        .gz-th-audit { background:#7B241C; }
        .gs-gz-tbl td { padding:5px 9px; text-align:center; border:1px solid #e2e8f0; color:#0F172A; }
        .gz-left { text-align:left !important; }
        .gz-thick { border-right:3px solid #1F4E79 !important; }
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
                cls_n = "gz-th-navy"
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

1. **Extracts** student records, subjects, marks, grades, credits, SGPA, and result status from **Result Gazette PDF(s)**, optional **Reval Gazette PDF(s)**, and **Grade Sheet PDF(s)**.
2. **Applies Revaluation Updates** (if a Reval Gazette is uploaded) on top of the Result Gazette while tracking pre-reval vs. reval changes in `Reval_Changes_Log`.
3. **Aligns 1-to-1** every student (`SAP No` / `PRN No` / `Roll No`) and every subject (`Subject Code`) so `Result_Gazette_Data` and `Grade_Sheet_Data` share the exact same rows and columns.
4. **Highlights Mismatches** on **both** sheets using **Solid Red Fill + Bold Yellow Text** with hover comments showing exact values.

**Excel Workbook Sheets**

- `Result_Gazette_Data` & `Grade_Sheet_Data`: 1-to-1 aligned extraction sheets with Red/Yellow mismatch highlights and explanatory hover comments.
- `Verification_Summary`: Match rate, student counts, and field-wise discrepancy counts.
- `Verification_Report`: Filterable discrepancy log detailing every mismatch.
- `Reval_Changes_Log`: *(When Reval Gazette is uploaded)* Pre-Reval vs. Reval vs. Grade Sheet verification table.
- `Raw_Gazette_Full`, `Raw_Reval_Full`, `Raw_GradeSheet_Full`, `Gazette_Course_Scheme`: Unaligned reference extractions.
"""


def _safe_filename_slug(name: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", name).strip("_")[:60] or "Cohort"


def show() -> None:
    """Main Streamlit view function invoked by app.py router."""
    st.title("🔍 GradeSheet to Gazette Verifier")
    st.caption(
        "Cross-verify Result Gazette & optional Reval Gazette PDFs 1-to-1 against issued Student Grade Sheets with Red/Yellow mismatch highlighting."
    )

    with st.expander("ℹ️ About this tool & workbook guide", expanded=False):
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

    opt_c1, opt_c2 = st.columns(2)
    with opt_c1:
        ignore_svkm_diffs = st.checkbox(
            "Ignore standard SVKM format differences (add Excel comments instead of red highlights)",
            value=True,
            help="Handles PwD '~', Unsuccessful '--' aggregate marks, scheme suffix '(CBCS)', and leading zeros ('00' vs '0') via hover comments.",
            key="gs_gz_ignore_diffs",
        )
    with opt_c2:
        run_internal_audit = st.checkbox(
            "Also include Result Gazette internal math audit sheet",
            value=False,
            key="gs_gz_internal_audit",
        )

    if not rg_files or not gs_files:
        st.info("Upload at least one **Result Gazette PDF** and one **Grade Sheet PDF** (plus an optional **Reval Gazette PDF**) to run verification.")
        return

    with st.spinner("Extracting PDFs and running 1-to-1 verification..."):
        rg_bundles = [cached_extract_gazette(f.getvalue(), f.name, "Result Gazette") for f in rg_files]
        rv_bundles = [cached_extract_gazette(f.getvalue(), f.name, "Reval Gazette") for f in (rv_files or [])]
        gs_bundles = [cached_extract_gradesheet(f.getvalue(), f.name) for f in gs_files]

        cohorts = pair_cohorts(rg_bundles, rv_bundles, gs_bundles)
        results = [
            align_and_verify_cohort(
                c,
                strict_literal_mode=not ignore_svkm_diffs,
                run_internal_audit=run_internal_audit,
            )
            for c in cohorts
        ]

    if not results:
        st.warning("No verifiable student cohorts could be built from the uploaded files.")
        return

    # Overall batch ZIP download when verifying multiple programmes together
    if len(results) > 1:
        zip_buf = io.BytesIO()
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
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

            sub_tab_names = [
                "📊 Aligned Comparison (Gazette vs Grade Sheet)",
                "🚨 Verification Report",
                "📈 Summary & Field Breakdown",
            ]
            if res["has_reval"]:
                sub_tab_names.insert(2, "🔄 Reval Changes Log")
            sub_tabs = st.tabs(sub_tab_names)

            with sub_tabs[0]:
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

            with sub_tabs[1]:
                if res["df_report"].empty:
                    st.success("Zero discrepancies found! Result Gazette and Grade Sheet match 100%.")
                else:
                    st.dataframe(res["df_report"], use_container_width=True)

            summary_tab_idx = 2
            if res["has_reval"]:
                with sub_tabs[2]:
                    if res["df_reval_log"].empty:
                        st.info("Reval Gazette uploaded, but no differences vs. Result Gazette were detected.")
                    else:
                        st.dataframe(res["df_reval_log"], use_container_width=True)
                summary_tab_idx = 3

            with sub_tabs[summary_tab_idx]:
                sc1, sc2 = st.columns(2)
                with sc1:
                    st.markdown("##### Verification Summary")
                    st.dataframe(res["df_summary"], use_container_width=True)
                with sc2:
                    st.markdown("##### Field-Wise Mismatch Breakdown")
                    st.dataframe(res["df_field_summary"], use_container_width=True)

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
