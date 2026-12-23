"""Deterministic PR publicity roster scheduler, branchwise multi-section timetable parser, library, validator, and CLI."""

from __future__ import annotations

import argparse
import hashlib
import json
import random
import re
import shutil
import sys
import tempfile
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, time
from pathlib import Path
from typing import Iterable, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd

DEFAULT_CAMPAIGN_DATES: tuple[date, ...] = (
    date(2026, 10, 5),
    date(2026, 10, 6),
    date(2026, 10, 7),
)
CAMPAIGN_DATES: tuple[date, ...] = DEFAULT_CAMPAIGN_DATES
CAMPAIGN_DATE_STRS: tuple[str, ...] = tuple(d.isoformat() for d in DEFAULT_CAMPAIGN_DATES)
WEEKDAY_TO_DATE: dict[str, str] = {d.strftime("%A"): d.isoformat() for d in DEFAULT_CAMPAIGN_DATES}
DATE_TO_WEEKDAY: dict[str, str] = {d.isoformat(): d.strftime("%A") for d in DEFAULT_CAMPAIGN_DATES}

CAMPAIGN_SLOTS: tuple[tuple[str, str], ...] = (
    ("10:00", "11:00"),
    ("11:00", "12:00"),
    ("12:00", "13:00"),
    ("13:00", "14:00"),
    ("14:00", "15:00"),
    ("15:00", "16:00"),
    ("16:00", "17:00"),
)

UNAVAILABLE_TOKENS = {"", "na", "n/a", "none", "nil", "-", "not available", "unavailable", "no"}
TIMETABLE_REQUIRED_COLS = [
    "branch",
    "year",
    "section",
    "class",
    "weekday",
    "start",
    "end",
    "status",
    "course_text",
    "room",
    "source_file",
    "page",
    "confidence",
    "reviewed",
    "source_sheet",
    "source_date",
    "source_page",
]
ALLOWED_TIMETABLE_STATUSES = {"CLASS", "FREE", "RECESS", "UNKNOWN"}
FREE_STATUSES = {"FREE"}
SUPPORTED_TIMETABLE_EXTS = {".pdf", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff", ".csv", ".xlsx"}
CERTAINTY_THRESHOLD = 0.75
PARSE_FAILED_MSG = "Grid parsing failed—manual structured entry required"


class RosterError(Exception):
    """Raised on invalid input or scheduling validation failure."""


@dataclass
class SchedulerConfig:
    crew_size: int = 3
    max_duties: int = 0
    avoid_own_section: bool = True
    seed: int = 42
    arrival_buffer_minutes: int = 10
    one_visit_per_class: bool = True
    campaign_dates: tuple[str, ...] = CAMPAIGN_DATE_STRS


@dataclass
class PriorityMember:
    name: str
    priority: int = 1
    is_core: bool = True
    override_all_slots: bool = False
    target_vid: Optional[str] = None


@dataclass
class Volunteer:
    vid: str
    name: str
    email: str
    section: str
    year: str
    notes: str
    available_slots: set[tuple[str, str, str]] = field(default_factory=set)
    priority: int = 999
    is_core: bool = False
    override_all_slots: bool = False
    has_form_response: bool = True


@dataclass
class Visit:
    visit_id: str
    class_name: str
    day: str
    start: str
    end: str
    room: str
    needed: int = 3
    reviewed: bool = True
    source_file: str = ""
    status: str = "FREE"


@dataclass
class ScheduleResult:
    visits: list[Visit]
    assignments: dict[str, list[Volunteer]]
    volunteers: list[Volunteer]
    warnings: list[str]
    shortfalls: list[str]
    core_report: list[str]
    validation_errors: list[str]
    config: SchedulerConfig
    priority_conflicts: dict[str, list[str]] = field(default_factory=dict)

    @property
    def is_valid(self) -> bool:
        return len(self.validation_errors) == 0


def normalize_name(name: str) -> str:
    return " ".join(str(name or "").strip().lower().split())


def normalize_email(email: str) -> str:
    return str(email or "").strip().lower()


def _is_blank_or_none(val: object) -> bool:
    if val is None:
        return True
    if isinstance(val, float) and pd.isna(val):
        return True
    s = str(val).strip()
    return s == "" or s.lower() in {"none", "nan", "null"}


def weekday_for_date(day_iso: str) -> str:
    return date.fromisoformat(day_iso).strftime("%A")


def parse_hhmm(hhmm: str) -> time:
    return datetime.strptime(hhmm, "%H:%M").time()


def to_minutes(hhmm: str) -> int:
    t = parse_hhmm(hhmm)
    return t.hour * 60 + t.minute


def minutes_to_hhmm(total_minutes: int) -> str:
    total_minutes = max(0, total_minutes)
    return f"{total_minutes // 60:02d}:{total_minutes % 60:02d}"


def compute_arrive_by(start_hhmm: str, buffer_minutes: int) -> str:
    start_mins = to_minutes(start_hhmm)
    if buffer_minutes < 0:
        raise RosterError("Arrival buffer cannot be negative.")
    return minutes_to_hhmm(start_mins - buffer_minutes)


def format_time_12h(hhmm: str) -> str:
    dt = datetime.strptime(hhmm, "%H:%M")
    return dt.strftime("%-I:%M %p") if sys.platform != "win32" else dt.strftime("%#I:%M %p")


def intervals_overlap(a_start: int, a_end: int, b_start: int, b_end: int) -> bool:
    return max(a_start, b_start) < min(a_end, b_end)


def _parse_single_time(token: str) -> Optional[str]:
    raw = token.strip().upper().replace(".", ":")
    raw = re.sub(r"\s+", " ", raw)
    m = re.fullmatch(r"(\d{1,2})(?::(\d{2}))?\s*(AM|PM)?", raw)
    if not m:
        return None
    hour = int(m.group(1))
    minute = int(m.group(2) or "0")
    ampm = m.group(3)
    if minute < 0 or minute >= 60 or hour < 0 or hour > 23:
        return None
    if ampm == "AM":
        if hour == 12:
            hour = 0
    elif ampm == "PM":
        if hour != 12:
            hour += 12
    else:
        if 1 <= hour <= 7:
            hour += 12
    if hour > 23:
        return None
    return f"{hour:02d}:{minute:02d}"


def parse_time_range(token: str) -> Optional[tuple[str, str]]:
    cleaned = token.strip()
    if not cleaned:
        return None
    parts = re.split(r"\s*(?:–|—|-|\bto\b)\s*", cleaned, maxsplit=1, flags=re.IGNORECASE)
    if len(parts) != 2:
        return None
    start_str = _parse_single_time(parts[0])
    end_str = _parse_single_time(parts[1])
    if not start_str or not end_str:
        return None
    if to_minutes(end_str) <= to_minutes(start_str):
        return None
    return start_str, end_str


def expand_range_to_campaign_slots(start_hhmm: str, end_hhmm: str) -> list[tuple[str, str]]:
    s_min = to_minutes(start_hhmm)
    e_min = to_minutes(end_hhmm)
    covered: list[tuple[str, str]] = []
    for slot_s, slot_e in CAMPAIGN_SLOTS:
        if to_minutes(slot_s) >= s_min and to_minutes(slot_e) <= e_min:
            covered.append((slot_s, slot_e))
    return covered


def parse_availability_cell(
    cell: object,
    day_iso: str,
    recess_slot: Optional[tuple[str, str]] = None,
) -> tuple[set[tuple[str, str, str]], list[str]]:
    warnings: list[str] = []
    if cell is None or (isinstance(cell, float) and pd.isna(cell)):
        return set(), ["Blank availability cell treated as unavailable."]
    text = str(cell).strip()
    if text.lower() in UNAVAILABLE_TOKENS:
        if text == "":
            warnings.append("Blank availability cell treated as unavailable.")
        return set(), warnings

    slots: set[tuple[str, str, str]] = set()
    for part in re.split(r"[,;\n]+", text):
        token = part.strip()
        if not token:
            continue
        low = token.lower()
        if low in UNAVAILABLE_TOKENS:
            continue
        if low in {"recess", "lunch", "break"}:
            if recess_slot:
                slots.add((day_iso, recess_slot[0], recess_slot[1]))
                warnings.append(f"Availability '{token}' on {day_iso} mapped to {recess_slot[0]}-{recess_slot[1]}.")
            else:
                warnings.append(f"Availability '{token}' on {day_iso} was not mapped: recess is section-specific in the timetable.")
            continue
        parsed = parse_time_range(token)
        if not parsed:
            warnings.append(f"Unrecognized availability '{token}' on {day_iso}; treated as unavailable.")
            continue
        expanded = expand_range_to_campaign_slots(parsed[0], parsed[1])
        if not expanded:
            warnings.append(
                f"Availability '{token}' ({parsed[0]}-{parsed[1]}) on {day_iso} is outside 10:00-17:00 campaign slots."
            )
            continue
        for s_hhmm, e_hhmm in expanded:
            slots.add((day_iso, s_hhmm, e_hhmm))
    return slots, warnings


def detect_availability_columns(columns: Iterable[str]) -> dict[str, Optional[str]]:
    cols = list(columns)
    low_map = {c.lower().strip(): c for c in cols}
    mapping: dict[str, Optional[str]] = {
        "name": None,
        "email": None,
        "section": None,
        "year": None,
        "notes": None,
        "2026-10-05": None,
        "2026-10-06": None,
        "2026-10-07": None,
    }

    for c in cols:
        cl = c.lower().strip()
        if mapping["email"] is None and ("email" in cl or "e-mail" in cl):
            mapping["email"] = c
        elif mapping["name"] is None and ("name" in cl and "class" not in cl and "file" not in cl):
            mapping["name"] = c
        elif mapping["section"] is None and ("section" in cl or "sec" == cl or "branch" in cl):
            mapping["section"] = c
        elif mapping["year"] is None and ("year" in cl or "sem" in cl):
            mapping["year"] = c
        elif mapping["notes"] is None and (
            "constraint" in cl or "note" in cl or "specific availability" in cl or "remark" in cl or "comment" in cl
        ):
            mapping["notes"] = c

    day_patterns = {
        "2026-10-05": ["2026-10-05", "5 oct", "oct 5", "5th oct", "05/10", "10/05", "monday", "mon", "day 1"],
        "2026-10-06": ["2026-10-06", "6 oct", "oct 6", "6th oct", "06/10", "10/06", "tuesday", "tue", "day 2"],
        "2026-10-07": ["2026-10-07", "7 oct", "oct 7", "7th oct", "07/10", "10/07", "wednesday", "wed", "day 3"],
    }
    for day_iso, pats in day_patterns.items():
        for c in cols:
            cl = c.lower().strip()
            if any(p in cl for p in pats):
                mapping[day_iso] = c
                break

    for key in ["name", "email", "section", "year", "notes"]:
        if mapping[key] is None and key in low_map:
            mapping[key] = low_map[key]
    return mapping


def load_availability_df(
    df: pd.DataFrame,
    col_map: Optional[dict[str, Optional[str]]] = None,
    recess_slot: Optional[tuple[str, str]] = None,
    campaign_dates: Iterable[str] = CAMPAIGN_DATE_STRS,
) -> tuple[list[Volunteer], list[str]]:
    if df.empty:
        raise RosterError("Availability CSV is empty.")

    target_dates = list(campaign_dates)
    detected = detect_availability_columns(df.columns)
    if col_map:
        for k, v in col_map.items():
            if v:
                detected[k] = v

    missing = [req for req in ["name", *target_dates] if not detected.get(req)]
    if missing:
        raise RosterError(
            f"Missing required availability column(s): {', '.join(missing)}. "
            f"Available columns: {', '.join(map(str, df.columns))}"
        )

    warnings: list[str] = []
    by_key: dict[str, Volunteer] = {}
    name_to_keys: dict[str, list[str]] = {}

    for idx, row in df.iterrows():
        raw_name = str(row[detected["name"]] if pd.notna(row[detected["name"]]) else "").strip()
        if not raw_name:
            warnings.append(f"Row {idx + 2}: skipped because volunteer name is blank.")
            continue
        raw_email = (
            str(row[detected["email"]]).strip()
            if detected.get("email") and pd.notna(row[detected["email"]])
            else ""
        )
        section = (
            str(row[detected["section"]]).strip()
            if detected.get("section") and pd.notna(row[detected["section"]])
            else ""
        )
        year = (
            str(row[detected["year"]]).strip()
            if detected.get("year") and pd.notna(row[detected["year"]])
            else ""
        )
        notes = (
            str(row[detected["notes"]]).strip()
            if detected.get("notes") and pd.notna(row[detected["notes"]])
            else ""
        )

        row_slots: set[tuple[str, str, str]] = set()
        for day_iso in target_dates:
            col_name = detected.get(day_iso)
            cell_val = row[col_name] if col_name else ""
            parsed_slots, cell_warnings = parse_availability_cell(cell_val, day_iso, recess_slot=recess_slot)
            row_slots.update(parsed_slots)
            for w in cell_warnings:
                warnings.append(f"{raw_name}: {w}")

        norm_email = normalize_email(raw_email)
        norm_name = normalize_name(raw_name)
        dedup_key = f"email:{norm_email}" if norm_email else f"name:{norm_name}"

        if not norm_email:
            warnings.append(f"'{raw_name}' has no email; deduplicating by normalized name.")

        if dedup_key in by_key:
            existing = by_key[dedup_key]
            existing.available_slots = row_slots
            if section:
                existing.section = section
            if year:
                existing.year = year
            if notes:
                existing.notes = notes
            warnings.append(f"Duplicate submission for '{raw_name}' merged (latest response kept).")
        else:
            vol = Volunteer(
                vid=dedup_key,
                name=raw_name,
                email=raw_email,
                section=section,
                year=year,
                notes=notes,
                available_slots=row_slots,
            )
            by_key[dedup_key] = vol
            name_to_keys.setdefault(norm_name, []).append(dedup_key)

    for norm_name, keys in name_to_keys.items():
        if len(keys) > 1:
            warnings.append(f"Multiple distinct entries share normalized name '{norm_name}'.")

    volunteers = list(by_key.values())
    if not volunteers:
        raise RosterError("No valid volunteer rows found in availability CSV.")
    return volunteers, warnings


def find_name_matches(volunteers: list[Volunteer], name: str) -> list[Volunteer]:
    target = normalize_name(name)
    if not target:
        return []
    return [v for v in volunteers if normalize_name(v.name) == target]


def apply_priority_members(
    volunteers: list[Volunteer],
    priority_members: list[PriorityMember],
    campaign_dates: Iterable[str] = CAMPAIGN_DATE_STRS,
) -> tuple[list[Volunteer], list[str]]:
    warnings: list[str] = []
    target_dates = list(campaign_dates)
    all_campaign_slots = {(day_iso, s, e) for day_iso in target_dates for s, e in CAMPAIGN_SLOTS}
    vol_by_vid = {v.vid: v for v in volunteers}

    updated = list(volunteers)
    for pm in priority_members:
        pm_name = pm.name.strip()
        if not pm_name:
            continue

        match: Optional[Volunteer] = None
        if pm.target_vid and pm.target_vid in vol_by_vid:
            match = vol_by_vid[pm.target_vid]
        else:
            matches = find_name_matches(updated, pm_name)
            if len(matches) > 1:
                warnings.append(
                    f"Ambiguous priority member '{pm_name}': {len(matches)} form respondents share this name. "
                    "Please select the exact respondent; not guessing or assigning."
                )
                continue
            if len(matches) == 1:
                match = matches[0]

        if match is None:
            if pm.override_all_slots:
                vid = f"override:{normalize_name(pm_name)}"
                new_vol = Volunteer(
                    vid=vid,
                    name=pm_name,
                    email="",
                    section="",
                    year="",
                    notes="Explicit all-slots override (no form response).",
                    available_slots=set(all_campaign_slots),
                    priority=pm.priority,
                    is_core=pm.is_core,
                    override_all_slots=True,
                    has_form_response=False,
                )
                updated.append(new_vol)
                vol_by_vid[vid] = new_vol
                warnings.append(
                    f"Priority member '{new_vol.name}' had no form response; enabled via explicit all-slots override."
                )
            else:
                warnings.append(
                    f"Priority member '{pm_name}' has no matching form response and will not be assigned."
                )
            continue

        match.priority = pm.priority
        match.is_core = pm.is_core
        if pm.override_all_slots:
            match.override_all_slots = True
            match.available_slots = set(all_campaign_slots)
            warnings.append(
                f"Priority member '{match.name}' has explicit all-slots availability override active."
            )

    return updated, warnings


def normalize_weekday(value: object) -> Optional[str]:
    if _is_blank_or_none(value):
        return None
    s = str(value).strip().lower()
    mapping = {
        "mon": "Monday",
        "monday": "Monday",
        "tue": "Tuesday",
        "tues": "Tuesday",
        "tuesday": "Tuesday",
        "wed": "Wednesday",
        "wednesday": "Wednesday",
        "thu": "Thursday",
        "thur": "Thursday",
        "thurs": "Thursday",
        "thursday": "Thursday",
        "fri": "Friday",
        "friday": "Friday",
        "sat": "Saturday",
        "saturday": "Saturday",
        "sun": "Sunday",
        "sunday": "Sunday",
    }
    if s in mapping:
        return mapping[s]
    try:
        return date.fromisoformat(s).strftime("%A")
    except ValueError:
        return None


def _parse_bool(val: object) -> bool:
    if isinstance(val, bool):
        return val
    if _is_blank_or_none(val):
        return False
    return str(val).strip().lower() in {"true", "1", "yes", "y", "reviewed", "confirmed"}


def build_class_identity(branch: str, year: str, section: str, fallback: str = "") -> str:
    parts = [p.strip() for p in (branch, year, section) if p and p.strip()]
    if parts:
        return " | ".join(parts)
    return fallback.strip()


_TIMETABLE_COLUMN_ALIASES = {
    "section": {"section", "sec", "batch", "group"},
    "weekday": {"weekday", "day", "day of week", "date", "campaign date"},
    "start": {"start", "start time", "from", "period start", "time start"},
    "end": {"end", "end time", "to", "period end", "time end"},
    "class": {"class", "class name", "cohort"},
    "course_text": {"course text", "activity", "subject", "course", "paper"},
    "room": {"room", "room no", "room number", "venue", "hall"},
    "status": {"status", "availability", "type"},
    "branch": {"branch", "department", "programme", "program"},
    "year": {"year", "semester", "sem"},
    "reviewed": {"reviewed", "confirmed"},
    "page": {"page", "source page", "source_page"},
}


def _normalise_column_name(value: object) -> str:
    return re.sub(r"\s+", " ", str(value).strip().lower().replace("_", " "))


def _auto_rename_timetable_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Rename unambiguous common timetable headers without asking the uploader to map fields."""
    rename: dict[object, str] = {}
    used: set[str] = set()
    for col in df.columns:
        normal = _normalise_column_name(col)
        matches = [target for target, aliases in _TIMETABLE_COLUMN_ALIASES.items() if normal in aliases]
        if len(matches) == 1 and matches[0] not in used:
            rename[col] = matches[0]
            used.add(matches[0])
    return df.rename(columns=rename)


def parse_timetable_table(
    df: pd.DataFrame,
    source_file: str = "uploaded.csv",
    source_sheet: str = "",
) -> tuple[pd.DataFrame, list[str]]:
    """Automatically parse a row-oriented or grid-style CSV/worksheet into timetable cells.

    Ambiguous or incomplete values become unreviewed UNKNOWN rows; no values are invented.
    """
    if df.empty:
        raise RosterError(f"{source_file}: no usable timetable rows were found.")
    work = _auto_rename_timetable_columns(df).copy()
    lowered = {_normalise_column_name(c) for c in work.columns}
    warnings: list[str] = []

    # A normal row-per-period export. Time ranges in a single column are also accepted.
    if {"weekday", "start", "end"}.issubset(work.columns) or {"weekday", "start"}.issubset(work.columns):
        if "end" not in work.columns:
            parsed = work["start"].map(lambda v: parse_time_range(str(v)) if not _is_blank_or_none(v) else None)
            work["start"] = parsed.map(lambda item: item[0] if item else "")
            work["end"] = parsed.map(lambda item: item[1] if item else "")
        if "status" not in work.columns:
            text_col = "course_text" if "course_text" in work.columns else ("class" if "class" in work.columns else None)
            work["status"] = [
                _classify_branchwise_cell("" if text_col is None else str(v or ""), "", 1.0, False)[0]
                for v in (work[text_col] if text_col else [""] * len(work))
            ]
        if "section" not in work.columns:
            work["section"] = ""
        if "class" not in work.columns:
            work["class"] = ""
        if "course_text" not in work.columns:
            work["course_text"] = work["class"]
        if "source_file" not in work.columns:
            work["source_file"] = source_file
        else:
            work["source_file"] = work["source_file"].where(~work["source_file"].map(_is_blank_or_none), source_file)
        work["source_sheet"] = source_sheet
        if "reviewed" not in work.columns:
            work["reviewed"] = work["status"].astype(str).str.upper().isin({"CLASS", "FREE", "RECESS"})
        parsed, parse_warnings = load_timetable_df(work)
        return parsed, warnings + parse_warnings

    # A grid has a weekday/section row followed by period-range columns. Reuse the
    # conservative grid parser: only structurally certain blank cells are FREE.
    table = df.fillna("").astype(str).values.tolist()
    rows, _, _ = parse_branchwise_2d_table(
        table, source_file=source_file, page=1, branch="", year=""
    )
    if not rows:
        raise RosterError(
            f"{source_file}: could not identify section, weekday, and period boundaries; no usable timetable rows were extracted."
        )
    detected_section_tokens = {cell.strip() for row in table for cell in row if _SECTION_RE.match(cell.strip())}
    if len(detected_section_tokens) > 1 and {str(row.get("section", "")) for row in rows} == {"General"}:
        raise RosterError(
            f"{source_file}: detected multiple section labels ({', '.join(sorted(detected_section_tokens))}) "
            "but could not map them to timetable rows; no generic-section import was created."
        )
    parsed, parse_warnings = load_timetable_df(pd.DataFrame(rows))
    parsed["source_sheet"] = source_sheet
    return parsed, warnings + parse_warnings


def workbook_relevant_sheets(file_path: Path) -> list[str]:
    """Return worksheets that look like timetables, ordered by parsing confidence."""
    try:
        book = pd.ExcelFile(file_path)
    except Exception as exc:
        raise RosterError(f"{file_path.name}: unreadable XLSX file ({exc}).") from exc
    ranked: list[tuple[int, str]] = []
    for sheet in book.sheet_names:
        preview = pd.read_excel(file_path, sheet_name=sheet, nrows=12, header=None)
        text = " ".join(str(x) for x in preview.fillna("").values.ravel())
        score = len(_TIME_RANGE_RE.findall(text)) * 3 + len(_DAY_RE.findall(text)) * 2
        headers = {_normalise_column_name(x) for x in (preview.iloc[0].tolist() if not preview.empty else [])}
        normalized_period_headers = {
            "branch", "year", "section", "class", "weekday", "start", "end", "status",
            "course text", "room", "source file", "source page", "confidence", "reviewed",
        }
        matched_headers = len(headers & normalized_period_headers)
        # A normalized period sheet is authoritative over summaries/review notes.
        score += matched_headers * 10
        if score >= 4:
            ranked.append((score, sheet))
    if not ranked:
        return []
    ranked.sort(reverse=True)
    # A clear winner is selected silently. Only an equal-confidence tie requires
    # the user to identify the worksheet.
    top_score = ranked[0][0]
    return [sheet for score, sheet in ranked if score == top_score]


def parse_timetable_file(
    file_path: Path, source_file: Optional[str] = None, worksheet: Optional[str] = None
) -> tuple[pd.DataFrame, list[str], list[str]]:
    """Parse CSV or XLSX and return parsed cells, warnings, and relevant worksheet names."""
    filename = source_file or file_path.name
    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        try:
            raw = pd.read_csv(file_path)
        except Exception as exc:
            raise RosterError(f"{filename}: unreadable CSV file ({exc}).") from exc
        parsed, warnings = parse_timetable_table(raw, filename)
        return parsed, warnings, []
    if suffix != ".xlsx":
        raise RosterError(f"{filename}: unsupported timetable file type '{suffix}'. Use .csv or .xlsx.")
    relevant = workbook_relevant_sheets(file_path)
    if not relevant:
        raise RosterError(f"{filename}: no usable timetable worksheet was detected.")
    selected = worksheet or relevant[0]
    if selected not in relevant:
        raise RosterError(f"{filename}: worksheet '{selected}' is not a detected timetable sheet.")
    try:
        raw = pd.read_excel(file_path, sheet_name=selected)
    except Exception as exc:
        raise RosterError(f"{filename}: could not read worksheet '{selected}' ({exc}).") from exc
    parsed, warnings = parse_timetable_table(raw, filename, selected)
    return parsed, warnings, relevant


def load_timetable_df(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    if df.empty:
        return pd.DataFrame(columns=TIMETABLE_REQUIRED_COLS), []
    renamed = {c: str(c).strip().lower() for c in df.columns}
    work = df.rename(columns=renamed).copy()

    if "course_text" not in work.columns and "raw_text" in work.columns:
        work["course_text"] = work["raw_text"]

    if "class" not in work.columns and (
        "branch" in work.columns or "section" in work.columns
    ):
        work["class"] = ""

    defaults = {
        "branch": "",
        "year": "",
        "section": "",
        "source_file": "uploaded.csv",
        "page": 1,
        "reviewed": False,
        "room": "",
        "course_text": "",
        "confidence": 1.0,
        "source_sheet": "",
        "source_date": "",
        "source_page": 1,
    }
    for col in TIMETABLE_REQUIRED_COLS:
        if col not in work.columns:
            if col in defaults:
                work[col] = defaults[col]
            else:
                raise RosterError(
                    f"Missing required timetable column '{col}'. Expected: {', '.join(TIMETABLE_REQUIRED_COLS)}"
                )

    warnings: list[str] = []
    rows: list[dict[str, object]] = []
    for idx, r in work.iterrows():
        branch = "" if _is_blank_or_none(r["branch"]) else str(r["branch"]).strip()
        year = "" if _is_blank_or_none(r["year"]) else str(r["year"]).strip()
        section = "" if _is_blank_or_none(r["section"]) else str(r["section"]).strip()
        cls_raw = "" if _is_blank_or_none(r["class"]) else str(r["class"]).strip()
        cls_name = cls_raw or build_class_identity(branch, year, section)

        raw_weekday = r["weekday"]
        weekday = normalize_weekday(raw_weekday)
        source_date = ""
        if not _is_blank_or_none(raw_weekday):
            try:
                source_date = pd.Timestamp(raw_weekday).date().isoformat()
            except (TypeError, ValueError):
                pass
        start = None if _is_blank_or_none(r["start"]) else _parse_single_time(str(r["start"]))
        end = None if _is_blank_or_none(r["end"]) else _parse_single_time(str(r["end"]))
        status_raw = "UNKNOWN" if _is_blank_or_none(r["status"]) else str(r["status"]).strip().upper()
        if status_raw == "BREAK":
            status_raw = "RECESS"
        course_text = "" if _is_blank_or_none(r["course_text"]) else str(r["course_text"]).strip()
        room = "" if _is_blank_or_none(r["room"]) else str(r["room"]).strip()
        source_file = "" if _is_blank_or_none(r["source_file"]) else str(r["source_file"]).strip()
        source_sheet = "" if _is_blank_or_none(r["source_sheet"]) else str(r["source_sheet"]).strip()

        # Room-occupancy notes must be treated as room warnings, never as CLASS periods
        if status_raw in {"NOTE", "OCCUPANCY", "ROOM_NOTE"} or (
            not section and not cls_raw and _OCCUPANCY_NOTE_RE.search(course_text)
        ):
            warnings.append(
                f"Row {idx + 2} ({source_file or 'CSV'}): room/occupancy note (review effect on visits): "
                f"{course_text or room}"
            )
            continue
        try:
            page = int(r["page"]) if not _is_blank_or_none(r["page"]) else 1
        except (TypeError, ValueError):
            page = 1
        try:
            conf = float(r["confidence"]) if not _is_blank_or_none(r["confidence"]) else 1.0
        except (TypeError, ValueError):
            conf = 0.0
        reviewed = _parse_bool(r["reviewed"])

        if status_raw not in ALLOWED_TIMETABLE_STATUSES:
            warnings.append(f"Row {idx + 2}: unknown status '{status_raw}' normalized to UNKNOWN.")
            status_raw = "UNKNOWN"

        if start and end and to_minutes(end) <= to_minutes(start):
            warnings.append(f"Row {idx + 2}: invalid time range '{start}-{end}' flagged as UNKNOWN and unreviewed.")
            status_raw = "UNKNOWN"
            reviewed = False

        if not cls_name or not weekday or not start or not end:
            if cls_name or weekday or start or end or status_raw != "UNKNOWN":
                warnings.append(f"Row {idx + 2}: incomplete class/weekday/time flagged as unreviewed.")
            reviewed = False

        rows.append(
            {
                "branch": branch,
                "year": year,
                "section": section,
                "class": cls_name,
                "weekday": weekday or ("" if _is_blank_or_none(r["weekday"]) else str(r["weekday"]).strip()),
                "start": start or ("" if _is_blank_or_none(r["start"]) else str(r["start"]).strip()),
                "end": end or ("" if _is_blank_or_none(r["end"]) else str(r["end"]).strip()),
                "status": status_raw,
                "course_text": course_text,
                "room": room,
                "source_file": source_file,
                "page": page,
                "confidence": round(conf, 2),
                "reviewed": reviewed,
                "source_sheet": source_sheet,
                "source_date": source_date,
                "source_page": page,
            }
        )

    return pd.DataFrame(rows, columns=TIMETABLE_REQUIRED_COLS), warnings


def timetable_import_report(df: pd.DataFrame, source_name: str = "") -> dict[str, object]:
    """Return UI-ready, factual import counts without treating uncertain rows as valid/free."""
    status_counts = {status: 0 for status in sorted(ALLOWED_TIMETABLE_STATUSES)}
    if not df.empty and "status" in df.columns:
        actual = df["status"].fillna("UNKNOWN").astype(str).str.upper().value_counts().to_dict()
        status_counts.update({key: int(value) for key, value in actual.items() if key in status_counts})
    needs_review = int((~df["reviewed"].fillna(False).astype(bool)).sum()) if not df.empty else 0
    return {
        "file": source_name,
        "sheets": sorted({str(x) for x in df.get("source_sheet", pd.Series(dtype=str)).dropna() if str(x).strip()}),
        "total_rows_read": len(df),
        "valid_periods_imported": len(df),
        "branches": int(df["branch"].replace("", pd.NA).nunique()) if not df.empty else 0,
        "years": int(df["year"].replace("", pd.NA).nunique()) if not df.empty else 0,
        "sections": int(df["section"].replace("", pd.NA).nunique()) if not df.empty else 0,
        "weekdays": int(df["weekday"].replace("", pd.NA).nunique()) if not df.empty else 0,
        "status_counts": status_counts,
        "needs_review": needs_review,
    }


def detect_timetable_csv_format(columns: Iterable[str]) -> str:
    """Detect whether a CSV is 'weekly' period data, 'visit' candidate rows, or 'ambiguous'."""
    low = {str(c).strip().lower() for c in columns}
    has_weekly = {"weekday", "start", "end", "status"}.issubset(low)
    has_visit = {"class", "day", "start", "end"}.issubset(low) and "weekday" not in low
    if has_weekly and not has_visit:
        return "weekly"
    if has_visit and not has_weekly:
        return "visit"
    return "ambiguous"


def load_campaign_visits_csv(
    df: pd.DataFrame,
    col_map: Optional[dict[str, Optional[str]]] = None,
    default_needed: int = 3,
    campaign_dates: Iterable[str] = CAMPAIGN_DATE_STRS,
    source_name: str = "uploaded_visits.csv",
) -> tuple[pd.DataFrame, list[str]]:
    """Validate and normalize Format B (Campaign visit rows: class,day,start,end,room,needed)."""
    if df.empty:
        raise RosterError("Campaign visit CSV is empty.")

    work = df.copy()
    if col_map:
        rename_dict = {v: k for k, v in col_map.items() if v and v in work.columns}
        work = work.rename(columns=rename_dict)
    work = work.rename(columns={c: str(c).strip().lower() for c in work.columns})

    required = ["class", "day", "start", "end"]
    missing = [c for c in required if c not in work.columns]
    if missing:
        raise RosterError(
            f"Missing required campaign visit column(s): {', '.join(missing)}. "
            "Expected: class, day, start, end, room, needed."
        )

    allowed_dates = set(campaign_dates)
    warnings: list[str] = []
    rows: list[dict[str, object]] = []
    cols_out = ["class", "day", "weekday", "start", "end", "room", "needed", "source_file", "reviewed", "status", "availability_type"]

    for idx, r in work.iterrows():
        cls_name = "" if _is_blank_or_none(r.get("class")) else str(r.get("class")).strip()
        day_raw = "" if _is_blank_or_none(r.get("day")) else str(r.get("day")).strip()
        start_raw = "" if _is_blank_or_none(r.get("start")) else str(r.get("start")).strip()
        end_raw = "" if _is_blank_or_none(r.get("end")) else str(r.get("end")).strip()
        if not cls_name or not day_raw or not start_raw or not end_raw:
            raise RosterError(f"Visit CSV row {idx + 2}: missing required class, day, start, or end.")

        try:
            day_iso = date.fromisoformat(day_raw).isoformat()
        except ValueError as exc:
            raise RosterError(f"Visit CSV row {idx + 2}: invalid date '{day_raw}' (expected YYYY-MM-DD).") from exc

        start = _parse_single_time(start_raw)
        end = _parse_single_time(end_raw)
        if not start or not end or to_minutes(end) <= to_minutes(start):
            raise RosterError(f"Visit CSV row {idx + 2}: invalid time range '{start_raw}' - '{end_raw}'.")

        room = "" if _is_blank_or_none(r.get("room")) else str(r.get("room")).strip()
        needed_val = default_needed
        if "needed" in work.columns and not _is_blank_or_none(r.get("needed")):
            try:
                needed_val = int(r.get("needed"))
            except (TypeError, ValueError) as exc:
                raise RosterError(f"Visit CSV row {idx + 2}: invalid needed crew '{r.get('needed')}'.") from exc
            if needed_val not in {3, 4}:
                raise RosterError(f"Visit CSV row {idx + 2}: needed crew must be 3 or 4 (got {needed_val}).")

        if allowed_dates and day_iso not in allowed_dates:
            warnings.append(f"Visit CSV row {idx + 2} ({cls_name} on {day_iso}) skipped: date not in selected campaign dates.")
            continue

        rows.append(
            {
                "class": cls_name,
                "day": day_iso,
                "weekday": weekday_for_date(day_iso),
                "start": start,
                "end": end,
                "room": room,
                "needed": needed_val,
                "source_file": source_name,
                "reviewed": True,
                "status": "FREE",
                "availability_type": "FREE",
            }
        )

    return pd.DataFrame(rows, columns=cols_out), warnings


def derive_visit_candidates(
    timetable_df: pd.DataFrame,
    default_needed: int = 3,
    one_visit_per_class: bool = True,
    campaign_dates: Iterable[str] = CAMPAIGN_DATE_STRS,
) -> tuple[pd.DataFrame, list[str]]:
    """Derive visit candidates only from reviewed, explicitly FREE timetable periods."""
    cols = [
        "class",
        "day",
        "weekday",
        "start",
        "end",
        "room",
        "needed",
        "source_file",
        "reviewed",
        "status",
        "availability_type",
    ]
    warnings: list[str] = []
    date_list = list(campaign_dates)
    if not date_list:
        return pd.DataFrame(columns=cols), ["No campaign dates selected."]

    weekday_to_dates: dict[str, list[str]] = {}
    for d_iso in date_list:
        wd = weekday_for_date(d_iso)
        weekday_to_dates.setdefault(wd, []).append(d_iso)

    # Compute last scheduled CLASS end minute per (class, weekday)
    last_class_end: dict[tuple[str, str], int] = {}
    for _, r in timetable_df.iterrows():
        cls_name = "" if _is_blank_or_none(r.get("class")) else str(r.get("class")).strip()
        wd = normalize_weekday(r.get("weekday"))
        st_val = "" if _is_blank_or_none(r.get("status")) else str(r.get("status")).strip().upper()
        s_t = None if _is_blank_or_none(r.get("start")) else _parse_single_time(str(r.get("start")))
        e_t = None if _is_blank_or_none(r.get("end")) else _parse_single_time(str(r.get("end")))
        if cls_name and wd and st_val == "CLASS" and s_t and e_t and _parse_bool(r.get("reviewed", False)):
            key = (cls_name, wd)
            last_class_end[key] = max(last_class_end.get(key, 0), to_minutes(e_t))

    campaign_slot_set = set(CAMPAIGN_SLOTS)
    candidates: list[dict[str, object]] = []

    for _, r in timetable_df.iterrows():
        cls_name = "" if _is_blank_or_none(r.get("class")) else str(r.get("class")).strip()
        if not cls_name:
            continue
        if not _parse_bool(r.get("reviewed", False)):
            continue
        status = "UNKNOWN" if _is_blank_or_none(r.get("status")) else str(r.get("status")).strip().upper()
        if status == "UNKNOWN" or status not in FREE_STATUSES:
            continue

        weekday = normalize_weekday(r.get("weekday"))
        if weekday not in weekday_to_dates:
            continue
        source_date = "" if _is_blank_or_none(r.get("source_date")) else str(r.get("source_date")).strip()
        target_dates = weekday_to_dates[weekday]
        if source_date:
            # A dated row is evidence only for that date; never extrapolate it to
            # another campaign day that happens to share the weekday.
            if source_date not in target_dates:
                continue
            target_dates = [source_date]
        start = None if _is_blank_or_none(r.get("start")) else _parse_single_time(str(r.get("start")))
        end = None if _is_blank_or_none(r.get("end")) else _parse_single_time(str(r.get("end")))
        if not start or not end:
            continue

        one_hour_slots = expand_range_to_campaign_slots(start, end)
        if not one_hour_slots:
            continue

        room = "" if _is_blank_or_none(r.get("room")) else str(r.get("room")).strip()
        source_file = "" if _is_blank_or_none(r.get("source_file")) else str(r.get("source_file")).strip()
        last_end = last_class_end.get((cls_name, weekday), -1)

        for slot_s, slot_e in one_hour_slots:
            if (slot_s, slot_e) not in campaign_slot_set:
                continue
            avail_type = "AFTER_CLASS" if (last_end >= 0 and to_minutes(slot_s) >= last_end) else "FREE"
            for d_iso in target_dates:
                candidates.append(
                    {
                        "class": cls_name,
                        "day": d_iso,
                        "weekday": weekday,
                        "start": slot_s,
                        "end": slot_e,
                        "room": room,
                        "needed": default_needed,
                        "source_file": source_file,
                        "reviewed": True,
                        "status": status,
                        "availability_type": avail_type,
                    }
                )

    if not candidates:
        return pd.DataFrame(columns=cols), warnings

    cand_df = pd.DataFrame(candidates, columns=cols).drop_duplicates(subset=["class", "day", "start", "end"])
    cand_df = cand_df.sort_values(["day", "start", "class"]).reset_index(drop=True)

    if one_visit_per_class:
        selected = cand_df.drop_duplicates(subset=["class"], keep="first").reset_index(drop=True)
        if len(selected) < len(cand_df):
            warnings.append(
                f"One-visit-per-class active: selected {len(selected)} visit(s) from {len(cand_df)} confirmed free slots."
            )
        return selected, warnings

    return cand_df, warnings


def filter_valid_candidate_rows(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df.copy()
    valid_mask = [
        not _is_blank_or_none(r.get("class"))
        and not _is_blank_or_none(r.get("day"))
        and not _is_blank_or_none(r.get("start"))
        and not _is_blank_or_none(r.get("end"))
        for _, r in df.iterrows()
    ]
    return df.loc[valid_mask].reset_index(drop=True)


def visits_from_df(df: pd.DataFrame, default_needed: int = 3) -> list[Visit]:
    clean_df = filter_valid_candidate_rows(df)
    visits: list[Visit] = []
    for idx, r in clean_df.iterrows():
        cls_name = str(r.get("class", "")).strip()
        day = str(r.get("day", "")).strip()
        start = _parse_single_time(str(r.get("start", ""))) or str(r.get("start", "")).strip()
        end = _parse_single_time(str(r.get("end", ""))) or str(r.get("end", "")).strip()
        room = "" if _is_blank_or_none(r.get("room")) else str(r.get("room")).strip()
        needed_raw = r.get("needed", default_needed)
        needed = int(default_needed if _is_blank_or_none(needed_raw) else needed_raw)
        reviewed = _parse_bool(r.get("reviewed", True))
        source_file = "" if _is_blank_or_none(r.get("source_file")) else str(r.get("source_file")).strip()
        status = "FREE" if _is_blank_or_none(r.get("status")) else str(r.get("status")).strip().upper()
        visits.append(
            Visit(
                visit_id=f"V{idx + 1:03d}_{cls_name}_{day}_{start}",
                class_name=cls_name,
                day=day,
                start=start,
                end=end,
                room=room,
                needed=needed,
                reviewed=reviewed,
                source_file=source_file,
                status=status,
            )
        )
    return visits


# --- Branchwise Multi-Section Timetable Parser ---

_ROOM_RE = re.compile(
    r"\b(?:DT-\d{3}|B[12]\s*lab|Biomedical\s+building|Electrical\s+building|[A-Z]{1,4}-\d{2,4})\b",
    re.IGNORECASE,
)
_DAY_RE = re.compile(
    r"\b(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Mon|Tue|Tues|Wed|Thu|Thur|Thurs|Fri|Sat)\b",
    re.IGNORECASE,
)
_TIME_RANGE_RE = re.compile(
    r"(\d{1,2}(?::\d{2})?\s*(?:AM|PM)?\s*(?:–|—|-|to)\s*\d{1,2}(?::\d{2})?\s*(?:AM|PM)?)",
    re.IGNORECASE,
)
_SECTION_RE = re.compile(r"^(?:SAP[\s\-_]*)?[A-Z]{1,3}[\s\-_]?\d{1,2}$", re.IGNORECASE)
_BRANCH_RE = re.compile(
    r"\b(B\.?\s*Tech\.?\s*(?:CSE|IT|ECE|EE|ME|CE|AI|DS|Biomedical|Civil|Mechanical|Electrical)|"
    r"M\.?\s*Tech\.?\s*[A-Za-z]+|BCA|MCA|BBA|MBA|B\.?\s*Sc\.?\s*[A-Za-z]+)\b",
    re.IGNORECASE,
)
_YEAR_RE = re.compile(r"\b(\d(?:st|nd|rd|th)\s*Year|(?:First|Second|Third|Fourth)\s*Year|Sem(?:ester)?\s*[1-8])\b", re.IGNORECASE)
_OCCUPANCY_NOTE_RE = re.compile(
    r"\b(note|occupied|occupancy|shifted|reserved|biomedical\s+building|electrical\s+building)\b",
    re.IGNORECASE,
)


def parse_header_metadata(text: str, rel_path: str = "") -> tuple[str, str]:
    """Extract (branch, year) from page header text and folder/file metadata."""
    combined = f"{text}\n{rel_path.replace('/', ' ').replace('_', ' ')}"
    bm = _BRANCH_RE.search(combined)
    branch = re.sub(r"\s+", " ", bm.group(1)).replace("B.Tech", "BTech").replace("B. Tech", "BTech").strip() if bm else ""
    ym = _YEAR_RE.search(combined)
    if ym:
        raw_yr = re.sub(r"\s+", " ", ym.group(1)).strip()
        year = re.sub(r"(?i)\b(year|semester|sem)\b", lambda m: m.group(1).capitalize(), raw_yr)
        year = re.sub(r"(?i)^(\d)(st|nd|rd|th)", lambda m: f"{m.group(1)}{m.group(2).lower()}", year)
    else:
        year = ""
    return branch, year


def extract_occupancy_notes(lines: list[str], source_file: str, page: int) -> list[str]:
    """Extract outside-grid room/building occupancy notes as separate warnings."""
    notes: list[str] = []
    for line in lines:
        clean = " ".join(line.split()).strip()
        if len(clean) < 12:
            continue
        if _OCCUPANCY_NOTE_RE.search(clean) and not _DAY_RE.match(clean):
            notes.append(f"{source_file} (p.{page}) room/occupancy note (review effect on visits): {clean}")
    return notes


def _classify_branchwise_cell(
    course_text: str,
    default_room: str,
    conf: float,
    grid_confident: bool,
) -> tuple[str, str, bool]:
    """Classify a cell into (status, room, reviewed)."""
    clean = " ".join(course_text.split()).strip()
    rm = _ROOM_RE.search(clean)
    room = rm.group(0) if rm else default_room
    low = clean.lower()

    if not clean:
        if grid_confident:
            return "FREE", default_room, True
        return "UNKNOWN", default_room, False

    if any(tok in low for tok in ("recess", "lunch", "break")):
        return "RECESS", room, conf >= CERTAINTY_THRESHOLD
    if any(tok in low for tok in ("free", "vacant", "no class", "library")):
        return "FREE", room, conf >= CERTAINTY_THRESHOLD
    if conf >= CERTAINTY_THRESHOLD and len(clean) >= 2:
        return "CLASS", room, True
    return "UNKNOWN", room, False


def parse_branchwise_2d_table(
    table: list[list[Optional[str]]],
    source_file: str,
    page: int,
    branch: str,
    year: str,
    carry_period_cols: Optional[list[tuple[int, str, str]]] = None,
    carry_weekday: Optional[str] = None,
) -> tuple[list[dict[str, object]], list[tuple[int, str, str]], Optional[str]]:
    """
    Parse a branchwise multi-section 2D table.
    Supports weekday blocks spanning multiple section rows, dedicated Section & Room columns,
    and multi-page continuation via carry_period_cols and carry_weekday.
    """
    if not table:
        return [], carry_period_cols or [], carry_weekday

    cleaned = [[(" ".join(str(c or "").split())).strip() for c in row] for row in table]
    n_cols = max(len(r) for r in cleaned)
    cleaned = [r + [""] * (n_cols - len(r)) for r in cleaned]

    # Locate period header row (if present on this page)
    header_idx: Optional[int] = None
    period_cols: list[tuple[int, str, str]] = []
    day_col: Optional[int] = None
    sec_col: Optional[int] = None
    room_col: Optional[int] = None

    for r_idx, row in enumerate(cleaned[:4]):
        found_times = []
        for c_idx, cell in enumerate(row):
            tr = parse_time_range(cell)
            if tr:
                found_times.append((c_idx, tr[0], tr[1]))
        if found_times:
            header_idx = r_idx
            period_cols = found_times
            for c_idx, cell in enumerate(row):
                cl = cell.lower()
                if any(k in cl for k in ("day", "weekday")):
                    day_col = c_idx
                elif any(k in cl for k in ("sec", "section", "group", "batch")):
                    sec_col = c_idx
                elif any(k in cl for k in ("room", "venue", "hall")):
                    room_col = c_idx
            break

    data_start = (header_idx + 1) if header_idx is not None else 0
    if not period_cols and carry_period_cols:
        period_cols = carry_period_cols

    if not period_cols:
        return [], [], carry_weekday

    if day_col is None:
        day_col = 0
    if sec_col is None:
        # Infer section column if column 1 looks like section labels (A1, A2, SAP-1)
        for r in cleaned[data_start:]:
            if len(r) > 1 and _SECTION_RE.match(r[1]):
                sec_col = 1
                break
    if room_col is None and sec_col is not None and len(cleaned[0]) > sec_col + 1:
        first_period_col = min(c for c, _, _ in period_cols)
        if sec_col + 1 < first_period_col:
            room_col = sec_col + 1

    rows_out: list[dict[str, object]] = []
    current_weekday = carry_weekday

    for r in cleaned[data_start:]:
        wd_cell = normalize_weekday(r[day_col]) if day_col < len(r) else None
        if wd_cell:
            current_weekday = wd_cell
        if not current_weekday:
            continue

        sec_val = r[sec_col].strip() if (sec_col is not None and sec_col < len(r)) else ""
        if not sec_val and sec_col is not None:
            # Skip non-section summary/footer rows inside table
            continue
        section = sec_val or "General"
        default_room = r[room_col].strip() if (room_col is not None and room_col < len(r)) else ""
        class_id = build_class_identity(branch, year, section, fallback=Path(source_file).stem)

        for c_idx, s_hhmm, e_hhmm in period_cols:
            if c_idx >= len(r):
                continue
            cell_text = r[c_idx]
            status, room, reviewed = _classify_branchwise_cell(
                cell_text, default_room=default_room, conf=0.95, grid_confident=True
            )
            rows_out.append(
                {
                    "branch": branch,
                    "year": year,
                    "section": section,
                    "class": class_id,
                    "weekday": current_weekday,
                    "start": s_hhmm,
                    "end": e_hhmm,
                    "status": status,
                    "course_text": cell_text,
                    "room": room,
                    "source_file": source_file,
                    "page": page,
                    "confidence": 0.95 if cell_text else 0.85,
                    "reviewed": reviewed,
                }
            )

    return rows_out, period_cols, current_weekday


@dataclass
class OCRBox:
    x0: float
    y0: float
    x1: float
    y1: float
    text: str
    conf: float = 1.0

    @property
    def cx(self) -> float:
        return (self.x0 + self.x1) / 2.0

    @property
    def cy(self) -> float:
        return (self.y0 + self.y1) / 2.0


def reconstruct_grid_from_boxes(
    boxes: list[OCRBox],
    source_file: str,
    page: int = 1,
    branch: str = "",
    year: str = "",
    default_section: str = "General",
) -> list[dict[str, object]]:
    """Reconstruct a 2D weekday x time-slot grid from positioned OCR/PDF boxes."""
    if not boxes:
        return []

    heights = [max(4.0, b.y1 - b.y0) for b in boxes]
    y_tol = max(8.0, (sum(heights) / len(heights)) * 0.75)
    sorted_boxes = sorted(boxes, key=lambda b: (b.cy, b.x0))
    lines: list[list[OCRBox]] = []
    for b in sorted_boxes:
        if not lines or abs(b.cy - sum(x.cy for x in lines[-1]) / len(lines[-1])) > y_tol:
            lines.append([b])
        else:
            lines[-1].append(b)

    weekday_anchors: list[tuple[float, float, str]] = []
    time_anchors: list[tuple[float, float, str, str]] = []

    for line in lines:
        line_sorted = sorted(line, key=lambda b: b.x0)
        merged: list[OCRBox] = []
        for b in line_sorted:
            if merged and (b.x0 - merged[-1].x1) <= 22.0:
                prev = merged[-1]
                merged[-1] = OCRBox(
                    prev.x0,
                    min(prev.y0, b.y0),
                    b.x1,
                    max(prev.y1, b.y1),
                    f"{prev.text} {b.text}",
                    min(prev.conf, b.conf),
                )
            else:
                merged.append(b)
        for seg in merged:
            dm = _DAY_RE.search(seg.text)
            if dm:
                wd = normalize_weekday(dm.group(1))
                if wd:
                    weekday_anchors.append((seg.cx, seg.cy, wd))
            tm = _TIME_RANGE_RE.search(seg.text)
            if tm:
                parsed = parse_time_range(tm.group(1))
                if parsed:
                    time_anchors.append((seg.cx, seg.cy, parsed[0], parsed[1]))

    if not weekday_anchors or not time_anchors:
        return []

    rows_out: list[dict[str, object]] = []
    class_id = build_class_identity(branch, year, default_section, fallback=Path(source_file).stem)
    for _, wd_y, wd_name in weekday_anchors:
        for tm_x, _, s_hhmm, e_hhmm in time_anchors:
            cell_boxes = [
                b
                for b in boxes
                if abs(b.cy - wd_y) <= y_tol * 2.0
                and abs(b.cx - tm_x) <= 65.0
                and not _DAY_RE.fullmatch(b.text.strip())
                and not _TIME_RANGE_RE.search(b.text)
            ]
            raw_text = " ".join(b.text for b in sorted(cell_boxes, key=lambda b: (b.y0, b.x0))).strip()
            conf = (sum(b.conf for b in cell_boxes) / len(cell_boxes)) if cell_boxes else 0.45
            # Box-based OCR without explicit grid lines cannot guarantee cell boundary certainty on blanks
            status, room, reviewed = _classify_branchwise_cell(
                raw_text, default_room="", conf=conf, grid_confident=False
            )
            rows_out.append(
                {
                    "branch": branch,
                    "year": year,
                    "section": default_section,
                    "class": class_id,
                    "weekday": wd_name,
                    "start": s_hhmm,
                    "end": e_hhmm,
                    "status": status,
                    "course_text": raw_text,
                    "room": room,
                    "source_file": source_file,
                    "page": page,
                    "confidence": round(conf, 2),
                    "reviewed": reviewed,
                }
            )
    return rows_out


def _boxes_from_tesseract_dict(data: dict) -> list[OCRBox]:
    boxes: list[OCRBox] = []
    n = len(data.get("text", []))
    for i in range(n):
        txt = str(data["text"][i] or "").strip()
        if not txt:
            continue
        try:
            raw_conf = float(data["conf"][i])
        except (TypeError, ValueError):
            raw_conf = -1.0
        conf = max(0.0, min(1.0, raw_conf / 100.0)) if raw_conf >= 0 else 0.4
        x, y, w, h = float(data["left"][i]), float(data["top"][i]), float(data["width"][i]), float(data["height"][i])
        boxes.append(OCRBox(x, y, x + w, y + h, txt, conf))
    return boxes


def _extract_timetable_rows_local(
    file_path: Path,
    source_file: str,
    default_class: str,
) -> tuple[list[dict[str, object]], list[str]]:
    """Extract section-level timetable rows across all pages locally using PyMuPDF and/or pytesseract."""
    warnings: list[str] = []
    all_rows: list[dict[str, object]] = []
    suffix = file_path.suffix.lower()

    if suffix == ".pdf":
        try:
            import pymupdf  # type: ignore
        except ImportError:
            return [], [f"{source_file}: PyMuPDF not installed; cannot extract PDF locally."]
        doc = pymupdf.open(str(file_path))
        try:
            carry_branch, carry_year = parse_header_metadata("", source_file)
            carry_period_cols: list[tuple[int, str, str]] = []
            carry_weekday: Optional[str] = None

            for page_idx, page in enumerate(doc):
                page_num = page_idx + 1
                page_text = page.get_text("text") or ""
                hdr_branch, hdr_year = parse_header_metadata(page_text, source_file)
                if hdr_branch:
                    carry_branch = hdr_branch
                if hdr_year:
                    carry_year = hdr_year

                warnings.extend(extract_occupancy_notes(page_text.splitlines(), source_file, page_num))

                page_rows: list[dict[str, object]] = []
                try:
                    tabs = page.find_tables()
                    for tab in tabs.tables:
                        t_rows, carry_period_cols, carry_weekday = parse_branchwise_2d_table(
                            tab.extract(),
                            source_file=source_file,
                            page=page_num,
                            branch=carry_branch,
                            year=carry_year,
                            carry_period_cols=carry_period_cols,
                            carry_weekday=carry_weekday,
                        )
                        page_rows.extend(t_rows)
                except Exception:
                    pass

                if not page_rows:
                    words = page.get_text("words") or []
                    if words:
                        boxes = [OCRBox(w[0], w[1], w[2], w[3], str(w[4]), 0.95) for w in words]
                        page_rows.extend(
                            reconstruct_grid_from_boxes(
                                boxes, source_file=source_file, page=page_num, branch=carry_branch, year=carry_year
                            )
                        )
                    else:
                        try:
                            from PIL import Image
                            import pytesseract  # type: ignore

                            pix = page.get_pixmap(dpi=250)
                            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                            data = pytesseract.image_to_data(img, output_type=pytesseract.Output.DICT)
                            boxes = _boxes_from_tesseract_dict(data)
                            page_rows.extend(
                                reconstruct_grid_from_boxes(
                                    boxes, source_file=source_file, page=page_num, branch=carry_branch, year=carry_year
                                )
                            )
                        except Exception as exc:
                            warnings.append(f"{source_file} p.{page_num}: local OCR failed ({exc}).")

                all_rows.extend(page_rows)
        finally:
            doc.close()

    elif suffix in {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff"}:
        try:
            from PIL import Image
            import pytesseract  # type: ignore

            with Image.open(file_path) as img:
                data = pytesseract.image_to_data(img, output_type=pytesseract.Output.DICT)
                txt = pytesseract.image_to_string(img)
            branch, year = parse_header_metadata(txt, source_file)
            warnings.extend(extract_occupancy_notes(txt.splitlines(), source_file, 1))
            boxes = _boxes_from_tesseract_dict(data)
            all_rows.extend(
                reconstruct_grid_from_boxes(boxes, source_file=source_file, page=1, branch=branch, year=year)
            )
        except Exception as exc:
            warnings.append(f"{source_file}: local OCR failed ({exc}).")
    else:
        warnings.append(f"{source_file}: unsupported timetable file type '{suffix}'.")

    return all_rows, warnings


# --- Persistent Timetable Library ---

def _file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _apply_saved_mapping(df: pd.DataFrame, mapping: dict[str, str]) -> pd.DataFrame:
    if df.empty or not mapping:
        return df
    out = df.copy()
    branch = str(mapping.get("branch", "")).strip()
    year = str(mapping.get("year", "")).strip()
    section = str(mapping.get("section", "")).strip()
    explicit_cls = str(mapping.get("class", "")).strip()
    if branch:
        out["branch"] = branch
    if year:
        out["year"] = year
    if section:
        out["section"] = section
    if explicit_cls:
        out["class"] = explicit_cls
    elif branch or year or section:
        out["class"] = [
            build_class_identity(str(r["branch"]), str(r["year"]), str(r["section"]), str(r["class"]))
            for _, r in out.iterrows()
        ]
    return out


def load_saved_library(library_dir: Path) -> tuple[pd.DataFrame, list[dict[str, object]], dict[str, dict[str, str]]]:
    index_path = library_dir / "library_index.json"
    dataset_path = library_dir / "timetable_dataset.csv"
    mappings_path = library_dir / "class_mappings.json"

    index_items: list[dict[str, object]] = []
    if index_path.exists():
        index_items = json.loads(index_path.read_text(encoding="utf-8"))

    mappings: dict[str, dict[str, str]] = {}
    if mappings_path.exists():
        mappings = json.loads(mappings_path.read_text(encoding="utf-8"))

    if dataset_path.exists():
        raw_df = pd.read_csv(dataset_path)
        df, _ = load_timetable_df(raw_df)
    else:
        df = pd.DataFrame(columns=TIMETABLE_REQUIRED_COLS)

    return df, index_items, mappings


def save_library_dataset(df: pd.DataFrame, library_dir: Path) -> None:
    library_dir.mkdir(parents=True, exist_ok=True)
    clean_df, _ = load_timetable_df(df)
    clean_df.to_csv(library_dir / "timetable_dataset.csv", index=False)


def save_class_mappings(mappings: dict[str, dict[str, str]], library_dir: Path) -> None:
    library_dir.mkdir(parents=True, exist_ok=True)
    (library_dir / "class_mappings.json").write_text(json.dumps(mappings, indent=2), encoding="utf-8")


def _process_source_files_into_library(
    source_pairs: list[tuple[str, Path]],
    library_dir: Path,
    rescan_changed_only: bool = True,
    extractor_fn=_extract_timetable_rows_local,
) -> tuple[pd.DataFrame, list[dict[str, object]], list[str]]:
    library_dir.mkdir(parents=True, exist_ok=True)
    sources_dir = library_dir / "sources"
    sources_dir.mkdir(parents=True, exist_ok=True)

    existing_df, existing_index, mappings = load_saved_library(library_dir)
    old_by_rel = {str(item["rel_path"]): item for item in existing_index}

    new_index: list[dict[str, object]] = []
    all_row_frames: list[pd.DataFrame] = []
    warnings: list[str] = []

    for rel_path, src_path in sorted(source_pairs, key=lambda x: x[0]):
        rel_norm = Path(rel_path).as_posix()
        dest_path = sources_dir / rel_norm
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        if src_path.resolve() != dest_path.resolve():
            shutil.copy2(src_path, dest_path)

        fhash = _file_sha256(dest_path)
        prev = old_by_rel.get(rel_norm)
        file_mapping = mappings.get(rel_norm, {})

        if rescan_changed_only and prev and prev.get("file_hash") == fhash:
            cached_rows = existing_df[existing_df["source_file"] == rel_norm].copy()
            cached_rows = _apply_saved_mapping(cached_rows, file_mapping)
            if not cached_rows.empty:
                all_row_frames.append(cached_rows)
            entry = dict(prev)
            entry["cached"] = True
            new_index.append(entry)
            continue

        is_new = prev is None
        sections_count = 0
        cells_count = 0
        if dest_path.suffix.lower() in {".csv", ".xlsx"}:
            try:
                norm_csv, csv_warns, relevant_sheets = parse_timetable_file(dest_path, source_file=rel_norm)
                norm_csv = _apply_saved_mapping(norm_csv, file_mapping)
                all_row_frames.append(norm_csv)
                warnings.extend(csv_warns)
                cells_count = len(norm_csv)
                sections_count = int(norm_csv["class"].nunique()) if not norm_csv.empty else 0
                needs_rev = not bool(norm_csv["reviewed"].all()) if not norm_csv.empty else True
                status = "needs_review" if needs_rev else "processed"
                sheet_note = f" Worksheet: {norm_csv['source_sheet'].iloc[0]}." if not norm_csv.empty and str(norm_csv['source_sheet'].iloc[0]).strip() else ""
                note = f"Imported {cells_count} cell(s) across {sections_count} section(s).{sheet_note}"
            except Exception as exc:
                status = "failed"
                note = f"{PARSE_FAILED_MSG} ({exc})"
                warnings.append(f"{rel_norm}: {note}")
        else:
            extracted_rows, ocr_warns = extractor_fn(dest_path, rel_norm, Path(rel_norm).stem)
            warnings.extend(ocr_warns)
            if not extracted_rows:
                status = "failed"
                note = PARSE_FAILED_MSG
                warnings.append(f"{rel_norm}: {note}")
            else:
                df_ext = pd.DataFrame(extracted_rows, columns=TIMETABLE_REQUIRED_COLS)
                df_ext = _apply_saved_mapping(df_ext, file_mapping)
                all_row_frames.append(df_ext)
                cells_count = len(df_ext)
                sections_count = int(df_ext["class"].nunique())
                uncertain_count = int((~df_ext["reviewed"].astype(bool)).sum())
                if uncertain_count > 0:
                    status = "needs_review"
                    note = f"{sections_count} section(s), {cells_count} cell(s); {uncertain_count} uncertain."
                else:
                    status = "processed"
                    note = f"{sections_count} section(s), {cells_count} cell(s)."

        new_index.append(
            {
                "rel_path": rel_norm,
                "filename": dest_path.name,
                "file_hash": fhash,
                "mtime": dest_path.stat().st_mtime,
                "status": status,
                "sections_count": sections_count,
                "cells_count": cells_count,
                "is_new": is_new,
                "cached": False,
                "note": note,
            }
        )

    combined_df = (
        pd.concat(all_row_frames, ignore_index=True) if all_row_frames else pd.DataFrame(columns=TIMETABLE_REQUIRED_COLS)
    )
    save_library_dataset(combined_df, library_dir)
    (library_dir / "library_index.json").write_text(json.dumps(new_index, indent=2), encoding="utf-8")
    return combined_df, new_index, warnings


def scan_timetable_folder(
    folder_path: Path,
    library_dir: Path,
    rescan_changed_only: bool = True,
    extractor_fn=_extract_timetable_rows_local,
) -> tuple[pd.DataFrame, list[dict[str, object]], list[str]]:
    if not folder_path.exists() or not folder_path.is_dir():
        raise RosterError(f"Timetable folder not found: {folder_path}")

    pairs: list[tuple[str, Path]] = []
    for p in sorted(folder_path.rglob("*")):
        if p.is_file() and p.suffix.lower() in SUPPORTED_TIMETABLE_EXTS and not p.name.startswith("."):
            rel = p.relative_to(folder_path).as_posix()
            pairs.append((rel, p))

    if not pairs:
        raise RosterError(f"No supported timetable files found in {folder_path}.")
    return _process_source_files_into_library(
        pairs, library_dir, rescan_changed_only=rescan_changed_only, extractor_fn=extractor_fn
    )


def import_timetable_zip(
    zip_path: Path,
    library_dir: Path,
    rescan_changed_only: bool = True,
    extractor_fn=_extract_timetable_rows_local,
) -> tuple[pd.DataFrame, list[dict[str, object]], list[str]]:
    pairs: list[tuple[str, Path]] = []
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_root = Path(tmp_dir)
        with zipfile.ZipFile(zip_path, "r") as zf:
            for member in zf.infolist():
                if member.is_dir() or member.filename.startswith("__MACOSX"):
                    continue
                rel_parts = [part for part in Path(member.filename).parts if part not in {"", ".", ".."}]
                if not rel_parts:
                    continue
                rel = Path(*rel_parts).as_posix()
                target = tmp_root / rel
                if target.suffix.lower() not in SUPPORTED_TIMETABLE_EXTS:
                    continue
                target.parent.mkdir(parents=True, exist_ok=True)
                with zf.open(member) as src, open(target, "wb") as dst:
                    dst.write(src.read())
                pairs.append((rel, target))

        if not pairs:
            raise RosterError("No supported timetable files found inside ZIP archive.")
        return _process_source_files_into_library(
            pairs, library_dir, rescan_changed_only=rescan_changed_only, extractor_fn=extractor_fn
        )


def rescan_library_sources(
    library_dir: Path,
    rescan_changed_only: bool = True,
    extractor_fn=_extract_timetable_rows_local,
) -> tuple[pd.DataFrame, list[dict[str, object]], list[str]]:
    sources_dir = library_dir / "sources"
    if not sources_dir.exists():
        raise RosterError("No saved timetable library sources found yet.")
    return scan_timetable_folder(
        sources_dir, library_dir, rescan_changed_only=rescan_changed_only, extractor_fn=extractor_fn
    )


def remove_library_files(library_dir: Path, rel_paths: Iterable[str]) -> tuple[pd.DataFrame, list[dict[str, object]]]:
    """Remove selected files ONLY from the app-managed library_dir (never original user folders)."""
    targets = {Path(p).as_posix() for p in rel_paths}
    if not targets:
        df, idx, _ = load_saved_library(library_dir)
        return df, idx

    df, idx, mappings = load_saved_library(library_dir)
    sources_dir = (library_dir / "sources").resolve()

    for rel in targets:
        candidate = (sources_dir / rel).resolve()
        if sources_dir in candidate.parents and candidate.exists():
            candidate.unlink()
        mappings.pop(rel, None)

    new_idx = [item for item in idx if str(item.get("rel_path")) not in targets]
    if not df.empty:
        new_df = df[~df["source_file"].isin(targets)].reset_index(drop=True)
    else:
        new_df = df

    save_library_dataset(new_df, library_dir)
    save_class_mappings(mappings, library_dir)
    library_dir.mkdir(parents=True, exist_ok=True)
    (library_dir / "library_index.json").write_text(json.dumps(new_idx, indent=2), encoding="utf-8")
    return new_df, new_idx


def clear_library(library_dir: Path) -> tuple[pd.DataFrame, list[dict[str, object]]]:
    """Clear the entire app-managed library directory safely."""
    if library_dir.exists():
        shutil.rmtree(library_dir)
    return pd.DataFrame(columns=TIMETABLE_REQUIRED_COLS), []


def verify_visits_against_timetable(
    visits: list[Visit],
    timetable_df: pd.DataFrame,
    campaign_dates: Iterable[str] = CAMPAIGN_DATE_STRS,
) -> dict[str, object]:
    """Second validation of every scheduled visit against its reviewed source timetable cell."""
    allowed_dates = set(campaign_dates)
    verified: list[dict[str, object]] = []
    rejected: list[dict[str, object]] = []

    for v in visits:
        base_entry = {
            "class": v.class_name,
            "day": v.day,
            "weekday": weekday_for_date(v.day) if v.day in allowed_dates else "INVALID",
            "start": v.start,
            "end": v.end,
            "room": v.room,
            "source_file": v.source_file,
        }
        if v.day not in allowed_dates:
            rejected.append({**base_entry, "reason": f"Date {v.day} is not in selected campaign dates."})
            continue
        if (v.start, v.end) not in set(CAMPAIGN_SLOTS):
            rejected.append({**base_entry, "reason": f"Slot {v.start}-{v.end} is outside 10:00-17:00."})
            continue
        if not v.reviewed or v.status.upper() not in FREE_STATUSES:
            rejected.append({**base_entry, "reason": f"Visit status '{v.status}' / reviewed={v.reviewed} is not confirmed FREE."})
            continue

        wd = weekday_for_date(v.day)
        v_s = to_minutes(v.start)
        v_e = to_minutes(v.end)
        matched_row = None
        for _, r in timetable_df.iterrows():
            if str(r.get("class", "")).strip() != v.class_name:
                continue
            if normalize_weekday(r.get("weekday")) != wd:
                continue
            if not _parse_bool(r.get("reviewed", False)):
                continue
            r_status = str(r.get("status", "")).strip().upper()
            if r_status not in FREE_STATUSES:
                continue
            r_s_str = _parse_single_time(str(r.get("start", "")))
            r_e_str = _parse_single_time(str(r.get("end", "")))
            if not r_s_str or not r_e_str:
                continue
            if to_minutes(r_s_str) <= v_s and v_e <= to_minutes(r_e_str):
                matched_row = r
                break

        if matched_row is None:
            rejected.append({**base_entry, "reason": "No matching reviewed FREE source cell found."})
            continue

        src_room = "" if _is_blank_or_none(matched_row.get("room")) else str(matched_row.get("room")).strip()
        if src_room and v.room and src_room.lower() != v.room.lower():
            rejected.append({**base_entry, "reason": f"Room mismatch: visit='{v.room}' vs source='{src_room}'."})
            continue

        src_file = "" if _is_blank_or_none(matched_row.get("source_file")) else str(matched_row.get("source_file")).strip()
        verified.append({**base_entry, "source_file": src_file or v.source_file, "status": "VERIFIED"})

    return {
        "verified": verified,
        "rejected": rejected,
        "all_verified": len(rejected) == 0 and len(verified) == len(visits),
    }


def _volunteer_is_eligible(
    vol: Volunteer,
    visit: Visit,
    config: SchedulerConfig,
    blocked_slots: dict[str, set[tuple[str, str, str]]],
) -> bool:
    slot = (visit.day, visit.start, visit.end)
    if slot not in vol.available_slots:
        return False
    if slot in blocked_slots.get(vol.vid, set()):
        return False
    if config.avoid_own_section and vol.section:
        if vol.section.strip().lower() == visit.class_name.strip().lower():
            return False
        if normalize_name(vol.section) in normalize_name(visit.class_name).split("|")[-1]:
            if len(normalize_name(vol.section)) >= 2 and normalize_name(visit.class_name).endswith(
                normalize_name(vol.section)
            ):
                return False
    return True


def _has_conflict(
    assigned_visits: list[Visit],
    candidate_visit: Visit,
    buffer_minutes: int,
) -> bool:
    c_arrive = to_minutes(compute_arrive_by(candidate_visit.start, buffer_minutes))
    c_end = to_minutes(candidate_visit.end)
    for v in assigned_visits:
        if v.day != candidate_visit.day:
            continue
        v_arrive = to_minutes(compute_arrive_by(v.start, buffer_minutes))
        v_end = to_minutes(v.end)
        if intervals_overlap(v_arrive, v_end, c_arrive, c_end):
            return True
    return False


def validate_roster(
    visits: list[Visit],
    assignments: dict[str, list[Volunteer]],
    volunteers: list[Volunteer],
    config: SchedulerConfig,
    blocked_slots: Optional[dict[str, set[tuple[str, str, str]]]] = None,
    priority_conflicts: Optional[dict[str, set[str]]] = None,
) -> list[str]:
    errors: list[str] = []
    blocked = blocked_slots or {}
    allowed_availability_conflicts = priority_conflicts or {}
    vol_map = {v.vid: v for v in volunteers}
    per_vol_visits: dict[str, list[Visit]] = {v.vid: [] for v in volunteers}
    seen_classes: set[str] = set()
    campaign_slots_set = set(CAMPAIGN_SLOTS)
    allowed_dates = set(config.campaign_dates)

    for visit in visits:
        if not visit.reviewed:
            errors.append(f"Visit {visit.class_name} ({visit.day} {visit.start}) is not reviewed/confirmed.")
        if visit.status.upper() == "UNKNOWN" or visit.status.upper() not in FREE_STATUSES:
            errors.append(f"Visit {visit.class_name} ({visit.day} {visit.start}) has invalid status '{visit.status}'.")
        if visit.day not in allowed_dates:
            errors.append(f"Visit {visit.class_name} has invalid campaign date '{visit.day}'.")
        if (visit.start, visit.end) not in campaign_slots_set:
            errors.append(
                f"Visit {visit.class_name} ({visit.day} {visit.start}-{visit.end}) is outside campaign hours 10:00-17:00."
            )
        if config.one_visit_per_class:
            cls_key = normalize_name(visit.class_name)
            if cls_key in seen_classes:
                errors.append(f"Class '{visit.class_name}' scheduled more than once with one-visit-per-class enabled.")
            seen_classes.add(cls_key)

        crew = assignments.get(visit.visit_id, [])
        seen_vids: set[str] = set()
        for vol in crew:
            if vol.vid in seen_vids:
                errors.append(f"Volunteer '{vol.name}' assigned twice to {visit.class_name} ({visit.day} {visit.start}).")
                continue
            seen_vids.add(vol.vid)
            if vol.vid not in vol_map:
                errors.append(f"Unknown volunteer '{vol.name}' in roster.")
                continue
            if not _volunteer_is_eligible(vol, visit, config, blocked) and vol.vid not in allowed_availability_conflicts.get(visit.visit_id, set()):
                errors.append(
                    f"Volunteer '{vol.name}' is not eligible/available for {visit.class_name} ({visit.day} {visit.start}-{visit.end})."
                )
            if _has_conflict(per_vol_visits[vol.vid], visit, config.arrival_buffer_minutes):
                errors.append(
                    f"Double-booking / arrival-buffer overlap for '{vol.name}' on {visit.day} at {visit.start}-{visit.end}."
                )
            per_vol_visits[vol.vid].append(visit)

    if config.max_duties > 0:
        for vid, v_list in per_vol_visits.items():
            if len(v_list) > config.max_duties:
                errors.append(
                    f"Volunteer '{vol_map[vid].name}' exceeds max_duties ({len(v_list)} > {config.max_duties})."
                )
    return errors


def schedule_visits(
    visits: list[Visit],
    volunteers: list[Volunteer],
    config: Optional[SchedulerConfig] = None,
    blocked_slots: Optional[dict[str, set[tuple[str, str, str]]]] = None,
    extra_warnings: Optional[list[str]] = None,
) -> ScheduleResult:
    cfg = config or SchedulerConfig()
    blocked = blocked_slots or {}
    warnings = list(extra_warnings or [])
    rng = random.Random(cfg.seed)

    if not visits:
        raise RosterError("No valid reviewed visits to schedule.")
    unreviewed = [v for v in visits if not v.reviewed]
    if unreviewed:
        raise RosterError(
            f"{len(unreviewed)} visit(s) are unreviewed. Confirm all timetable/visit rows before scheduling."
        )
    unknown_visits = [v for v in visits if v.status.upper() == "UNKNOWN" or v.status.upper() not in FREE_STATUSES]
    if unknown_visits:
        raise RosterError(
            f"{len(unknown_visits)} visit(s) have UNKNOWN or non-FREE status. Only reviewed FREE periods can be scheduled."
        )

    assignments: dict[str, list[Volunteer]] = {v.visit_id: [] for v in visits}
    priority_conflicts: dict[str, set[str]] = {v.visit_id: set() for v in visits}
    vol_visits: dict[str, list[Visit]] = {vol.vid: [] for vol in volunteers}
    vol_days: dict[str, set[str]] = {vol.vid: set() for vol in volunteers}
    tie_breakers: dict[str, float] = {vol.vid: rng.random() for vol in volunteers}

    def eligible_pool(visit: Visit) -> list[Volunteer]:
        pool: list[Volunteer] = []
        already_in = {v.vid for v in assignments[visit.visit_id]}
        for vol in volunteers:
            if vol.vid in already_in:
                continue
            if cfg.max_duties > 0 and len(vol_visits[vol.vid]) >= cfg.max_duties:
                continue
            if not _volunteer_is_eligible(vol, visit, cfg, blocked):
                continue
            if _has_conflict(vol_visits[vol.vid], visit, cfg.arrival_buffer_minutes):
                continue
            pool.append(vol)
        return pool

    ordered_visits = sorted(
        visits,
        key=lambda v: (len(eligible_pool(v)), v.day, to_minutes(v.start), v.class_name),
    )

    for visit in ordered_visits:
        while len(assignments[visit.visit_id]) < visit.needed:
            pool = eligible_pool(visit)
            if not pool:
                break
            pool.sort(
                key=lambda vol: (
                    0 if (vol.is_core and visit.day not in vol_days[vol.vid]) else 1,
                    0 if vol.is_core else 1,
                    vol.priority,
                    len(vol_visits[vol.vid]),
                    tie_breakers[vol.vid],
                )
            )
            chosen = pool[0]
            assignments[visit.visit_id].append(chosen)
            vol_visits[chosen.vid].append(visit)
            vol_days[chosen.vid].add(visit.day)

    for short_visit in ordered_visits:
        while len(assignments[short_visit.visit_id]) < short_visit.needed:
            improved = False
            for vol in volunteers:
                if vol in assignments[short_visit.visit_id]:
                    continue
                if not _volunteer_is_eligible(vol, short_visit, cfg, blocked):
                    continue
                conflicting = [
                    av
                    for av in vol_visits[vol.vid]
                    if av.day == short_visit.day
                    and intervals_overlap(
                        to_minutes(compute_arrive_by(av.start, cfg.arrival_buffer_minutes)),
                        to_minutes(av.end),
                        to_minutes(compute_arrive_by(short_visit.start, cfg.arrival_buffer_minutes)),
                        to_minutes(short_visit.end),
                    )
                ]
                if len(conflicting) == 1 and (cfg.max_duties == 0 or len(vol_visits[vol.vid]) <= cfg.max_duties):
                    donor_visit = conflicting[0]
                    replacements = eligible_pool(donor_visit)
                    if replacements:
                        replacements.sort(
                            key=lambda r: (0 if r.is_core else 1, r.priority, len(vol_visits[r.vid]), tie_breakers[r.vid])
                        )
                        rep = replacements[0]
                        assignments[donor_visit.visit_id].remove(vol)
                        vol_visits[vol.vid].remove(donor_visit)
                        assignments[donor_visit.visit_id].append(rep)
                        vol_visits[rep.vid].append(donor_visit)
                        vol_days[rep.vid].add(donor_visit.day)

                        assignments[short_visit.visit_id].append(vol)
                        vol_visits[vol.vid].append(short_visit)
                        vol_days[vol.vid] = {x.day for x in vol_visits[vol.vid]}
                        improved = True
                        break
            if not improved:
                break

    # A short visit may be filled by a named priority member even when their form
    # says they are unavailable. Availability is never altered; the assignment is
    # explicitly recorded as a conflict for the organiser to decide on.
    for short_visit in ordered_visits:
        while len(assignments[short_visit.visit_id]) < short_visit.needed:
            candidates = []
            for vol in volunteers:
                if vol in assignments[short_visit.visit_id] or vol.priority >= 999:
                    continue
                if cfg.max_duties > 0 and len(vol_visits[vol.vid]) >= cfg.max_duties:
                    continue
                slot = (short_visit.day, short_visit.start, short_visit.end)
                if slot in blocked.get(vol.vid, set()):
                    continue
                if _has_conflict(vol_visits[vol.vid], short_visit, cfg.arrival_buffer_minutes):
                    continue
                # This fallback is intentionally only for an availability conflict;
                # do not bypass own-section safeguards for a normal eligible member.
                if slot in vol.available_slots or _volunteer_is_eligible(vol, short_visit, cfg, blocked):
                    continue
                candidates.append(vol)
            if not candidates:
                break
            candidates.sort(key=lambda vol: (vol.priority, len(vol_visits[vol.vid]), tie_breakers[vol.vid]))
            chosen = candidates[0]
            assignments[short_visit.visit_id].append(chosen)
            priority_conflicts[short_visit.visit_id].add(chosen.vid)
            vol_visits[chosen.vid].append(short_visit)
            vol_days[chosen.vid].add(short_visit.day)
            warnings.append(
                f"Priority member '{chosen.name}' added to short visit {short_visit.class_name} despite an availability conflict."
            )

    shortfalls: list[str] = []
    for v in sorted(visits, key=lambda x: (x.day, x.start, x.class_name)):
        assigned_count = len(assignments[v.visit_id])
        if assigned_count < v.needed:
            shortfalls.append(
                f"{v.class_name} on {v.day} {v.start}-{v.end} ({v.room or 'TBD'}): "
                f"assigned {assigned_count}/{v.needed}"
            )

    core_report: list[str] = []
    for vol in sorted([x for x in volunteers if x.is_core], key=lambda x: (x.priority, x.name)):
        assigned_days = sorted({v.day for v in vol_visits[vol.vid]})
        missing_days = [d for d in cfg.campaign_dates if d not in assigned_days]
        if missing_days:
            core_report.append(
                f"Core member {vol.name} (P{vol.priority}): {len(vol_visits[vol.vid])} visit(s); "
                f"not scheduled on {', '.join(missing_days)}."
            )
        else:
            core_report.append(
                f"Core member {vol.name} (P{vol.priority}): {len(vol_visits[vol.vid])} visit(s), covered all selected days."
            )

    validation_errors = validate_roster(visits, assignments, volunteers, cfg, blocked, priority_conflicts)
    return ScheduleResult(
        visits=visits,
        assignments=assignments,
        volunteers=volunteers,
        warnings=warnings,
        shortfalls=shortfalls,
        core_report=core_report,
        validation_errors=validation_errors,
        config=cfg,
        priority_conflicts={
            visit_id: [vol_map.name for vol_map in assignments[visit_id] if vol_map.vid in conflict_ids]
            for visit_id, conflict_ids in priority_conflicts.items()
            if conflict_ids
        },
    )


def split_class_label(class_name: str) -> tuple[str, str, str]:
    s = class_name.strip()
    if "|" in s:
        parts = [p.strip() for p in s.split("|")]
        return (
            parts[0] if len(parts) > 0 else s,
            parts[1] if len(parts) > 1 else "",
            parts[2] if len(parts) > 2 else "",
        )
    m = re.match(r"^([A-Za-z]+)[\s\-_]*(\d+)[\s\-_]*([A-Za-z0-9]*)$", s)
    if m:
        return m.group(1), m.group(2), m.group(3)
    return s, "", ""


def _safe_sheet_name(name: str, used: set[str]) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", "_", name).strip() or "Sheet"
    base = cleaned[:31]
    candidate = base
    idx = 2
    while candidate in used:
        suffix = f"_{idx}"
        candidate = f"{base[:31 - len(suffix)]}{suffix}"
        idx += 1
    used.add(candidate)
    return candidate


def _style_sheet(ws: openpyxl.worksheet.worksheet.Worksheet, freeze: str = "A2") -> None:
    ws.freeze_panes = freeze
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = str(cell.value or "")
            max_len = max(max_len, min(len(val), 48))
        ws.column_dimensions[col_letter].width = max(12, max_len + 4)


def export_roster_excel(result: ScheduleResult, output_path: Path) -> Path:
    if not result.is_valid:
        raise RosterError("Cannot export invalid roster:\n" + "\n".join(result.validation_errors))

    wb = openpyxl.Workbook()
    used_names: set[str] = set()

    ws_sum = wb.active
    ws_sum.title = _safe_sheet_name("Summary", used_names)
    ws_sum.append(["Metric", "Value"])
    total_visits = len(result.visits)
    full_visits = sum(1 for v in result.visits if len(result.assignments.get(v.visit_id, [])) >= v.needed)
    ws_sum.append(["Campaign Dates", ", ".join(result.config.campaign_dates)])
    ws_sum.append(["Total Visits", total_visits])
    ws_sum.append(["Fully Staffed Visits", f"{full_visits}/{total_visits}"])
    ws_sum.append(["Arrival Buffer (min)", result.config.arrival_buffer_minutes])
    ws_sum.append(["Crew Size Default", result.config.crew_size])
    ws_sum.append(["Max Duties Per Person", result.config.max_duties or "Unlimited"])
    ws_sum.append(["Avoid Own Section", str(result.config.avoid_own_section)])
    ws_sum.append(["One Visit Per Class", str(result.config.one_visit_per_class)])
    ws_sum.append(["Deterministic Seed", result.config.seed])
    ws_sum.append(["Validation Status", "VALID" if result.is_valid else "INVALID"])
    for item in result.core_report:
        ws_sum.append(["Core PR Deployment", item])
    for item in result.shortfalls:
        ws_sum.append(["Shortfall", item])
    for item in result.warnings:
        ws_sum.append(["Warning", item])
    _style_sheet(ws_sum)

    ws_roster = wb.create_sheet(_safe_sheet_name("Roster", used_names))
    ws_roster.append(["DAY", "TIME-1", "BRANCH", "YEAR", "SECTION", "ROOM NO", "NAME"])
    sorted_visits = sorted(result.visits, key=lambda v: (v.day, to_minutes(v.start), v.class_name))
    for v in sorted_visits:
        branch, year, sec = split_class_label(v.class_name)
        crew = result.assignments.get(v.visit_id, [])
        # One output row per real assignment. A short/unassigned visit remains
        # visible with a blank NAME; no crew member is ever fabricated.
        for vol in crew or [None]:
            ws_roster.append(
                [
                    weekday_for_date(v.day)[:3].upper(),
                    format_time_12h(v.start),
                    branch,
                    year,
                    sec,
                    v.room,
                    vol.name if vol else "",
                ]
            )
    _style_sheet(ws_roster)
    wb.active = wb.sheetnames.index(ws_roster.title)

    ws_master = wb.create_sheet(_safe_sheet_name("Master Schedule", used_names))
    ws_master.append(
        [
            "Date",
            "Day",
            "Arrive By",
            "Actual Start",
            "Actual End",
            "Class",
            "Room/Building",
            "Volunteer",
            "Email",
            "Section",
            "Year",
            "Priority",
            "Core PR",
            "Availability Override",
        ]
    )
    per_volunteer_rows: dict[str, list[list[object]]] = {}
    for v in sorted_visits:
        arrive_12 = format_time_12h(compute_arrive_by(v.start, result.config.arrival_buffer_minutes))
        weekday = weekday_for_date(v.day)
        for vol in result.assignments.get(v.visit_id, []):
            ws_master.append(
                [
                    v.day,
                    weekday,
                    arrive_12,
                    format_time_12h(v.start),
                    format_time_12h(v.end),
                    v.class_name,
                    v.room,
                    vol.name,
                    vol.email,
                    vol.section,
                    vol.year,
                    vol.priority if vol.priority < 999 else "",
                    "Yes" if vol.is_core else "No",
                    "Yes" if vol.override_all_slots else "No",
                ]
            )
            per_volunteer_rows.setdefault(vol.vid, []).append(
                [
                    v.day,
                    weekday,
                    arrive_12,
                    f"{format_time_12h(v.start)} - {format_time_12h(v.end)}",
                    v.class_name,
                    v.room,
                ]
            )
    _style_sheet(ws_master)

    for day_iso in result.config.campaign_dates:
        weekday_short = weekday_for_date(day_iso)[:3]
        ws_day = wb.create_sheet(_safe_sheet_name(f"{day_iso} ({weekday_short})", used_names))
        ws_day.append(["Arrive By", "Actual Slot", "Class", "Room/Building", "Assigned Volunteers", "Crew"])
        for v in [x for x in sorted_visits if x.day == day_iso]:
            arrive_12 = format_time_12h(compute_arrive_by(v.start, result.config.arrival_buffer_minutes))
            crew = result.assignments.get(v.visit_id, [])
            ws_day.append(
                [
                    arrive_12,
                    f"{format_time_12h(v.start)} - {format_time_12h(v.end)}",
                    v.class_name,
                    v.room,
                    ", ".join(vol.name for vol in crew),
                    f"{len(crew)}/{v.needed}",
                ]
            )
        _style_sheet(ws_day)

    vol_by_id = {v.vid: v for v in result.volunteers}
    for vid, v_rows in sorted(per_volunteer_rows.items(), key=lambda kv: vol_by_id[kv[0]].name.lower()):
        vol = vol_by_id[vid]
        ws_vol = wb.create_sheet(_safe_sheet_name(vol.name, used_names))
        ws_vol.append(["Date", "Day", "Arrive By", "Actual Visit Time", "Class", "Room/Building"])
        for r in v_rows:
            ws_vol.append(r)
        _style_sheet(ws_vol)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    return output_path


def _load_priority_json(path: Optional[Path]) -> list[PriorityMember]:
    if not path:
        return []
    data = json.loads(path.read_text(encoding="utf-8"))
    members: list[PriorityMember] = []
    for item in data:
        members.append(
            PriorityMember(
                name=str(item.get("name", "")),
                priority=int(item.get("priority", 1)),
                is_core=bool(item.get("is_core", True)),
                override_all_slots=bool(item.get("override_all_slots", False)),
                target_vid=item.get("target_vid"),
            )
        )
    return members


def main(argv: Optional[list[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="PR Publicity Roster Deterministic Scheduler")
    parser.add_argument("--availability", required=True, type=Path, help="Google Form availability CSV path")
    parser.add_argument("--timetable", required=True, type=Path, help="Reviewed timetable CSV path")
    parser.add_argument("--out", required=True, type=Path, help="Output Excel workbook path (.xlsx)")
    parser.add_argument("--seed", type=int, default=42, help="Deterministic random seed")
    parser.add_argument("--crew-size", type=int, default=3, choices=[3, 4], help="Default crew size (3 or 4)")
    parser.add_argument("--max-duties", type=int, default=0, help="Max duties per volunteer (0 = unlimited)")
    parser.add_argument("--buffer", type=int, default=10, help="Arrival buffer in minutes (default: 10)")
    parser.add_argument("--allow-own-section", action="store_true", help="Allow assigning volunteers to own section")
    parser.add_argument("--allow-repeat-class", action="store_true", help="Allow multiple visits to the same class")
    parser.add_argument("--priority", type=Path, default=None, help="Optional JSON file of priority/core members")

    args = parser.parse_args(argv)
    try:
        if not args.availability.exists():
            raise RosterError(f"Availability file not found: {args.availability}")
        if not args.timetable.exists():
            raise RosterError(f"Timetable file not found: {args.timetable}")

        cfg = SchedulerConfig(
            crew_size=args.crew_size,
            max_duties=args.max_duties,
            avoid_own_section=not args.allow_own_section,
            seed=args.seed,
            arrival_buffer_minutes=args.buffer,
            one_visit_per_class=not args.allow_repeat_class,
        )

        avail_df = pd.read_csv(args.availability)
        volunteers, avail_warnings = load_availability_df(
        avail_df, campaign_dates=cfg.campaign_dates
        )

        priority_members = _load_priority_json(args.priority)
        volunteers, prio_warnings = apply_priority_members(
            volunteers, priority_members, campaign_dates=cfg.campaign_dates
        )

        tt_df_raw = pd.read_csv(args.timetable)
        tt_df, tt_warnings = load_timetable_df(tt_df_raw)
        visit_df, derive_warnings = derive_visit_candidates(
            tt_df,
            default_needed=cfg.crew_size,
            one_visit_per_class=cfg.one_visit_per_class,
            campaign_dates=cfg.campaign_dates,
        )
        visits = visits_from_df(visit_df, default_needed=cfg.crew_size)
        if not visits:
            raise RosterError("No confirmed visit slots derived from timetable.")

        result = schedule_visits(
            visits=visits,
            volunteers=volunteers,
            config=cfg,
            extra_warnings=avail_warnings + prio_warnings + tt_warnings + derive_warnings,
        )
        if not result.is_valid:
            raise RosterError("Roster validation failed:\n" + "\n".join(result.validation_errors))

        out_path = export_roster_excel(result, args.out)
        full_count = sum(1 for v in result.visits if len(result.assignments[v.visit_id]) >= v.needed)
        print(
            f"Roster generated: {out_path} | Visits: {full_count}/{len(result.visits)} fully staffed | "
            f"Volunteers: {len(result.volunteers)} | Shortfalls: {len(result.shortfalls)} | "
            f"Warnings: {len(result.warnings)}"
        )
        return 0
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
