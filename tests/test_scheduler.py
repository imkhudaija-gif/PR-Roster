"""Focused tests for PR Publicity Roster scheduler, branchwise multi-section parser, library, and Excel export."""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import openpyxl
import pandas as pd
import pytest

from scheduler import (
    CAMPAIGN_DATE_STRS,
    DATE_TO_WEEKDAY,
    OCRBox,
    PARSE_FAILED_MSG,
    PriorityMember,
    RosterError,
    SchedulerConfig,
    Visit,
    Volunteer,
    apply_priority_members,
    clear_library,
    compute_arrive_by,
    derive_visit_candidates,
    detect_timetable_csv_format,
    export_roster_excel,
    extract_occupancy_notes,
    filter_valid_candidate_rows,
    format_time_12h,
    load_availability_df,
    load_campaign_visits_csv,
    load_saved_library,
    load_timetable_df,
    parse_timetable_file,
    parse_availability_cell,
    parse_branchwise_2d_table,
    parse_header_metadata,
    reconstruct_grid_from_boxes,
    remove_library_files,
    scan_timetable_folder,
    schedule_visits,
    split_class_label,
    validate_roster,
    verify_visits_against_timetable,
    visits_from_df,
    weekday_for_date,
)


def test_campaign_dates_and_weekdays():
    assert CAMPAIGN_DATE_STRS == ("2026-10-05", "2026-10-06", "2026-10-07")
    assert weekday_for_date("2026-10-05") == "Monday"
    assert weekday_for_date("2026-10-06") == "Tuesday"
    assert weekday_for_date("2026-10-07") == "Wednesday"
    assert DATE_TO_WEEKDAY["2026-10-05"] == "Monday"


def test_single_section_and_selected_date_filtering():
    tt_raw = pd.DataFrame(
        [
            {"branch": "BTech CSE", "year": "1st Year", "section": "A1", "weekday": "Monday", "start": "10:00", "end": "11:00", "status": "FREE", "room": "DT-101", "source_file": "a.csv", "reviewed": True},
            {"branch": "BTech CSE", "year": "1st Year", "section": "A1", "weekday": "Tuesday", "start": "11:00", "end": "12:00", "status": "FREE", "room": "DT-102", "source_file": "b.csv", "reviewed": True},
        ]
    )
    norm_tt, _ = load_timetable_df(tt_raw)
    assert norm_tt.iloc[0]["class"] == "BTech CSE | 1st Year | A1"

    mon_only, _ = derive_visit_candidates(norm_tt, campaign_dates=["2026-10-05"], one_visit_per_class=False)
    assert len(mon_only) == 1
    assert mon_only.iloc[0]["weekday"] == "Monday"

    tue_only, _ = derive_visit_candidates(norm_tt, campaign_dates=["2026-10-06"], one_visit_per_class=False)
    assert len(tue_only) == 1
    assert tue_only.iloc[0]["weekday"] == "Tuesday"


def test_branchwise_multisection_table_rooms_recess_blank_and_multipage():
    branch, year = parse_header_metadata("B.Tech CSE - 1st Year Branchwise Time Table", "CSE/sem1.pdf")
    assert branch == "BTech CSE"
    assert year == "1st Year"

    page1_table = [
        ["Day", "Section", "Class Room", "10:00-11:00", "11:00-12:00", "12:00-13:00"],
        ["Monday", "A1", "DT-301", "Maths", "", "RECESS"],
        ["", "A2", "DT-203", "Physics B1 lab", "Chemistry", "RECESS"],
        ["", "SAP-1", "DT-109", "DSA", "FREE", "RECESS"],
    ]
    p1_rows, carry_cols, carry_wd = parse_branchwise_2d_table(
        page1_table, source_file="CSE/sem1.pdf", page=1, branch=branch, year=year
    )
    assert len(p1_rows) == 9  # 3 sections x 3 slots
    by_key = {(r["section"], r["start"]): r for r in p1_rows}

    assert by_key[("A1", "10:00")]["class"] == "BTech CSE | 1st Year | A1"
    assert by_key[("A1", "10:00")]["status"] == "CLASS"
    assert by_key[("A1", "10:00")]["room"] == "DT-301"

    # Confident blank cell in structured grid -> FREE
    assert by_key[("A1", "11:00")]["status"] == "FREE"
    assert by_key[("A1", "11:00")]["reviewed"] is True

    # Cell-level room override ("B1 lab") vs section default ("DT-203")
    assert by_key[("A2", "10:00")]["room"] == "B1 lab"
    assert by_key[("A2", "11:00")]["room"] == "DT-203"

    # SAP section & RECESS
    assert by_key[("SAP-1", "10:00")]["class"] == "BTech CSE | 1st Year | SAP-1"
    assert by_key[("SAP-1", "12:00")]["status"] == "RECESS"

    # Page 2 continuation: omits period header row and continues Monday then starts Tuesday
    page2_table = [
        ["", "A3", "DT-305", "English", "", "RECESS"],
        ["Tuesday", "A1", "DT-301", "", "OS", "RECESS"],
    ]
    p2_rows, _, _ = parse_branchwise_2d_table(
        page2_table,
        source_file="CSE/sem1.pdf",
        page=2,
        branch=branch,
        year=year,
        carry_period_cols=carry_cols,
        carry_weekday=carry_wd,
    )
    assert len(p2_rows) == 6
    assert p2_rows[0]["weekday"] == "Monday"
    assert p2_rows[0]["section"] == "A3"
    assert p2_rows[0]["page"] == 2
    assert p2_rows[3]["weekday"] == "Tuesday"
    assert p2_rows[3]["status"] == "FREE"

    # Outside-grid occupancy notes stay separate and are not assigned to every section
    notes = extract_occupancy_notes(
        ["Note: Biomedical building rooms occupied on Tuesday 2-4 PM for seminar"], "CSE/sem1.pdf", 1
    )
    assert len(notes) == 1
    assert "room/occupancy note" in notes[0]

    # Split class label handles "BTech CSE | 1st Year | A1"
    assert split_class_label("BTech CSE | 1st Year | A1") == ("BTech CSE", "1st Year", "A1")


def test_unknown_unreviewed_and_placeholder_rows_never_create_candidates():
    tt_raw = pd.DataFrame(
        [
            {"class": "BTech CSE | 1st Year | A1", "weekday": "Monday", "start": "10:00", "end": "11:00", "status": "UNKNOWN", "room": "DT-101", "source_file": "a.csv", "reviewed": True},
            {"class": "BTech CSE | 1st Year | A2", "weekday": "Monday", "start": "11:00", "end": "12:00", "status": "FREE", "room": "DT-102", "source_file": "a.csv", "reviewed": False},
            {"class": "BTech CSE | 1st Year | A3", "weekday": "Monday", "start": "12:00", "end": "13:00", "status": "CLASS", "room": "DT-103", "source_file": "a.csv", "reviewed": True},
            {"class": None, "weekday": "Monday", "start": "13:00", "end": "14:00", "status": "FREE", "room": None, "source_file": None, "reviewed": True},
            {"class": "BTech CSE | 1st Year | A4", "weekday": "Monday", "start": "09:00", "end": "10:00", "status": "FREE", "room": "DT-104", "source_file": "a.csv", "reviewed": True},
            {"class": "BTech CSE | 1st Year | A5", "weekday": "Monday", "start": "14:00", "end": "15:00", "status": "RECESS", "room": "DT-105", "source_file": "a.csv", "reviewed": True},
        ]
    )
    norm_tt, _ = load_timetable_df(tt_raw)
    cands, _ = derive_visit_candidates(norm_tt, campaign_dates=["2026-10-05"])
    assert cands.empty  # RECESS is never a campaign visit candidate

    with_placeholder = pd.concat(
        [cands, pd.DataFrame([{"class": None, "day": None, "start": None, "end": None, "room": None}])],
        ignore_index=True,
    )
    assert len(filter_valid_candidate_rows(with_placeholder)) == 0


def test_confirmed_multihour_free_splits_into_one_hour_slots():
    tt_raw = pd.DataFrame(
        [
            {"branch": "BTech CSE", "year": "1st Year", "section": "A1", "weekday": "Monday", "start": "10:00", "end": "12:00", "status": "FREE", "room": "DT-301", "source_file": "a.csv", "reviewed": True},
        ]
    )
    norm_tt, _ = load_timetable_df(tt_raw)
    cands, _ = derive_visit_candidates(norm_tt, campaign_dates=["2026-10-05"], one_visit_per_class=False)
    assert len(cands) == 2
    assert list(cands["start"]) == ["10:00", "11:00"]
    assert list(cands["end"]) == ["11:00", "12:00"]


def test_uncertain_ocr_blank_cells_marked_unknown_and_unreviewed():
    # Box-based OCR without explicit table grid lines must NOT infer blank cells as FREE
    boxes = [
        OCRBox(120, 10, 220, 30, "10:00-11:00", 0.95),
        OCRBox(260, 10, 360, 30, "11:00-12:00", 0.95),
        OCRBox(10, 60, 80, 80, "Monday", 0.95),
        OCRBox(125, 60, 215, 80, "Math DT-301", 0.92),
        # 11:00-12:00 missing text in box OCR -> must be UNKNOWN + reviewed=False
    ]
    rows = reconstruct_grid_from_boxes(boxes, "scan.png", page=1, branch="BTech CSE", year="1st Year", default_section="A1")
    by_start = {r["start"]: r for r in rows}
    assert by_start["10:00"]["status"] == "CLASS"
    assert by_start["11:00"]["status"] == "UNKNOWN"
    assert by_start["11:00"]["reviewed"] is False


def test_timetable_library_persistence_hash_caching_and_failed_file(tmp_path: Path):
    folder = tmp_path / "timetables"
    sub = folder / "CS"
    sub.mkdir(parents=True)
    (sub / "CS-2A.png").write_bytes(b"fake-image-bytes-v1")
    (sub / "unreadable.png").write_bytes(b"bad-image")

    lib_dir = tmp_path / ".timetable_library"
    calls: list[str] = []

    def fake_extractor(p: Path, rel_norm: str, default_class: str):
        calls.append(p.name)
        if p.name == "unreadable.png":
            return [], []
        return [
            {
                "branch": "BTech CSE",
                "year": "2nd Year",
                "section": "A1",
                "class": "BTech CSE | 2nd Year | A1",
                "weekday": "Monday",
                "start": "11:00",
                "end": "12:00",
                "status": "FREE",
                "course_text": "FREE DT-301",
                "room": "DT-301",
                "source_file": rel_norm,
                "page": 1,
                "confidence": 0.92,
                "reviewed": True,
            }
        ], []

    df1, idx1, _ = scan_timetable_folder(folder, lib_dir, rescan_changed_only=True, extractor_fn=fake_extractor)
    assert len(calls) == 2
    assert len(df1) == 1  # No generic UNKNOWN placeholder row for failed file
    by_rel = {item["rel_path"]: item for item in idx1}
    assert by_rel["CS/CS-2A.png"]["sections_count"] == 1
    assert by_rel["CS/CS-2A.png"]["cells_count"] == 1
    assert by_rel["CS/unreadable.png"]["status"] == "failed"
    assert by_rel["CS/unreadable.png"]["note"] == PARSE_FAILED_MSG

    df2, idx2, _ = scan_timetable_folder(folder, lib_dir, rescan_changed_only=True, extractor_fn=fake_extractor)
    assert len(calls) == 2
    assert {item["rel_path"]: item for item in idx2}["CS/CS-2A.png"]["cached"] is True

    loaded_df, loaded_idx, _ = load_saved_library(lib_dir)
    assert len(loaded_df) == 1
    assert len(loaded_idx) == 2


def test_remove_library_file_and_clear_library(tmp_path: Path):
    src_folder = tmp_path / "original_sources"
    src_folder.mkdir()
    f1 = src_folder / "cse_a1.csv"
    f2 = src_folder / "cse_a2.csv"
    f1.write_text(
        "branch,year,section,class,weekday,start,end,status,course_text,room,source_file,page,confidence,reviewed\n"
        "BTech CSE,1st Year,A1,BTech CSE | 1st Year | A1,Monday,11:00,12:00,FREE,Free,DT-301,cse_a1.csv,1,1.0,true\n",
        encoding="utf-8",
    )
    f2.write_text(
        "branch,year,section,class,weekday,start,end,status,course_text,room,source_file,page,confidence,reviewed\n"
        "BTech CSE,1st Year,A2,BTech CSE | 1st Year | A2,Monday,14:00,15:00,FREE,Free,DT-203,cse_a2.csv,1,1.0,true\n",
        encoding="utf-8",
    )

    lib_dir = tmp_path / ".timetable_library"
    df, idx, _ = scan_timetable_folder(src_folder, lib_dir)
    assert len(df) == 2
    assert len(idx) == 2

    # Remove cse_a1.csv from app-managed library only
    df_after, idx_after = remove_library_files(lib_dir, ["cse_a1.csv"])
    assert len(df_after) == 1
    assert df_after.iloc[0]["section"] == "A2"
    assert [i["rel_path"] for i in idx_after] == ["cse_a2.csv"]
    assert not (lib_dir / "sources" / "cse_a1.csv").exists()
    # Original source folder file MUST remain untouched
    assert f1.exists()
    assert f2.exists()

    # Clear entire library
    df_clr, idx_clr = clear_library(lib_dir)
    assert df_clr.empty
    assert idx_clr == []
    assert not lib_dir.exists()
    assert f1.exists() and f2.exists()


def test_after_classes_availability_rule_cse_example():
    # CSE timetable example: last CLASS ends at 13:00 (1:00 PM), followed by empty grid cells 13:00-15:00
    cse_table = [
        ["Day", "Section", "Class Room", "10:00-11:00", "11:00-12:00", "12:00-13:00", "13:00-14:00", "14:00-15:00"],
        ["Monday", "A1", "DT-301", "Maths", "Physics", "DSA", "", ""],
    ]
    rows, _, _ = parse_branchwise_2d_table(
        cse_table, source_file="CSE/1st_year.pdf", page=1, branch="BTech CSE", year="1st Year"
    )
    # Add an UNKNOWN row that must NEVER become a candidate
    rows.append(
        {
            "branch": "BTech CSE",
            "year": "1st Year",
            "section": "A1",
            "class": "BTech CSE | 1st Year | A1",
            "weekday": "Monday",
            "start": "15:00",
            "end": "16:00",
            "status": "UNKNOWN",
            "course_text": "Unclear",
            "room": "DT-301",
            "source_file": "CSE/1st_year.pdf",
            "page": 1,
            "confidence": 0.4,
            "reviewed": True,
        }
    )
    tt_df, _ = load_timetable_df(pd.DataFrame(rows))
    cands, _ = derive_visit_candidates(tt_df, campaign_dates=["2026-10-05"], one_visit_per_class=False)
    assert list(cands["start"]) == ["13:00", "14:00"]
    assert list(cands["availability_type"]) == ["AFTER_CLASS", "AFTER_CLASS"]
    assert list(cands["room"]) == ["DT-301", "DT-301"]
    assert format_time_12h(compute_arrive_by("13:00", 10)) == "12:50 PM"

    # Second validation against source timetable cells
    visits = visits_from_df(cands, default_needed=3)
    report_ok = verify_visits_against_timetable(visits, tt_df, campaign_dates=["2026-10-05"])
    assert report_ok["all_verified"] is True
    assert len(report_ok["verified"]) == 2
    assert report_ok["rejected"] == []

    # Mismatched room must fail second validation
    bad_visit = Visit("V_BAD", "BTech CSE | 1st Year | A1", "2026-10-05", "13:00", "14:00", "WRONG-ROOM", needed=3)
    report_bad = verify_visits_against_timetable([bad_visit], tt_df, campaign_dates=["2026-10-05"])
    assert report_bad["all_verified"] is False
    assert len(report_bad["rejected"]) == 1
    assert "Room mismatch" in report_bad["rejected"][0]["reason"]


def test_csv_format_detection_validation_and_room_notes():
    assert detect_timetable_csv_format(["branch", "year", "section", "class", "weekday", "start", "end", "status"]) == "weekly"
    assert detect_timetable_csv_format(["class", "day", "start", "end", "room", "needed"]) == "visit"
    assert detect_timetable_csv_format(["foo", "bar", "baz"]) == "ambiguous"

    # Format A: weekly CSV retains branch/year/section, filters by date, and treats room notes as warnings
    weekly_df = pd.DataFrame(
        [
            {"branch": "BTech CSE", "year": "1st Year", "section": "A1", "class": "BTech CSE | 1st Year | A1", "weekday": "Monday", "start": "11:00", "end": "12:00", "status": "FREE", "course_text": "Free", "room": "DT-301", "source_file": "cse.csv", "reviewed": True},
            {"branch": "BTech CSE", "year": "1st Year", "section": "A1", "weekday": "Tuesday", "start": "11:00", "end": "12:00", "status": "UNKNOWN", "course_text": "?", "room": "DT-301", "source_file": "cse.csv", "reviewed": True},
            {"branch": "", "year": "", "section": "", "class": "", "weekday": "", "start": "", "end": "", "status": "NOTE", "course_text": "Note: Biomedical building occupied Tuesday 2-4 PM", "room": "Biomedical building", "source_file": "cse.csv", "reviewed": False},
        ]
    )
    norm_tt, warns = load_timetable_df(weekly_df)
    assert len(norm_tt) == 2  # room-only note did NOT become a CLASS period
    assert any("room/occupancy note" in w for w in warns)
    assert norm_tt.iloc[0]["branch"] == "BTech CSE"
    assert norm_tt.iloc[0]["section"] == "A1"

    cands, _ = derive_visit_candidates(norm_tt, campaign_dates=["2026-10-05", "2026-10-06"])
    assert len(cands) == 1  # UNKNOWN row excluded
    assert cands.iloc[0]["day"] == "2026-10-05"

    # Format B: campaign visit CSV
    visit_df = pd.DataFrame(
        [{"class": "BTech CSE | 1st Year | A2", "day": "2026-10-06", "start": "14:00", "end": "15:00", "room": "DT-203", "needed": 3}]
    )
    v_norm, _ = load_campaign_visits_csv(visit_df, campaign_dates=["2026-10-05", "2026-10-06"])
    assert len(v_norm) == 1
    assert v_norm.iloc[0]["weekday"] == "Tuesday"
    assert v_norm.iloc[0]["room"] == "DT-203"

    # Invalid columns or bad fields raise RosterError
    with pytest.raises(RosterError):
        load_campaign_visits_csv(pd.DataFrame([{"foo": "bar"}]))
    with pytest.raises(RosterError):
        load_campaign_visits_csv(
            pd.DataFrame([{"class": "A1", "day": "not-a-date", "start": "10:00", "end": "11:00"}])
        )
    with pytest.raises(RosterError):
        load_campaign_visits_csv(
            pd.DataFrame([{"class": "A1", "day": "2026-10-05", "start": "10:00", "end": "11:00", "needed": 9}])
        )


def test_availability_normalization_variants():
    slots, warns = parse_availability_cell("11:00 AM – 12:00 PM, 2-3, RECESS", "2026-10-05")
    assert ("2026-10-05", "11:00", "12:00") in slots
    assert ("2026-10-05", "14:00", "15:00") in slots
    assert ("2026-10-05", "12:00", "13:00") not in slots
    assert any("section-specific" in warning for warning in warns)
    assert any("recess" in w.lower() for w in warns)


def test_arrival_buffer_calculation_and_overlap_rejection():
    assert compute_arrive_by("11:00", 10) == "10:50"
    assert format_time_12h(compute_arrive_by("11:00", 10)) == "10:50 AM"

    vols = [
        Volunteer(
            vid="v1",
            name="Alice",
            email="alice@example.com",
            section="CS-1A",
            year="1",
            notes="",
            available_slots={("2026-10-05", "10:00", "11:00"), ("2026-10-05", "11:00", "12:00")},
        )
    ]
    v1 = Visit("V1", "ME-2A", "2026-10-05", "10:00", "11:00", "DT-109", needed=1)
    v2 = Visit("V2", "EC-2A", "2026-10-05", "11:00", "12:00", "DT-203", needed=1)

    res = schedule_visits([v1, v2], vols, SchedulerConfig(crew_size=3, arrival_buffer_minutes=10))
    assert res.is_valid
    assert not ("v1" in [x.vid for x in res.assignments["V1"]] and "v1" in [x.vid for x in res.assignments["V2"]])

    bad_errors = validate_roster(
        [v1, v2], {"V1": [vols[0]], "V2": [vols[0]]}, vols, SchedulerConfig(arrival_buffer_minutes=10)
    )
    assert any("arrival-buffer overlap" in e for e in bad_errors)


def test_name_only_priority_matching_and_ambiguity():
    slots = {("2026-10-05", "11:00", "12:00")}
    vols = [
        Volunteer("email:c1@x.com", "Core One", "c1@x.com", "Z1", "2", "", set(slots)),
        Volunteer("email:dup1@x.com", "Sam Patel", "dup1@x.com", "A1", "1", "", set(slots)),
        Volunteer("email:dup2@x.com", "Sam Patel", "dup2@x.com", "B1", "2", "", set(slots)),
    ]
    pms = [
        PriorityMember(name="  core   one ", priority=1, is_core=True),
        PriorityMember(name="sam patel", priority=2, is_core=True),
    ]
    merged, warns = apply_priority_members(vols, pms)
    assert next(v for v in merged if v.vid == "email:c1@x.com").is_core is True
    assert any("Ambiguous priority member 'sam patel'" in w for w in warns)

    pms_resolved = [PriorityMember(name="Sam Patel", priority=2, is_core=True, target_vid="email:dup2@x.com")]
    merged2, warns2 = apply_priority_members(vols, pms_resolved)
    assert next(v for v in merged2 if v.vid == "email:dup2@x.com").is_core is True
    assert not any("Ambiguous" in w for w in warns2)


def test_timetable_filtering_and_excel_sheets(tmp_path: Path):
    tt_raw = pd.DataFrame(
        [
            {"branch": "BTech CSE", "year": "2nd Year", "section": "A1", "weekday": "Monday", "start": "11:00", "end": "12:00", "status": "FREE", "room": "DT-301", "source_file": "a.csv", "reviewed": True},
        ]
    )
    norm_tt, _ = load_timetable_df(tt_raw)
    cand_df, _ = derive_visit_candidates(norm_tt, default_needed=3, one_visit_per_class=True)

    avail_df = pd.DataFrame(
        [
            {"Name": "Alice", "Email": "a@x.com", "Section": "ME-1A", "Year": "1", "5 Oct": "11:00 AM - 12:00 PM", "6 Oct": "Not available", "7 Oct": "Not available", "Constraints": ""},
            {"Name": "Bob", "Email": "b@x.com", "Section": "ME-1B", "Year": "1", "5 Oct": "11-12", "6 Oct": "Not available", "7 Oct": "Not available", "Constraints": ""},
            {"Name": "Cara", "Email": "c@x.com", "Section": "EC-1A", "Year": "1", "5 Oct": "11:00-12:00", "6 Oct": "Not available", "7 Oct": "Not available", "Constraints": ""},
        ]
    )
    vols, _ = load_availability_df(avail_df)
    visits = visits_from_df(cand_df, default_needed=3)
    res = schedule_visits(visits, vols, SchedulerConfig(crew_size=3, arrival_buffer_minutes=10))
    assert res.is_valid

    out_xlsx = tmp_path / "roster.xlsx"
    export_roster_excel(res, out_xlsx)
    wb = openpyxl.load_workbook(out_xlsx)
    for required_sheet in ["Summary", "Roster", "Master Schedule", "2026-10-05 (Mon)", "2026-10-06 (Tue)", "2026-10-07 (Wed)"]:
        assert required_sheet in wb.sheetnames
    ws_roster = wb["Roster"]
    assert [cell.value for cell in ws_roster[1]] == ["DAY", "TIME-1", "BRANCH", "YEAR", "SECTION", "ROOM NO", "NAME"]
    assert ws_roster.cell(row=2, column=3).value == "BTech CSE"
    assert ws_roster.cell(row=2, column=4).value == "2nd Year"
    assert ws_roster.cell(row=2, column=5).value == "A1"
    assert {ws_roster.cell(row=row, column=7).value for row in range(2, 5)} == {"Alice", "Bob", "Cara"}


def test_xlsx_periods_sheet_imports_all_sections_and_preserves_unknown(tmp_path: Path):
    path = tmp_path / "second_year.xlsx"
    periods = pd.DataFrame(
        [
            {"branch": "CSE", "year": "2nd", "section": "A", "class": "CSE | 2nd | A", "weekday": "MON", "start": "10:00", "end": "11:00", "status": "CLASS", "course_text": "DSA", "room": "R1", "source_file": "source.xlsx", "source_page": 1, "confidence": 1.0, "reviewed": True},
            {"branch": "BCA", "year": "2nd", "section": "B", "class": "BCA | 2nd | B", "weekday": "Monday", "start": "11:00", "end": "12:00", "status": "UNKNOWN", "course_text": "", "room": "R2", "source_file": "source.xlsx", "source_page": 2, "confidence": 0.4, "reviewed": False},
            {"branch": "ECE", "year": "2nd", "section": "C", "class": "ECE | 2nd | C", "weekday": "Monday", "start": "12:00", "end": "13:00", "status": "RECESS", "course_text": "Lunch", "room": "R3", "source_file": "source.xlsx", "source_page": 3, "confidence": 1.0, "reviewed": True},
            {"branch": "ECS", "year": "2nd", "section": "D", "class": "ECS | 2nd | D", "weekday": "Monday", "start": "13:00", "end": "14:00", "status": "FREE", "course_text": "Free", "room": "R4", "source_file": "source.xlsx", "source_page": 4, "confidence": 1.0, "reviewed": True},
        ]
    )
    with pd.ExcelWriter(path) as writer:
        pd.DataFrame({"section": ["A", "B"]}).to_excel(writer, sheet_name="Section_Day_Summary", index=False)
        periods.to_excel(writer, sheet_name="Periods", index=False)
        pd.DataFrame({"note": ["metadata"]}).to_excel(writer, sheet_name="Source_Notes", index=False)

    parsed, _, sheets = parse_timetable_file(path)
    assert sheets == ["Periods"]
    assert set(parsed["section"]) == {"A", "B", "C", "D"}
    assert set(parsed["branch"]) == {"CSE", "BCA", "ECE", "ECS"}
    assert parsed.loc[parsed["section"] == "B", "status"].iloc[0] == "UNKNOWN"
    assert parsed.loc[parsed["section"] == "C", "source_page"].iloc[0] == 3
    candidates, _ = derive_visit_candidates(parsed, campaign_dates=["2026-10-05"], one_visit_per_class=False)
    assert list(candidates["section"] if "section" in candidates else []) == []
    assert list(candidates["class"]) == ["ECS | 2nd | D"]


def test_csv_header_mapping_and_invalid_time_are_not_scheduled(tmp_path: Path):
    path = tmp_path / "periods.csv"
    path.write_text(
        "Branch,Year,Section,Day,Start Time,End Time,Status,Activity,Room No\n"
        "CSE,2nd,A,MON,12:00,11:00,FREE,Free,R1\n",
        encoding="utf-8",
    )
    parsed, warnings, _ = parse_timetable_file(path)
    assert parsed.iloc[0]["weekday"] == "Monday"
    assert parsed.iloc[0]["status"] == "UNKNOWN"
    assert parsed.iloc[0]["reviewed"] == False
    assert any("invalid time range" in warning for warning in warnings)
