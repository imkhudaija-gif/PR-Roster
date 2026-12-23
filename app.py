"""Streamlit UI for the PR Publicity Roster Application."""

from __future__ import annotations

import tempfile
import hashlib
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

from scheduler import (
    CAMPAIGN_DATE_STRS,
    CAMPAIGN_SLOTS,
    DEFAULT_CAMPAIGN_DATES,
    FREE_STATUSES,
    PriorityMember,
    RosterError,
    SchedulerConfig,
    TIMETABLE_REQUIRED_COLS,
    apply_priority_members,
    clear_library,
    compute_arrive_by,
    derive_visit_candidates,
    detect_availability_columns,
    export_roster_excel,
    filter_valid_candidate_rows,
    find_name_matches,
    format_time_12h,
    import_timetable_zip,
    load_availability_df,
    load_saved_library,
    parse_timetable_file,
    timetable_import_report,
    workbook_relevant_sheets,
    remove_library_files,
    rescan_library_sources,
    save_library_dataset,
    scan_timetable_folder,
    schedule_visits,
    verify_visits_against_timetable,
    visits_from_df,
    weekday_for_date,
)

st.set_page_config(page_title="PR Publicity Roster", layout="wide")

CUSTOM_CSS = """
<style>
:root {
  --pr-navy: #0F2547;
  --pr-teal: #0D9488;
  --pr-teal-dark: #0F766E;
  --pr-coral: #F26B5B;
  --pr-surface: #F7F9FC;
  --pr-card: #FFFFFF;
  --pr-border: #D9E2EC;
  --pr-muted: #475569;
}
.stApp { background-color: var(--pr-surface); color: var(--pr-navy); }
.block-container { padding-top: 3.75rem; padding-bottom: 3rem; max-width: 1200px; }

.pr-hero {
  background: linear-gradient(135deg, #0F2547 0%, #163767 100%);
  color: #FFFFFF;
  padding: 1.5rem 1.75rem;
  border-radius: 14px;
  border-left: 6px solid var(--pr-coral);
  box-shadow: 0 6px 18px rgba(15, 37, 71, 0.12);
  margin-bottom: 1.25rem;
}
.pr-hero-eyebrow {
  font-size: 0.78rem; font-weight: 700; letter-spacing: 0.08em;
  text-transform: uppercase; color: #FDBA74; margin-bottom: 0.35rem;
}
.pr-hero-title { font-size: 1.75rem; font-weight: 800; line-height: 1.2; margin: 0 0 0.45rem 0; color: #FFFFFF; }
.pr-hero-sub { font-size: 0.96rem; color: #E2E8F0; margin: 0; }

.pr-step { display: flex; align-items: center; gap: 0.85rem; margin-bottom: 0.5rem; }
.pr-step-num {
  display: inline-flex; align-items: center; justify-content: center;
  width: 2rem; height: 2rem; border-radius: 999px;
  background-color: var(--pr-navy); color: #FFFFFF; font-weight: 700;
  font-size: 0.95rem; flex-shrink: 0; border: 2px solid var(--pr-coral);
}
.pr-step-title { font-size: 1.2rem; font-weight: 700; color: var(--pr-navy); margin: 0; line-height: 1.25; }
.pr-step-desc { font-size: 0.88rem; color: var(--pr-muted); margin: 0.1rem 0 0 0; }

.pr-pill-row { display: flex; flex-wrap: wrap; gap: 0.5rem; margin: 0.4rem 0 0.75rem 0; }
.pr-pill {
  display: inline-flex; align-items: center; gap: 0.35rem;
  padding: 0.25rem 0.7rem; border-radius: 999px;
  font-size: 0.82rem; font-weight: 700; border: 1px solid transparent;
}
.pr-pill-review { background-color: #FEF3C7; color: #92400E; border-color: #F59E0B; }
.pr-pill-confirmed { background-color: #CCFBF1; color: #0F766E; border-color: #14B8A6; }
.pr-pill-empty { background-color: #E2E8F0; color: #334155; border-color: #94A3B8; }
.pr-pill-short { background-color: #FFE4E6; color: #9F1239; border-color: #F43F5E; }
.pr-pill-valid { background-color: #D1FAE5; color: #065F46; border-color: #10B981; }

.stButton > button[kind="primary"] {
  background-color: var(--pr-teal); color: #FFFFFF; border: 2px solid var(--pr-teal-dark);
  font-weight: 700; font-size: 1rem; padding: 0.6rem 1.5rem; border-radius: 10px;
  box-shadow: 0 4px 12px rgba(13, 148, 136, 0.22);
}
.stButton > button[kind="primary"]:hover { background-color: var(--pr-teal-dark); border-color: var(--pr-navy); }
.stDownloadButton > button {
  background-color: #FFFFFF; color: var(--pr-navy); border: 2px solid var(--pr-navy);
  font-weight: 700; padding: 0.5rem 1.2rem; border-radius: 10px;
}
.stDownloadButton > button:hover { background-color: #EEF2F7; border-color: var(--pr-teal); color: var(--pr-teal-dark); }

button:focus-visible, input:focus-visible, select:focus-visible, textarea:focus-visible, [tabindex]:focus-visible {
  outline: 3px solid var(--pr-coral) !important; outline-offset: 2px !important;
}
[data-testid="stDataFrame"], [data-testid="stDataEditor"] {
  border: 1px solid var(--pr-border); border-radius: 10px; overflow: hidden; background-color: var(--pr-card);
}

@media (max-width: 768px) {
  .block-container { padding-top: 3.5rem; padding-left: 0.85rem; padding-right: 0.85rem; }
  .pr-hero { padding: 1.1rem 1.15rem; }
  .pr-hero-title { font-size: 1.35rem; }
  .pr-step-title { font-size: 1.05rem; }
}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

st.markdown(
    """
    <div class="pr-hero">
      <div class="pr-hero-eyebrow">Campus Publicity Campaign &bull; Local-Only Processing</div>
      <h1 class="pr-hero-title">PR Publicity Roster Scheduler</h1>
      <p class="pr-hero-sub">
        Assign volunteers from your Google Form CSV to confirmed free class periods (10:00 AM&ndash;5:00 PM)
        with automatic arrival-buffer protection and reusable local timetable libraries.
      </p>
    </div>
    """,
    unsafe_allow_html=True,
)


def _render_step_header(step_num: int, title: str, subtitle: str) -> None:
    st.markdown(
        f"""
        <div class="pr-step">
          <span class="pr-step-num" aria-hidden="true">{step_num}</span>
          <div>
            <h2 class="pr-step-title">Step {step_num}: {title}</h2>
            <p class="pr-step-desc">{subtitle}</p>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


TEMPLATE_PATH = Path(__file__).parent / "timetable_template.csv"
VISIT_TEMPLATE_PATH = Path(__file__).parent / "visit_candidates_template.csv"
LIBRARY_DIR = Path(__file__).parent / ".timetable_library"

# --- Sidebar Settings & Campaign Date Picker ---
with st.sidebar:
    st.header("Campaign Dates")
    if "selected_dates" not in st.session_state:
        st.session_state.selected_dates = list(DEFAULT_CAMPAIGN_DATES)

    picked_dates = st.multiselect(
        "Active Campaign Dates",
        options=sorted({*DEFAULT_CAMPAIGN_DATES, *st.session_state.selected_dates}),
        default=st.session_state.selected_dates,
        format_func=lambda d: f"{d.day} {d.strftime('%B %Y')} ({d.strftime('%A')})",
    )
    extra_date = st.date_input("Add another campaign date", value=DEFAULT_CAMPAIGN_DATES[0])
    if st.button("Add Date to Campaign"):
        if extra_date not in picked_dates:
            picked_dates = sorted([*picked_dates, extra_date])
    st.session_state.selected_dates = sorted(picked_dates)
    selected_date_strs = tuple(d.isoformat() for d in st.session_state.selected_dates)

    if selected_date_strs:
        st.caption("Derived weekday mapping:")
        for d in st.session_state.selected_dates:
            st.text(f"• {d.day} {d.strftime('%B %Y')} → {d.strftime('%A')}")
    else:
        st.warning("Select at least one campaign date.")

    st.divider()
    st.header("Campaign Settings")
    crew_size = st.selectbox("Default Crew Size", options=[3, 4], index=0)
    arrival_buffer = st.number_input("Arrival Buffer (minutes)", min_value=0, max_value=60, value=10, step=5)
    max_duties = st.number_input("Max Duties Per Volunteer (0 = unlimited)", min_value=0, max_value=30, value=0, step=1)
    avoid_own_section = st.checkbox("Avoid assigning volunteer to own section", value=True)
    one_visit_per_class = st.checkbox("One visit per class across campaign", value=True)
    with st.expander("Advanced candidate generation"):
        seed = st.number_input("Deterministic Seed", min_value=0, max_value=999999, value=42, step=1)
        st.caption("Keeps repeated scheduling results the same when the inputs are unchanged.")

    st.divider()
    if TEMPLATE_PATH.exists():
        st.download_button(
            "Download Weekly Timetable Template (CSV)",
            data=TEMPLATE_PATH.read_bytes(),
            file_name="timetable_template.csv",
            mime="text/csv",
        )
    if VISIT_TEMPLATE_PATH.exists():
        st.download_button(
            "Download Campaign Visit Template (CSV)",
            data=VISIT_TEMPLATE_PATH.read_bytes(),
            file_name="visit_candidates_template.csv",
            mime="text/csv",
        )
    st.info(
        "Optional local OCR uses `pymupdf` (PDFs) and `pytesseract` + `tesseract` (scanned images). "
        "No data leaves your machine."
    )

config = SchedulerConfig(
    crew_size=int(crew_size),
    max_duties=int(max_duties),
    avoid_own_section=bool(avoid_own_section),
    seed=int(seed),
    arrival_buffer_minutes=int(arrival_buffer),
    one_visit_per_class=bool(one_visit_per_class),
    campaign_dates=selected_date_strs,
)

# --- Step 1: Availability CSV Upload & Notes ---
volunteers = []
avail_warnings: list[str] = []
blocked_slots: dict[str, set[tuple[str, str, str]]] = {}

with st.container(border=True):
    _render_step_header(
        1,
        "Volunteer Availability",
        "Upload the Google Form response CSV, verify column mapping, and review constraint notes.",
    )
    avail_file = st.file_uploader("Upload Google Form Availability CSV", type=["csv"])

    if avail_file is not None:
        try:
            raw_avail_df = pd.read_csv(avail_file)
            detected = detect_availability_columns(raw_avail_df.columns)
            cols_list = ["(None)"] + list(raw_avail_df.columns)

            missing_req = [k for k in ["name", "2026-10-05", "2026-10-06", "2026-10-07"] if not detected.get(k)]
            with st.expander("Column Mapping", expanded=bool(missing_req)):
                c1, c2, c3, c4 = st.columns(4)
                col_map = {
                    "name": c1.selectbox("Name", cols_list, index=cols_list.index(detected["name"]) if detected["name"] in cols_list else 0),
                    "email": c2.selectbox("Email", cols_list, index=cols_list.index(detected["email"]) if detected["email"] in cols_list else 0),
                    "section": c3.selectbox("Section", cols_list, index=cols_list.index(detected["section"]) if detected["section"] in cols_list else 0),
                    "year": c4.selectbox("Year", cols_list, index=cols_list.index(detected["year"]) if detected["year"] in cols_list else 0),
                    "notes": st.selectbox("Notes / Constraints", cols_list, index=cols_list.index(detected["notes"]) if detected["notes"] in cols_list else 0),
                    "2026-10-05": c1.selectbox("5 Oct 2026 (Mon)", cols_list, index=cols_list.index(detected["2026-10-05"]) if detected["2026-10-05"] in cols_list else 0),
                    "2026-10-06": c2.selectbox("6 Oct 2026 (Tue)", cols_list, index=cols_list.index(detected["2026-10-06"]) if detected["2026-10-06"] in cols_list else 0),
                    "2026-10-07": c3.selectbox("7 Oct 2026 (Wed)", cols_list, index=cols_list.index(detected["2026-10-07"]) if detected["2026-10-07"] in cols_list else 0),
                }
                col_map = {k: (None if v == "(None)" else v) for k, v in col_map.items()}

            volunteers, avail_warnings = load_availability_df(
                raw_avail_df,
                col_map=col_map,
                campaign_dates=selected_date_strs or CAMPAIGN_DATE_STRS,
            )
            st.success(f"Loaded {len(volunteers)} deduplicated volunteer(s).")
            if avail_warnings:
                with st.expander(f"Availability Warnings ({len(avail_warnings)})", expanded=True):
                    for w in avail_warnings:
                        st.warning(w)
        except Exception as exc:
            st.error(f"Availability error: {exc}")

    if volunteers:
        notes_vols = [v for v in volunteers if v.notes]
        with st.expander(f"Volunteer Constraint Notes & Explicit Slot Blocks ({len(notes_vols)} with notes)"):
            if notes_vols:
                st.dataframe(
                    pd.DataFrame(
                        [{"Name": v.name, "Section": v.section, "Year": v.year, "Notes": v.notes} for v in notes_vols]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
            st.caption("Explicitly block a volunteer from a slot after reviewing their notes (never auto-guessed):")
            b1, b2, b3 = st.columns(3)
            block_vol_name = b1.selectbox("Volunteer", ["(None)"] + [v.name for v in volunteers])
            block_day = b2.selectbox("Campaign Day", selected_date_strs or CAMPAIGN_DATE_STRS)
            slot_labels = [f"{s}-{e}" for s, e in CAMPAIGN_SLOTS]
            block_slot = b3.selectbox("Slot to Block", slot_labels)
            if "blocked_list" not in st.session_state:
                st.session_state.blocked_list = []
            if st.button("Add Explicit Slot Block") and block_vol_name != "(None)":
                s_t, e_t = block_slot.split("-")
                target_v = next((v for v in volunteers if v.name == block_vol_name), None)
                if target_v:
                    st.session_state.blocked_list.append((target_v.vid, target_v.name, block_day, s_t, e_t))
            if st.session_state.blocked_list:
                st.write("Active coordinator blocks:")
                for vid, vname, d_iso, s_t, e_t in st.session_state.blocked_list:
                    blocked_slots.setdefault(vid, set()).add((d_iso, s_t, e_t))
                    st.text(f"• {vname}: {d_iso} {s_t}-{e_t}")
                if st.button("Clear All Slot Blocks"):
                    st.session_state.blocked_list = []
                    st.rerun()

# --- Step 2: Priority & Core PR Members (Name-Only Matching) ---
with st.container(border=True):
    _render_step_header(
        2,
        "Priority & Core PR Members",
        "Match priority members by Name (case- and whitespace-insensitive). No email field required.",
    )
    if "priority_df" not in st.session_state:
        st.session_state.priority_df = pd.DataFrame(
            [{"Name": "", "Priority": 1, "Core PR": True, "All-Slots Override": False}]
        )
    edited_priority_df = st.data_editor(
        st.session_state.priority_df,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Priority": st.column_config.NumberColumn(min_value=1, max_value=99, step=1),
            "Core PR": st.column_config.CheckboxColumn(),
            "All-Slots Override": st.column_config.CheckboxColumn(
                help="Explicitly allow all campaign slots for a core member (never silent)."
            ),
        },
        key="priority_editor",
    )
    st.session_state.priority_df = edited_priority_df

    if "priority_disambig" not in st.session_state:
        st.session_state.priority_disambig = {}

    priority_members: list[PriorityMember] = []
    for _, r in edited_priority_df.iterrows():
        nm = str(r.get("Name", "") or "").strip()
        if not nm or nm.lower() in {"none", "nan"}:
            continue
        target_vid = None
        if volunteers:
            matches = find_name_matches(volunteers, nm)
            if len(matches) > 1:
                st.warning(
                    f"Ambiguous name '{nm}': {len(matches)} respondents share this name. "
                    "Select the intended respondent below:"
                )
                options = ["(Unresolved - do not assign)"] + [
                    f"{m.name} | Sec: {m.section or '-'} | Yr: {m.year or '-'} | {m.email or m.vid}"
                    for m in matches
                ]
                chosen = st.selectbox(f"Disambiguate '{nm}'", options, key=f"disambig_{nm.lower()}")
                if chosen != "(Unresolved - do not assign)":
                    idx = options.index(chosen) - 1
                    target_vid = matches[idx].vid
        priority_members.append(
            PriorityMember(
                name=nm,
                priority=int(r.get("Priority", 1) or 1),
                is_core=bool(r.get("Core PR", True)),
                override_all_slots=bool(r.get("All-Slots Override", False)),
                target_vid=target_vid,
            )
        )

# --- Step 3: Persistent Timetable Library, Review & Candidate Generation ---
with st.container(border=True):
    _render_step_header(
        3,
        "Timetable Library & Human Review",
        "Import your timetable folder or ZIP once, reuse cached extractions across restarts, and classify UNKNOWN rows.",
    )

    if "timetable_df" not in st.session_state:
        saved_df, saved_idx, saved_maps = load_saved_library(LIBRARY_DIR)
        st.session_state.timetable_df = saved_df
        st.session_state.library_index = saved_idx
        st.session_state.class_mappings = saved_maps
        st.session_state.tt_warnings = []

    lib_tab1, lib_tab2, lib_tab3 = st.tabs(
        ["Upload Timetable", "Import Local Folder (Desktop)", "Import ZIP Archive (Browser)"]
    )
    with lib_tab1:
        st.caption(
            "Upload a `.csv` or `.xlsx` timetable. The system detects columns and grid layouts automatically; only uncertain cells need review."
        )
        timetable_upload = st.file_uploader("Upload timetable", type=["csv", "xlsx"], key="tt_uploader")
        if timetable_upload is not None:
            try:
                uploaded_bytes = timetable_upload.getvalue()
                upload_digest = hashlib.sha256(uploaded_bytes).hexdigest()
                suffix = Path(timetable_upload.name).suffix.lower()
                with tempfile.NamedTemporaryFile(suffix=suffix, delete=False) as tmp:
                    tmp.write(uploaded_bytes)
                    tmp_path = Path(tmp.name)
                try:
                    sheets = workbook_relevant_sheets(tmp_path) if suffix == ".xlsx" else []
                    chosen_sheet = None
                    if len(sheets) > 1:
                        chosen_sheet = st.selectbox(
                            "More than one timetable worksheet was detected. Choose the correct sheet.", sheets
                        )
                    import_key = f"{upload_digest}:{chosen_sheet or (sheets[0] if sheets else '')}"
                    if st.session_state.get("last_timetable_upload_digest") == import_key:
                        st.info(f"{timetable_upload.name} is already the active import; it was not added again.")
                        raise StopIteration
                    parsed_df, parse_warnings, _ = parse_timetable_file(tmp_path, timetable_upload.name, chosen_sheet)
                finally:
                    tmp_path.unlink(missing_ok=True)
                if parsed_df.empty:
                    raise RosterError(f"{timetable_upload.name}: no usable timetable rows were extracted.")
                st.session_state.timetable_df = parsed_df
                st.session_state.tt_warnings = parse_warnings
                st.session_state.last_timetable_upload_digest = import_key
                st.session_state.last_import_report = timetable_import_report(parsed_df, timetable_upload.name)
                save_library_dataset(parsed_df, LIBRARY_DIR)
                st.success(f"Parsed {len(parsed_df)} timetable period(s) from {timetable_upload.name}.")
            except StopIteration:
                pass
            except Exception as exc:
                st.error(f"{timetable_upload.name}: import failed — {exc}")

    with lib_tab2:
        folder_input = st.text_input(
            "Local timetable folder path (recursively scans subfolders)",
            placeholder="/Users/you/Documents/Timetables",
        )
        fc1, fc2, fc3 = st.columns(3)
        if fc1.button("Scan / Import folder"):
            if not folder_input.strip():
                st.error("Enter a folder path first.")
            else:
                try:
                    df_lib, idx_lib, warns_lib = scan_timetable_folder(
                        Path(folder_input.strip()), LIBRARY_DIR, rescan_changed_only=True
                    )
                    st.session_state.timetable_df = df_lib
                    st.session_state.library_index = idx_lib
                    st.session_state.tt_warnings = warns_lib
                    st.success(f"Imported {len(idx_lib)} file(s) into Timetable Library.")
                except Exception as exc:
                    st.error(str(exc))
        if fc2.button("Rescan changed files"):
            try:
                df_lib, idx_lib, warns_lib = rescan_library_sources(LIBRARY_DIR, rescan_changed_only=True)
                st.session_state.timetable_df = df_lib
                st.session_state.library_index = idx_lib
                st.session_state.tt_warnings = warns_lib
                st.success("Rescanned library (unchanged files served from cache).")
            except Exception as exc:
                st.error(str(exc))
        if fc3.button("Use saved library"):
            saved_df, saved_idx, saved_maps = load_saved_library(LIBRARY_DIR)
            st.session_state.timetable_df = saved_df
            st.session_state.library_index = saved_idx
            st.session_state.class_mappings = saved_maps
            st.success(f"Loaded {len(saved_idx)} saved file(s) from library.")

    with lib_tab3:
        zip_upload = st.file_uploader("Upload ZIP of timetable folder", type=["zip"])
        if st.button("Import ZIP to Library") and zip_upload is not None:
            try:
                with tempfile.NamedTemporaryFile(suffix=".zip", delete=False) as tf:
                    tf.write(zip_upload.getvalue())
                    tmp_zip = Path(tf.name)
                try:
                    df_lib, idx_lib, warns_lib = import_timetable_zip(tmp_zip, LIBRARY_DIR, rescan_changed_only=True)
                finally:
                    tmp_zip.unlink(missing_ok=True)
                st.session_state.timetable_df = df_lib
                st.session_state.library_index = idx_lib
                st.session_state.tt_warnings = warns_lib
                st.success(f"Imported {len(idx_lib)} file(s) from ZIP into Timetable Library.")
            except Exception as exc:
                st.error(str(exc))

    has_lib_or_data = (
        bool(st.session_state.get("library_index"))
        or not st.session_state.timetable_df.empty
        or not st.session_state.get("visit_df", pd.DataFrame()).empty
    )
    if has_lib_or_data:
        lib_files = st.session_state.get("library_index", [])
        with st.expander(f"Manage Timetable Library ({len(lib_files)} file(s))", expanded=True):
            st.caption(
                f"App-managed library location: `{LIBRARY_DIR.resolve()}` — "
                "Removing files or clearing the library deletes only copies stored here, never your original `Time Tables` source folder."
            )
            if lib_files:
                idx_df = pd.DataFrame(lib_files)
                show_cols = [c for c in ["filename", "rel_path", "status", "sections_count", "cells_count", "cached", "note"] if c in idx_df.columns]
                st.dataframe(idx_df[show_cols], use_container_width=True, hide_index=True)

                rel_choices_del = [str(item["rel_path"]) for item in lib_files]
                to_remove = st.multiselect("Select imported file(s) to remove from library", rel_choices_del, key="lib_remove_sel")
                rows_to_remove = (
                    int(st.session_state.timetable_df["source_file"].isin(to_remove).sum())
                    if (to_remove and not st.session_state.timetable_df.empty)
                    else 0
                )
                if to_remove:
                    st.info(f"Pending removal: {len(to_remove)} file(s) and {rows_to_remove} parsed row(s).")
                confirm_remove = st.checkbox(
                    "Confirm removal of selected file(s), cached OCR, and derived candidates",
                    key="lib_remove_confirm",
                )
                if st.button("Remove selected files", disabled=not (to_remove and confirm_remove)):
                    new_df, new_idx = remove_library_files(LIBRARY_DIR, to_remove)
                    st.session_state.timetable_df = new_df
                    st.session_state.library_index = new_idx
                    st.session_state.schedule_result = None
                    st.session_state.source_verification_report = None
                    refreshed_cands, _ = derive_visit_candidates(
                        new_df,
                        default_needed=config.crew_size,
                        one_visit_per_class=config.one_visit_per_class,
                        campaign_dates=selected_date_strs,
                    )
                    st.session_state.visit_df = refreshed_cands
                    st.success(f"Removed {len(to_remove)} file(s) and {rows_to_remove} row(s) from app library.")
                    st.rerun()

            st.divider()
            c_reset1, c_reset2 = st.columns(2)
            with c_reset1:
                confirm_reset_review = st.checkbox(
                    "Confirm clearing current review table & visit candidates",
                    key="reset_review_confirm",
                )
                if st.button("Clear Review & Visit Candidates", disabled=not confirm_reset_review):
                    st.session_state.timetable_df = pd.DataFrame(columns=TIMETABLE_REQUIRED_COLS)
                    st.session_state.visit_df = pd.DataFrame()
                    st.session_state.schedule_result = None
                    st.session_state.source_verification_report = None
                    st.session_state.tt_warnings = []
                    st.success("Cleared current review table and generated visit candidates.")
                    st.rerun()
            with c_reset2:
                total_lib_rows = len(st.session_state.timetable_df)
                confirm_clear = st.checkbox(
                    f"Confirm clearing entire imported library ({len(lib_files)} file(s), {total_lib_rows} row(s))",
                    key="lib_clear_confirm",
                )
                if st.button("Clear imported timetable library", disabled=not confirm_clear):
                    new_df, new_idx = clear_library(LIBRARY_DIR)
                    st.session_state.timetable_df = new_df
                    st.session_state.library_index = new_idx
                    st.session_state.visit_df = pd.DataFrame()
                    st.session_state.class_mappings = {}
                    st.session_state.schedule_result = None
                    st.session_state.source_verification_report = None
                    st.session_state.tt_warnings = []
                    st.success("Cleared entire app-managed timetable library (0 imported files, 0 candidates).")
                    st.rerun()

    for w in st.session_state.get("tt_warnings", []):
        st.warning(w)

    report = st.session_state.get("last_import_report")
    if report:
        with st.expander("Latest Import Report", expanded=True):
            st.write(
                f"**{report['file']}** — {report['total_rows_read']} rows read; "
                f"{report['valid_periods_imported']} valid periods; {report['branches']} branches; "
                f"{report['years']} years; {report['sections']} sections; {report['weekdays']} weekdays; "
                f"{report['needs_review']} need review."
            )
            if report["sheets"]:
                st.caption(f"Detailed worksheet(s) read: {', '.join(report['sheets'])}")
            st.dataframe(pd.DataFrame([report["status_counts"]]), hide_index=True, use_container_width=True)
            st.caption("Detected headers and a sample of the imported rows:")
            st.code(", ".join(st.session_state.timetable_df.columns.tolist()))
            st.dataframe(st.session_state.timetable_df.head(10), hide_index=True, use_container_width=True)

    st.info(
        "**Status guide:** `UNKNOWN` means the activity has not been classified as `CLASS`, `FREE`, or `RECESS`. "
        "Checking **Reviewed** does **not** make an `UNKNOWN` row free or schedulable—only reviewed `FREE` "
        "rows can create visit candidates. Confident extracted cells are pre-confirmed; only uncertain cells require review."
    )

    if st.session_state.get("library_index"):
        failed_files = [item for item in st.session_state.library_index if item.get("status") == "failed"]
        if failed_files:
            st.error(
                f"{len(failed_files)} file(s): **Grid parsing failed—manual structured entry required** "
                "(no generic UNKNOWN rows were created)."
            )

    tt_cur = st.session_state.timetable_df
    if not tt_cur.empty:
        confirmed_count = int((tt_cur["reviewed"].fillna(False).astype(bool) & tt_cur["status"].isin(list(FREE_STATUSES))).sum())
        unknown_count = int((tt_cur["status"].fillna("UNKNOWN").str.upper() == "UNKNOWN").sum())
        needs_review_count = int((~tt_cur["reviewed"].fillna(False).astype(bool)).sum())
        section_count = int(tt_cur["class"].replace("", pd.NA).nunique())
        weekday_count = int(tt_cur["weekday"].replace("", pd.NA).nunique())
        recess_count = int((tt_cur["status"].fillna("").str.upper() == "RECESS").sum())
        st.markdown(
            f"""
            <div class="pr-pill-row">
              <span class="pr-pill pr-pill-confirmed">&#10003; Confirmed FREE: {confirmed_count}</span>
              <span class="pr-pill pr-pill-review">&#9203; Needs review (uncertain): {needs_review_count}</span>
              <span class="pr-pill pr-pill-short">&#9888; UNKNOWN status: {unknown_count}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.caption(f"Detected {section_count} section(s), {weekday_count} weekday(s), {len(tt_cur)} period(s), {recess_count} recess period(s), and {needs_review_count} uncertain cell(s).")
        if unknown_count > 0:
            st.warning(f"{unknown_count} UNKNOWN row(s) still need classification as CLASS, FREE, or RECESS.")
        imported_sections = {str(value).strip() for value in tt_cur["section"].dropna() if str(value).strip()}
        if imported_sections == {"General"}:
            st.error(
                "This import contains only the generic section ‘General’. It cannot be treated as a verified multi-section timetable. "
                "Re-import the original CSV/XLSX so the detailed section rows can be detected."
            )

    st.subheader("Weekly Timetable Review Table")
    show_uncertain_only = st.checkbox("Show uncertain cells only (needs review)", value=True)
    tt_display_df = st.session_state.timetable_df
    if show_uncertain_only and not tt_display_df.empty:
        tt_display_df = tt_display_df[~tt_display_df["reviewed"].fillna(False).astype(bool)]

    edited_tt_view = st.data_editor(
        tt_display_df,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "status": st.column_config.SelectboxColumn(options=["CLASS", "FREE", "RECESS", "UNKNOWN"]),
            "confidence": st.column_config.NumberColumn(min_value=0.0, max_value=1.0, format="%.2f", disabled=True),
            "reviewed": st.column_config.CheckboxColumn(),
        },
        key="tt_editor",
    )
    if show_uncertain_only and not st.session_state.timetable_df.empty:
        full_tt = st.session_state.timetable_df.copy()
        full_tt.update(edited_tt_view)
        edited_tt_df = full_tt
    else:
        edited_tt_df = edited_tt_view
    st.session_state.timetable_df = edited_tt_df

    b_save, _ = st.columns(2)
    if b_save.button("Save Review Edits to Library"):
        save_library_dataset(edited_tt_df, LIBRARY_DIR)
        st.success("Saved timetable edits to local library.")

    if not edited_tt_df.empty:
        with st.expander("Section-Level Visual Review (Compare Source Page vs Extracted Cells)"):
            src_options = sorted({str(s) for s in edited_tt_df["source_file"].dropna() if str(s).strip()})
            if src_options:
                vr1, vr2, vr3 = st.columns(3)
                sel_src = vr1.selectbox("Source File", src_options, key="vr_src")
                src_sub = edited_tt_df[edited_tt_df["source_file"] == sel_src]
                page_opts = sorted({int(p) for p in src_sub["page"].dropna()}) or [1]
                sel_page = vr2.selectbox("Page", page_opts, key="vr_page")
                sec_opts = sorted({str(c) for c in src_sub["class"].dropna() if str(c).strip()})
                sel_cls = vr3.selectbox("Section / Class", sec_opts, key="vr_cls") if sec_opts else ""

                col_img, col_cells = st.columns([1, 1])
                with col_img:
                    src_disk = LIBRARY_DIR / "sources" / sel_src
                    if src_disk.exists():
                        if src_disk.suffix.lower() == ".pdf":
                            try:
                                import pymupdf  # type: ignore

                                doc = pymupdf.open(str(src_disk))
                                if 1 <= sel_page <= len(doc):
                                    pix = doc[sel_page - 1].get_pixmap(dpi=150)
                                    st.image(pix.tobytes("png"), caption=f"{sel_src} (Page {sel_page})", use_container_width=True)
                                doc.close()
                            except Exception as exc:
                                st.caption(f"Preview unavailable: {exc}")
                        elif src_disk.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff"}:
                            st.image(str(src_disk), caption=sel_src, use_container_width=True)
                        else:
                            st.caption(f"Source file: {sel_src}")
                    else:
                        st.caption("Source preview not stored on disk.")
                with col_cells:
                    sec_rows = src_sub[(src_sub["page"] == sel_page) & (src_sub["class"] == sel_cls)]
                    st.dataframe(
                        sec_rows[["weekday", "start", "end", "status", "course_text", "room", "confidence", "reviewed"]],
                        use_container_width=True,
                        hide_index=True,
                    )

    # Derive campaign visits for selected dates
    derived_df, derive_warnings = derive_visit_candidates(
        edited_tt_df,
        default_needed=config.crew_size,
        one_visit_per_class=config.one_visit_per_class,
        campaign_dates=selected_date_strs,
    )
    for w in derive_warnings:
        st.info(w)

    st.subheader("Campaign Visit Candidates")
    st.caption("Suggested visit slots are generated only from eligible, reviewed FREE periods in this timetable. RECESS and UNKNOWN periods are never candidates.")
    if "visit_df" not in st.session_state or st.button("Refresh Visit Candidates from Reviewed Timetable"):
        st.session_state.visit_df = derived_df
    elif st.session_state.visit_df.empty and not derived_df.empty:
        st.session_state.visit_df = derived_df

    edited_visit_df = st.data_editor(
        st.session_state.visit_df,
        num_rows="fixed",
        use_container_width=True,
        column_config={
            "class": st.column_config.TextColumn(disabled=True),
            "day": st.column_config.TextColumn(disabled=True),
            "start": st.column_config.TextColumn(disabled=True),
            "end": st.column_config.TextColumn(disabled=True),
            "room": st.column_config.TextColumn(disabled=True),
            "needed": st.column_config.NumberColumn(min_value=3, max_value=4, step=1),
            "reviewed": st.column_config.CheckboxColumn(disabled=True),
            "status": st.column_config.SelectboxColumn(options=["FREE"], disabled=True),
        },
        key="visit_editor",
    )
    valid_candidates_df = filter_valid_candidate_rows(edited_visit_df)
    st.session_state.visit_df = valid_candidates_df

    has_unknown_candidate = (
        not valid_candidates_df.empty
        and "status" in valid_candidates_df.columns
        and (valid_candidates_df["status"].fillna("UNKNOWN").str.upper() == "UNKNOWN").any()
    )
    has_unreviewed_candidate = (
        not valid_candidates_df.empty
        and (~valid_candidates_df["reviewed"].fillna(False).astype(bool)).any()
    )

    if valid_candidates_df.empty:
        st.markdown(
            '<div class="pr-pill-row"><span class="pr-pill pr-pill-empty">&#9675; No candidates</span></div>',
            unsafe_allow_html=True,
        )
        if edited_tt_df.empty:
            st.info("No valid visit candidates yet — import timetable files or a CSV first.")
        elif int((~edited_tt_df["reviewed"].fillna(False).astype(bool)).sum()) > 0:
            st.info("No valid visit candidates yet — OCR/imported rows still need human review (`reviewed=True`).")
        elif int((edited_tt_df["status"].fillna("UNKNOWN").str.upper() == "UNKNOWN").sum()) > 0:
            st.info("No valid reviewed FREE periods were found. Review the listed UNKNOWN cells for the affected sections and weekdays.")
            needs_attention = edited_tt_df[edited_tt_df["status"].fillna("UNKNOWN").str.upper() == "UNKNOWN"]
            st.dataframe(needs_attention[["class", "weekday", "start", "end", "source_file"]], hide_index=True, use_container_width=True)
        else:
            st.info("No valid visit candidates yet — selected campaign dates have no confirmed one-hour FREE periods in 10:00–17:00.")
    else:
        st.markdown(
            f'<div class="pr-pill-row"><span class="pr-pill pr-pill-confirmed">&#10003; Confirmed visit candidates: {len(valid_candidates_df)}</span></div>',
            unsafe_allow_html=True,
        )

# --- Step 4: Generate & Validate Schedule ---
with st.container(border=True):
    _render_step_header(
        4,
        "Generate & Export Roster",
        f"Validate all hard rules (including {config.arrival_buffer_minutes}-minute arrival buffer) and export roster.xlsx.",
    )
    can_generate = (
        bool(volunteers)
        and not valid_candidates_df.empty
        and not has_unknown_candidate
        and not has_unreviewed_candidate
        and bool(selected_date_strs)
    )
    if has_unknown_candidate:
        st.error("Cannot generate schedule while an UNKNOWN row is in the visit candidates.")
    if has_unreviewed_candidate:
        st.error("Cannot generate schedule while an unreviewed row is in the visit candidates.")

    if st.button("Generate Schedule", type="primary", disabled=not can_generate):
        try:
            merged_vols, prio_warnings = apply_priority_members(
                volunteers, priority_members, campaign_dates=selected_date_strs
            )
            visits = visits_from_df(valid_candidates_df, default_needed=config.crew_size)
            if not edited_tt_df.empty:
                src_report = verify_visits_against_timetable(visits, edited_tt_df, campaign_dates=selected_date_strs)
                st.session_state.source_verification_report = src_report
            else:
                src_report = {"verified": [], "rejected": [], "all_verified": True}
                st.session_state.source_verification_report = None
            if not src_report["all_verified"]:
                st.error("Source-cell verification failed for one or more visits. See report below.")
            else:
                result = schedule_visits(
                    visits=visits,
                    volunteers=merged_vols,
                    config=config,
                    blocked_slots=blocked_slots,
                    extra_warnings=avail_warnings + prio_warnings + st.session_state.get("tt_warnings", []) + derive_warnings,
                )
                st.session_state.schedule_result = result
        except RosterError as exc:
            st.error(str(exc))

    src_report = st.session_state.get("source_verification_report")
    if src_report is not None:
        with st.expander(
            f"Source-Cell Verification Report ({len(src_report['verified'])} verified, {len(src_report['rejected'])} rejected)",
            expanded=not src_report["all_verified"],
        ):
            if src_report["rejected"]:
                st.error("Rejected/uncertain candidates:")
                st.dataframe(pd.DataFrame(src_report["rejected"]), use_container_width=True, hide_index=True)
            if src_report["verified"]:
                st.success("Every scheduled visit matched a reviewed source timetable cell.")
                st.dataframe(pd.DataFrame(src_report["verified"]), use_container_width=True, hide_index=True)

    result = st.session_state.get("schedule_result")
    if result is not None:
        if result.validation_errors:
            st.markdown(
                '<div class="pr-pill-row"><span class="pr-pill pr-pill-short">&#9888; Validation failed</span></div>',
                unsafe_allow_html=True,
            )
            st.error("Validation failed — export disabled:")
            for err in result.validation_errors:
                st.error(err)
        else:
            full = sum(1 for v in result.visits if len(result.assignments[v.visit_id]) >= v.needed)
            short_count = len(result.shortfalls)
            pill_html = '<div class="pr-pill-row"><span class="pr-pill pr-pill-valid">&#10004; Roster valid</span>'
            if short_count > 0:
                pill_html += f'<span class="pr-pill pr-pill-short">&#9888; Short-staffed: {short_count}</span>'
            else:
                pill_html += '<span class="pr-pill pr-pill-confirmed">&#10003; All visits fully staffed</span>'
            pill_html += "</div>"
            st.markdown(pill_html, unsafe_allow_html=True)

            st.success(f"Roster validated! Coverage: {full}/{len(result.visits)} visits fully staffed.")

            if result.core_report:
                with st.expander("Core PR Deployment", expanded=True):
                    for line in result.core_report:
                        st.write(f"• {line}")
            if result.shortfalls:
                with st.expander(f"Shortfalls ({len(result.shortfalls)})", expanded=True):
                    for s in result.shortfalls:
                        st.warning(s)
            if result.priority_conflicts:
                st.warning("Priority members below were included to fill a short visit despite an availability conflict. Their availability has not been changed.")
                for visit_id, names in result.priority_conflicts.items():
                    st.write(f"• {visit_id}: {', '.join(names)} — priority availability conflict")

            preview_rows = []
            for v in sorted(result.visits, key=lambda x: (x.day, x.start, x.class_name)):
                arrive_12 = format_time_12h(compute_arrive_by(v.start, result.config.arrival_buffer_minutes))
                crew = result.assignments.get(v.visit_id, [])
                status_label = "Confirmed" if len(crew) >= v.needed else "Short-staffed"
                preview_rows.append(
                    {
                        "Status": status_label,
                        "Day": f"{v.day} ({weekday_for_date(v.day)})",
                        "TIME (Arrive By)": arrive_12,
                        "Actual Visit": f"{format_time_12h(v.start)} - {format_time_12h(v.end)}",
                        "Class": v.class_name,
                        "Room No": v.room,
                        "Assigned": f"{len(crew)}/{v.needed}",
                        "Names": ", ".join(
                            f"{vol.name} (Priority — availability conflict)" if vol.name in result.priority_conflicts.get(v.visit_id, []) else vol.name
                            for vol in crew
                        ),
                    }
                )
            st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)

            with tempfile.TemporaryDirectory() as tmp_dir:
                out_xlsx = Path(tmp_dir) / "roster.xlsx"
                export_roster_excel(result, out_xlsx)
                xlsx_bytes = out_xlsx.read_bytes()

            st.download_button(
                "Download roster.xlsx",
                data=xlsx_bytes,
                file_name="roster.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
