# PR Publicity Roster

Deterministic PR publicity visit scheduler and Streamlit app for assigning volunteers from a Google Form availability CSV to class publicity visits across **5, 6, and 7 October 2026** (10:00 AM–5:00 PM).

## Key Features
- **Arrival Buffer (default 10 min):** Schedules on actual visit hours (`10:00–17:00`), displays `arrive_by = start - buffer` (e.g., `10:50 AM` for an `11:00 AM` visit), and prevents overlapping visits including the arrival buffer.
- **Local Timetable Processing & Review:** Accepts prepared CSVs, PDFs, images, or ZIPs. Uses local `pymupdf` and `pytesseract` (no external OCR APIs) and requires human confirmation (`reviewed=True`) before any period can be scheduled.
- **Availability Normalization:** Parses time ranges, AM/PM, en/em dashes, `RECESS`, and `Not available`, deduplicates by email (or normalized name with warning), and surfaces constraint notes for explicit coordinator slot-blocking.
- **Priority & Core PR Support:** Editable priority ranking, core PR daily deployment, and explicit (never silent) all-slots override.
- **Excel Export (`roster.xlsx`):** Generates `Summary`, `Visit Roster`, `Master Schedule`, daily grid sheets, and per-volunteer personal sheets.

## Setup
```bash
pip install -r requirements.txt
```
For scanned image/PDF OCR, install Tesseract locally (e.g. `brew install tesseract` on macOS).

## Run Streamlit App
```bash
streamlit run app.py
```

## Run Headless CLI
```bash
python3 scheduler.py --availability form.csv --timetable timetable.csv --out roster.xlsx
```
Optional flags: `--seed 42`, `--crew-size 3`, `--max-duties 0`, `--buffer 10`, `--allow-own-section`, `--allow-repeat-class`, `--priority priority.json`.

## Run Tests
```bash
pytest -v
```
