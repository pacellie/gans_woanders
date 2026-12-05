# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A single-file Streamlit app ("Trinkgeld Rechner") that splits a restaurant's daily tips among employees in proportion to the hours each worked that day, and produces a formatted weekly Excel report. UI text and output labels are German.

## Commands

```bash
pip install -r requirements.txt
streamlit run main.py          # serves on http://localhost:8501
```

Tests (pytest, in `tests/`):

```bash
pip install -r requirements-dev.txt
pytest                                                       # all tests
pytest tests/test_main.py::test_only_worked_shifts_count     # a single test
```

There is no linter or build step. `requirements.txt` is what Streamlit Cloud installs, so test-only dependencies go in `requirements-dev.txt`. The dev container (`.devcontainer/`, Python 3.11) installs requirements and starts the app automatically.

**Deployment:** pushing to `main` redeploys the app on Streamlit Community Cloud (https://ganswoanders-trinkgeld.streamlit.app/).

## Architecture (`main.py`)

Flow: the user enters the total tip for each weekday (Mo–So) and uploads a timesheet Excel file. `calculate_tip_week` then parses the file, calculates the tips and builds the summary, and `calculate_output_excel` renders an `openpyxl` workbook into a `BytesIO` for `st.download_button`.

- **Week data model:** a nested dict keyed by day abbreviation (`Mo`…`So`, plus `We` = whole-week summary), each with `metadata` (`total_tip`, `total_hours`) and `employees` (`{name: {hours, tip}}`). `data_format_example` at the top of the file documents it.
- **Tip logic:** `split_tip` divides each day's tip in proportion to hours, in whole cents (largest remainder method), so the shares always add up exactly to the day's total. `We` sums the per-day values. Hours are kept as exact minutes/60 and only rounded for display.
- **UI vs. logic:** the Streamlit UI lives in `main()`, which only runs when the file is executed as `__main__` (as `streamlit run` does), so tests can import `main.py`. The daily tips from the UI are passed to `calculate_tip_week(xl, total_daily_tips)`.
- **Tests** don't use the real files in `inputs/`: `make_timesheet` in `tests/test_main.py` builds fake timesheets in the export's layout. Keep it in sync if the export format changes.
- **Expected input Excel format** (samples are in `inputs/`, which is git-ignored):
  - one sheet per employee, where the sheet name is the employee name, plus a sheet named `Übersicht` that is ignored;
  - in each employee sheet, the header row is found by searching column 0 for `Tag`; the columns used are `Tag`, `Typ`, `Startzeit`, `Dauer netto (h)` (format `HH:MM`);
  - only rows with `Typ == 'A'` (worked shift) count. Absences (`K`/`K (b)` sick, `U`/`U (b)` vacation) carry hours, e.g. 08:00, but must not earn tips;
  - rows without `Startzeit` are skipped, and the day key is the first two characters of `Tag`, so it must match `Mo`/`Di`/…
- **Output layout:** column A lists the employees (data starts at row 6), and each day takes a block of 3 columns starting at B, E, H, … W (`Woche`). Rows 1–4 are the day header and totals, row 5 holds the column headers.

## Gotchas

- A day with tips but no worked hours can't be split. Its tips stay unpaid, and the UI shows a warning (`get_undistributed_tip_days`). The Woche total tip still includes them.
- `inputs/` holds real timesheets with employee names. It is listed in `.gitignore`, so don't force-add it.
