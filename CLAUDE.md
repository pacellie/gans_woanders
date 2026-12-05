# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A single-file Streamlit app ("Trinkgeld Rechner") that splits a restaurant's daily tips among employees in proportion to the hours each worked that day, and produces a formatted weekly Excel report. UI text and output labels are German.

## Commands

```bash
pip install -r requirements.txt
streamlit run main.py          # serves on http://localhost:8501
```

There are no tests, linter, or build step. The dev container (`.devcontainer/`, Python 3.11) installs requirements and starts the app automatically.

**Deployment:** pushing to `main` redeploys the app on Streamlit Community Cloud (https://ganswoanders-trinkgeld.streamlit.app/).

## Architecture (`main.py`)

Flow: the user enters the total tip for each weekday (Mo–So) and uploads a timesheet Excel file. `calculate_tip_week` then parses the file, calculates the tips and builds the summary, and `calculate_output_excel` renders an `openpyxl` workbook into a `BytesIO` for `st.download_button`.

- **Week data model:** a nested dict keyed by day abbreviation (`Mo`…`So`, plus `We` = whole-week summary), each with `metadata` (`total_tip`, `total_hours`) and `employees` (`{name: {hours, tip}}`). `data_format_example` at the top of the file documents it.
- **Tip logic:** per day, `tip_per_hour = total_tip / total_hours`, and each employee gets `hours * tip_per_hour`, rounded to 2 decimals. `We` sums the per-day values.
- **Hidden global:** `total_daily_tips` is a module-level dict that the Streamlit UI section at the bottom of the file fills in, and `calculate_tip_week` reads it implicitly. It is not a parameter.
- **Expected input Excel format** (samples are in `inputs/`, which is git-ignored):
  - one sheet per employee, where the sheet name is the employee name, plus a sheet named `Übersicht` that is ignored;
  - in each employee sheet, the header row is found by searching column 0 for `Tag`; the columns used are `Tag`, `Startzeit`, `Dauer netto (h)` (format `HH:MM`);
  - rows without `Startzeit` are skipped, and the day key is the first two characters of `Tag`, so it must match `Mo`/`Di`/…
- **Output layout:** column A lists the employees (data starts at row 6), and each day takes a block of 3 columns starting at B, E, H, … W (`Woche`). Rows 1–4 are the day header and totals, row 5 holds the column headers.

## Gotchas

- `tip_per_hour` divides by `total_hours`, so it raises `ZeroDivisionError` for any day with zero recorded hours. That includes days with no timesheet entries, because tip-per-hour is computed for every day.
- `inputs/` holds real timesheets with employee names. It is listed in `.gitignore`, so don't force-add it.
