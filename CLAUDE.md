# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A Streamlit app ("Trinkgeld Rechner") that splits a restaurant's daily tips among employees in proportion to the hours each worked that day, and produces a formatted weekly Excel report. UI text and output labels are German.

## Commands

```bash
pip install -r requirements.txt
streamlit run main.py          # serves on http://localhost:8501
```

Tests (pytest, in `tests/`):

```bash
pip install -r requirements-dev.txt
pytest                                                       # all tests
pytest tests/test_timesheet.py::test_only_worked_shifts_count   # a single test
mypy                                                         # strict type check of trinkgeld/ and main.py (mypy.ini)
```

Run both `pytest` and `mypy` before committing. There is no linter or build step. `requirements.txt` is what Streamlit Cloud installs, so test-only dependencies go in `requirements-dev.txt`. The dev container (`.devcontainer/`, Python 3.11) installs requirements and starts the app automatically.

**Deployment:** pushing to `main` redeploys the app on Streamlit Community Cloud (https://ganswoanders-trinkgeld.streamlit.app/).

## Architecture

`main.py` is the Streamlit UI only; the logic is in the `trinkgeld/` package. Streamlit Cloud runs `main.py`, so keep it as the entry point.

Flow: the user enters the total tip for each weekday (Mo–So) and uploads the timesheet export. `timesheet.read_worked_hours` turns it into plain data, `{employee: {day: hours}}`. `calculation.calculate_tip_week(worked_hours, total_daily_tips)` builds the `Week` and splits the tips, and `report.calculate_output_excel(week)` renders the `openpyxl` workbook into a `BytesIO` for `st.download_button`.

Dependencies go one way: `main` uses `timesheet`, `calculation` and `report`, which use `week` and `hours`. pandas is only used in `timesheet`, openpyxl only in `report`, and Streamlit only in `main.py`. The UI is in `main()` under `if __name__ == '__main__'`, so `main.py` can be imported without starting it.

- **Week data model** (`week.py`, dataclasses): `Week` has the sorted `employee_names` and `days` (`'Mo'`…`'So'` → `Day`). A `Day` has `title`, `total_tip` and `employees` (name → `EmployeeDay(hours, tip)`), and every day has an entry for every employee. `total_hours` and `tip_per_hour` are computed properties, as is `Week.total`, the whole week as a `Day` titled `Woche`. Nothing is stored twice, so totals can't get out of sync.
- **Tip logic** (`calculation.py`): `split_tip` divides each day's tip in proportion to hours, in whole cents (largest remainder method), so the shares always add up exactly to the day's total. `Week.total` sums the per-day values. Hours are kept as exact minutes/60 and only rounded for display.
- **Timesheet export format** (`timesheet.py` is the only module that knows it; samples are in `inputs/`, which is git-ignored):
  - one sheet per employee, where the sheet name is the employee name, plus a sheet named `Übersicht` that is ignored;
  - in each employee sheet, the header row is found by searching column 0 for `Tag`; the columns used are `Tag`, `Typ`, `Startzeit`, `Dauer netto (h)` (format `HH:MM`);
  - only rows with `Typ == 'A'` (worked shift) count. Absences (`K`/`K (b)` sick, `U`/`U (b)` vacation) carry hours, e.g. 08:00, but must not earn tips;
  - rows without `Startzeit` are skipped, and the day key is the first two characters of `Tag`, so it must match `Mo`/`Di`/…
- **Report layout** (`report.py`): column A lists the employees (data starts at row 6), and each day takes a block of 3 columns starting at B, E, H, … W (`Woche`). Rows 1–4 are the day header and totals, row 5 holds the column headers.
- **Tests** mirror the modules (`tests/test_<module>.py`). Calculation and report tests use plain worked-hours dicts. Timesheet tests build fake exports with `make_timesheet` in `tests/helpers.py` instead of using the real files in `inputs/`, so keep it in sync if the export format changes.

## Conventions

- Every module, class and function has a docstring in Google style: a one-line summary, more lines only for what isn't obvious, and `Args`/`Returns` (with example values) only where dict shapes or units aren't clear from the names.
- Type hints on all functions, with `from __future__ import annotations` at the top of each module. mypy runs in strict mode on `trinkgeld/` and `main.py`; tests aren't type-checked.
- Use the domain types from `week.py` (`DayKey`, `EmployeeName`, `DailyTips`, `HoursByDay`, `WorkedHours`) instead of spelling out `dict[str, …]`. `DayKey` is a `Literal`, so mypy catches typos like `'MO'`. Text from outside (the export) becomes a `DayKey` via `to_day_key`, which raises `ValueError` for anything else.
- Comments explain *why* (format quirks of the export, design decisions), not what the code does.

## Gotchas

- A day with tips but no worked hours can't be split. Its tips stay unpaid, and the UI shows a warning (`get_undistributed_tip_days`). The Woche total tip still includes them.
- `inputs/` holds real timesheets with employee names. It is listed in `.gitignore`, so don't force-add it.
