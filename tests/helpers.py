"""Shared test helpers (plain functions, imported by the test modules)."""

from __future__ import annotations

from datetime import date, timedelta
from io import BytesIO

import openpyxl
import pandas as pd

from trinkgeld.week import DailyTips, days


def cents(amount: float) -> int:
    """Convert euros to whole cents, e.g. 16.1 -> 1610, so sums can be compared exactly."""
    return round(amount * 100)


def tips(**per_day: float) -> DailyTips:
    """Build daily tips for all days, 0 for every day not given, e.g. tips(Mo=10, Di=5)."""
    return {day: float(per_day.get(day, 0)) for day in days}


WEEK_START = date(2026, 11, 16)  # a Monday; the week of the fake timesheets and of the calculated test weeks


# Fake timesheet in the layout of the time-tracking export

def make_timesheet(employees: dict[str, list[tuple[str, str, str]]], week_start: date = WEEK_START) -> pd.ExcelFile:
    """Build a fake timesheet export in memory.

    Mirrors the real export: an 'Übersicht' sheet, then one sheet per employee with a few
    metadata rows, a header row starting with 'Tag', one row per entry and a 'Summe:' row.

    Args:
        employees: The entries per employee as (day, Typ, duration), e.g.
            {'Anna': [('Mo', 'A', '06:00'), ('Di', 'K (b)', '08:00')]}. A day that isn't a day key
            is written to 'Tag' as given.
        week_start: The Monday of the exported week; the day keys get the dates of this week.

    Returns:
        The export, opened like the app opens an upload.
    """
    day_dates = {day: f'{day} {week_start + timedelta(days=i):%d.%m.%Y}' for i, day in enumerate(days)}
    week_end = week_start + timedelta(days=6)

    wb = openpyxl.Workbook()
    overview = wb.active
    overview.title = 'Übersicht'
    overview.append(['Übersicht'])
    overview.append(['PersNr', 'Name', 'Tage mit Abw.', 'Tage mit Arb.*', 'Dauer netto (h)**'])
    for name in employees:
        overview.append(['-', name, 0, 0, '00:00'])

    for name, entries in employees.items():
        ws = wb.create_sheet(name)
        ws.append([name])
        ws.append(['Abrechnungszeitraum:', f'{week_start:%d.%m.%Y} - {week_end:%d.%m.%Y}'])
        ws.append(['Exportdatum:', '25.11.2026 - 20:27'])
        ws.append(['Personalnummer:', 1])
        ws.append([])
        ws.append(['Tag', 'Typ', 'Startzeit', 'Endzeit', 'Pause (min)', 'Dauer netto (h)'])
        for day, typ, duration in entries:
            tag = day_dates.get(day, day)  # a day key, or any other text to test unexpected formats
            if typ == 'A':
                ws.append([tag, typ, '17:00', '23:00', 30, duration])
            else:
                # absences have 00:00 as start and end time, not an empty cell
                ws.append([tag, typ, '00:00', '00:00', '-', duration])
        ws.append(['Summe:', None, None, None, '30 min', '99:99'])

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return pd.ExcelFile(output)
