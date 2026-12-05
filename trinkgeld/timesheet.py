"""Reading the timesheet export.

This is the only module that knows the export's format: an 'Übersicht' sheet plus one sheet per employee
(sheet name = employee name). Each employee sheet has some metadata rows, then a header row starting with
'Tag', then one row per entry ('Mo 16.11.2026', Typ, Startzeit, Endzeit, Pause (min), Dauer netto (h) as 'HH:MM')
and a 'Summe:' row.
"""

from __future__ import annotations

import re
from datetime import date, datetime, timedelta

import pandas as pd

from trinkgeld.hours import decimal_from_hours
from trinkgeld.week import HoursByDay, WorkedHours, to_day_key

OVERVIEW_SHEET = 'Übersicht'

# 'Tag' looks like 'Mo 16.11.2026': the day key, then the date
TAG_DATE = re.compile(r'^\w\w (\d{2}\.\d{2}\.\d{4})')

# Typ of a worked shift. Absences like sick leave ('K', 'K (b)') or vacation ('U', 'U (b)') carry hours
# in the export but get no tip.
WORKED_SHIFT = 'A'


def read_worked_hours(xl: pd.ExcelFile) -> WorkedHours:
    """Read the worked hours of all employees from the timesheet export.

    Every employee sheet is included, also employees without any worked shift (e.g. sick all week),
    so they still appear in the report.

    Args:
        xl: The uploaded timesheet export.

    Returns:
        Worked hours per employee and day, e.g. {'Anna': {'Mo': 6.0, 'Fr': 5.75}, 'Ben': {}}.
        Days without a worked shift are left out.
    """
    return {
        str(sheet_name): read_worked_hours_for_employee(xl, str(sheet_name))
        for sheet_name in xl.sheet_names
        if sheet_name != OVERVIEW_SHEET
    }


def read_week_start(xl: pd.ExcelFile) -> date:
    """Find the week the timesheet export covers, from the dates in 'Tag'.

    All entries count, absences too, so a week in which everyone was sick still has a date.

    Args:
        xl: The uploaded timesheet export.

    Returns:
        The Monday of the week, e.g. date(2026, 11, 16).

    Raises:
        ValueError: If the export has no dated entry, or entries from more than one week.
    """
    mondays: set[date] = set()
    for sheet_name in xl.sheet_names:
        if sheet_name == OVERVIEW_SHEET:
            continue
        for tag in read_employee_entries(xl, str(sheet_name))['Tag']:
            match = TAG_DATE.match(str(tag))
            if match:
                day = datetime.strptime(match.group(1), '%d.%m.%Y').date()
                mondays.add(day - timedelta(days=day.weekday()))

    if not mondays:
        raise ValueError('Die Datei enthält keine Einträge mit Datum (z. B. "Mo 16.11.2026") in der Spalte "Tag"')
    if len(mondays) > 1:
        weeks = ', '.join(f'{monday:%d.%m.%Y}' for monday in sorted(mondays))
        raise ValueError(f'Die Datei enthält Tage aus mehreren Wochen (Wochen ab {weeks}). Bitte eine Datei pro Woche hochladen.')
    return mondays.pop()


def read_employee_entries(xl: pd.ExcelFile, employee_name: str) -> pd.DataFrame:
    """Read the entry table of one employee's sheet, below its metadata rows, including the 'Summe:' row.

    Args:
        xl: The timesheet export.
        employee_name: The employee's sheet name.
    """
    # The header row isn't at a fixed position (the number of metadata rows above it can vary), so search for it
    sheet = xl.parse(employee_name, header=None)
    header = sheet[sheet[0] == 'Tag'].index[0]
    return xl.parse(employee_name, header=header)


def read_worked_hours_for_employee(xl: pd.ExcelFile, employee_name: str) -> HoursByDay:
    """Read one employee's sheet and sum the hours of their worked shifts per day.

    Absences (any Typ other than 'A') and rows without a Startzeit, like the 'Summe:' row, are skipped.
    Several shifts on the same day are added up.

    Args:
        xl: The timesheet export.
        employee_name: The employee's sheet name.

    Returns:
        Worked hours per day, e.g. {'Mo': 6.0, 'Fr': 5.75}.

    Raises:
        ValueError: If a worked shift's 'Tag' doesn't start with a day key like 'Mo'.
    """
    data = read_employee_entries(xl, employee_name)
    data = data[data['Startzeit'].notnull()]
    data = data[data['Typ'].astype(str).str.strip() == WORKED_SHIFT]

    hours_by_day: HoursByDay = {}
    for _, row in data.iterrows():
        # 'Tag' looks like 'Mo 16.11.2026'; its first two letters are the day key
        day = to_day_key(str(row['Tag'])[0:2])
        hours_by_day[day] = hours_by_day.get(day, 0) + decimal_from_hours(str(row['Dauer netto (h)']))

    return hours_by_day
