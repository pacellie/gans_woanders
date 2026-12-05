"""Reading the timesheet export.

This is the only module that knows the export's format: an 'Übersicht' sheet plus one sheet per employee
(sheet name = employee name). Each employee sheet has some metadata rows, then a header row starting with
'Tag', then one row per entry ('Mo 16.11.2026', Typ, Startzeit, Endzeit, Pause (min), Dauer netto (h) as 'HH:MM')
and a 'Summe:' row.
"""

from trinkgeld.hours import decimal_from_hours

OVERVIEW_SHEET = 'Übersicht'

# Typ of a worked shift. Absences like sick leave ('K', 'K (b)') or vacation ('U', 'U (b)') carry hours
# in the export but get no tip.
WORKED_SHIFT = 'A'


def read_worked_hours(xl):
    """Worked hours per employee and day from a pd.ExcelFile: {'Anna': {'Mo': 6.0, 'Fr': 5.75}, 'Ben': {}}.

    Every employee sheet is included, also employees without any worked shift.
    """
    return {
        employee_name: read_worked_hours_for_employee(xl, employee_name)
        for employee_name in xl.sheet_names
        if employee_name != OVERVIEW_SHEET
    }


def read_worked_hours_for_employee(xl, employee_name):
    sheet = xl.parse(employee_name, header=None)
    header = sheet[sheet[0] == 'Tag'].index[0]

    data = xl.parse(employee_name, header=header)
    data = data[data['Startzeit'].notnull()]
    data = data[data['Typ'].astype(str).str.strip() == WORKED_SHIFT]

    hours_by_day = {}
    for _, row in data.iterrows():
        day = row['Tag'][0:2]
        hours_by_day[day] = hours_by_day.get(day, 0) + decimal_from_hours(row['Dauer netto (h)'])

    return hours_by_day
