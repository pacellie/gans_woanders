"""Reading the timesheet export: one sheet per employee plus an 'Übersicht' sheet."""

from trinkgeld.hours import decimal_from_hours


def get_employee_names(xl):
    employee_names = []

    weekly_employee_names = xl.sheet_names
    weekly_employee_names.remove('Übersicht')

    employee_names = sorted(set(employee_names + weekly_employee_names))
    employee_names.sort()

    return weekly_employee_names, employee_names


def parse_input_excel_for_employee(xl, employee_name, week):
    sheet = xl.parse(employee_name, header=None)
    header = sheet[sheet[0] == 'Tag'].index[0]

    data = xl.parse(employee_name, header=header)
    data = data[['Tag', 'Typ', 'Startzeit', 'Endzeit', 'Pause (min)', 'Dauer netto (h)']]
    data = data[data['Startzeit'].notnull()]
    # Only worked shifts (Typ 'A') count; absences like sick leave ('K', 'K (b)') or vacation ('U', 'U (b)') get no tip
    data = data[data['Typ'].astype(str).str.strip() == 'A']

    for _, row in data.iterrows():
        day = row['Tag'][0:2]
        hours = decimal_from_hours(row['Dauer netto (h)'])
        week[day]['metadata']['total_hours'] += hours
        week[day]['employees'][employee_name]['hours'] += hours


def parse_input_excel_for_employees(xl, weekly_employee_names, week):
    for employee_name in weekly_employee_names:
        parse_input_excel_for_employee(xl, employee_name, week)
