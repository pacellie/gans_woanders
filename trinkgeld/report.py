"""Writing the weekly tip report as an Excel file.

Layout: column A lists the employees from row 6 on. Each day (and the week, 'Woche') takes a block of three
columns starting at B, E, H, … W: hours as HH:MM, decimal hours, tip. Rows 1-4 hold the day's title and totals,
row 5 the column headers.
"""

from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from trinkgeld.calculation import tip_per_hour
from trinkgeld.hours import hours_from_decimal
from trinkgeld.week import day_titles, days

EURO_FORMAT = '"€"#,##0.00'
HOURS_FORMAT = '0.00'
COLUMN_WIDTH = 20
HEADER_ROW = 5
EMPLOYEE_START_ROW = 6
FIRST_DAY_COLUMN = 2  # B
COLUMNS_PER_DAY = 3

THIN = Side(border_style='thin', color='000000')


def calculate_output_excel(week, employee_names):
    wb = Workbook()
    ws = wb.active

    day_keys = days + ['We']
    columns = [get_column_letter(i) for i in range(1, FIRST_DAY_COLUMN + COLUMNS_PER_DAY * len(day_keys))]

    for column in columns:
        ws.column_dimensions[column].width = COLUMN_WIDTH
    set_borders(ws, columns, end_row=EMPLOYEE_START_ROW + len(employee_names))
    write_employee_column(ws, employee_names)

    for i, (day_key, day_title) in enumerate(zip(day_keys, day_titles + ['Woche'])):
        first_column = FIRST_DAY_COLUMN + COLUMNS_PER_DAY * i
        day_columns = [get_column_letter(first_column + offset) for offset in range(COLUMNS_PER_DAY)]
        write_day(ws, day_columns, day_title, week[day_key], employee_names)

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    return output


def set_borders(ws, columns, end_row):
    # A line right of every column, a box around the header row and a line below the last employee
    for row in range(1, end_row):
        for column in columns:
            ws[f'{column}{row}'].border = Border(right=THIN)

    for column in columns:
        ws[f'{column}{HEADER_ROW}'].border = Border(top=THIN, right=THIN, bottom=THIN, left=THIN)
        ws[f'{column}{end_row}'].border = Border(top=THIN)


def write_employee_column(ws, employee_names):
    ws[f'A{HEADER_ROW}'] = 'Mitarbeiter'
    ws[f'A{HEADER_ROW}'].font = Font(bold=True)

    for row, employee_name in enumerate(employee_names, start=EMPLOYEE_START_ROW):
        ws[f'A{row}'] = employee_name


def write_day(ws, day_columns, day_title, day, employee_names):
    metadata = day['metadata']
    write_day_header(ws, day_columns, day_title, metadata['total_tip'], metadata['total_hours'])

    for row, employee_name in enumerate(employee_names, start=EMPLOYEE_START_ROW):
        employee = day['employees'][employee_name]
        write_day_row(ws, day_columns, row, employee['hours'], employee['tip'])


def write_day_header(ws, day_columns, day_title, total_tip, total_hours):
    col_1, col_2, col_3 = day_columns

    ws.merge_cells(f'{col_1}1:{col_3}1')
    ws[f'{col_1}1'] = day_title
    ws[f'{col_1}1'].font = Font(size=13, bold=True)
    ws[f'{col_1}1'].alignment = Alignment(horizontal='center', vertical='center')

    ws.merge_cells(f'{col_1}2:{col_2}2')
    ws[f'{col_1}2'] = 'Trinkgeld (gesamt)'
    ws[f'{col_3}2'] = total_tip
    ws[f'{col_3}2'].number_format = EURO_FORMAT

    ws.merge_cells(f'{col_1}3:{col_2}3')
    ws[f'{col_1}3'] = 'Stunden (gesamt)'
    ws[f'{col_3}3'] = round(total_hours, 2)
    ws[f'{col_3}3'].number_format = HOURS_FORMAT
    ws[f'{col_3}3'].alignment = Alignment(horizontal='right')

    ws.merge_cells(f'{col_1}4:{col_2}4')
    ws[f'{col_1}4'] = 'Trinkgeld pro Stunde'
    ws[f'{col_3}4'] = round(tip_per_hour(total_tip, total_hours), 2)
    ws[f'{col_3}4'].number_format = EURO_FORMAT
    ws[f'{col_3}4'].alignment = Alignment(horizontal='right')

    for column, title in zip(day_columns, ['Stunden', 'Stunden (Dezimal)', 'Trinkgeld']):
        ws[f'{column}{HEADER_ROW}'] = title
        ws[f'{column}{HEADER_ROW}'].font = Font(bold=True)


def write_day_row(ws, day_columns, row, hours, tip):
    # Days without worked hours stay empty
    if hours == 0:
        return

    col_1, col_2, col_3 = day_columns

    ws[f'{col_1}{row}'] = hours_from_decimal(hours)
    ws[f'{col_1}{row}'].alignment = Alignment(horizontal='right')
    ws[f'{col_2}{row}'] = round(hours, 2)
    ws[f'{col_2}{row}'].number_format = HOURS_FORMAT
    ws[f'{col_3}{row}'] = tip
    ws[f'{col_3}{row}'].number_format = EURO_FORMAT
