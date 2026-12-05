"""Writing the weekly tip report as an Excel file."""

import string
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side

from trinkgeld.calculation import tip_per_hour
from trinkgeld.hours import hours_from_decimal
from trinkgeld.week import day_titles, days


def calculate_output_excel(week, employee_names):
    wb = Workbook()
    ws = wb.active

    cols = list(string.ascii_uppercase) + [f'{letter}{next_letter}' for letter in string.ascii_uppercase for next_letter in string.ascii_uppercase[:1]]
    column_width = 20
    employee_start_row = 6

    def set_column_width(col_width, cols):
        for col in cols:
            ws.column_dimensions[col].width = col_width

    def set_borders(until_row, cols):
        border_style_right = Border(
            right=Side(border_style='thin', color='000000')
        )

        for row in range(1, until_row):
            for col in cols:
                ws[f'{col}{row}'].border = border_style_right

        border_style_all = Border(
            top=Side(border_style='thin', color='000000'),
            right=Side(border_style='thin', color='000000'),
            bottom=Side(border_style='thin', color='000000'),
            left=Side(border_style='thin', color='000000'),
        )

        for col in cols:
            ws[f'{col}5'].border = border_style_all

        border_style_top = Border(
            top=Side(border_style='thin', color='000000')
        )

        for col in cols:
            ws[f'{col}{until_row}'].border = border_style_top

    def write_employee_col(employee_names):
        ws['A5'] = 'Mitarbeiter'
        ws['A5'].font = Font(bold=True)

        for row, employee_name in enumerate(employee_names, start=employee_start_row):
            ws[f'A{row}'] = employee_name

    def write_day_header(col, day, total_tip, total_hours, total_tip_per_hour):
        col_index = cols.index(col)
        col_1 = cols[col_index]
        col_2 = cols[col_index+1]
        col_3 = cols[col_index+2]

        ws.merge_cells(f'{col_1}1:{col_3}1')
        ws[f'{col_1}1'] = day
        ws[f'{col_1}1'].font = Font(size=13, bold=True)
        ws[f'{col_1}1'].alignment = Alignment(horizontal='center', vertical='center')

        ws.merge_cells(f'{col_1}2:{col_2}2')
        ws[f'{col_1}2'] = 'Trinkgeld (gesamt)'
        ws[f'{col_3}2'] = total_tip
        ws[f'{col_3}2'].number_format = '"€"#,##0.00'

        ws.merge_cells(f'{col_1}3:{col_2}3')
        ws[f'{col_1}3'] = 'Stunden (gesamt)'
        ws[f'{col_3}3'] = round(total_hours, 2)
        ws[f'{col_3}3'].number_format = '0.00'
        ws[f'{col_3}3'].alignment = Alignment(horizontal='right')

        ws.merge_cells(f'{col_1}4:{col_2}4')
        ws[f'{col_1}4'] = 'Trinkgeld pro Stunde'
        ws[f'{col_3}4'] = round(total_tip_per_hour, 2)
        ws[f'{col_3}4'].number_format = '"€"#,##0.00'
        ws[f'{col_3}4'].alignment = Alignment(horizontal='right')

        ws[f'{col_1}5'] = 'Stunden'
        ws[f'{col_1}5'].font = Font(bold=True)

        ws[f'{col_2}5'] = 'Stunden (Dezimal)'
        ws[f'{col_2}5'].font = Font(bold=True)

        ws[f'{col_3}5'] = 'Trinkgeld'
        ws[f'{col_3}5'].font = Font(bold=True)

    def write_day_row(col, row, hours, hours_decimal, tip):
        if (hours_decimal == 0):
            return

        col_index = cols.index(col)
        col_1 = cols[col_index]
        col_2 = cols[col_index+1]
        col_3 = cols[col_index+2]

        ws[f'{col_1}{row}'] = hours
        ws[f'{col_1}{row}'].alignment = Alignment(horizontal='right')
        ws[f'{col_2}{row}'] = round(hours_decimal, 2)
        ws[f'{col_2}{row}'].number_format = '0.00'
        ws[f'{col_3}{row}'] = tip
        ws[f'{col_3}{row}'].number_format = '"€"#,##0.00'

    def write_day_col(day_key, day_title, col, week, employee_names):
        day = week[day_key]
        metadata = day['metadata']
        employees = day['employees']

        write_day_header(col, day_title, metadata['total_tip'], metadata['total_hours'], tip_per_hour(metadata['total_tip'], metadata['total_hours']))

        for row, employee_name in enumerate(employee_names, start=6):
            employee = employees[employee_name]
            hours_decimal = employee['hours']
            hours = hours_from_decimal(hours_decimal)
            tip = employee['tip']
            write_day_row(col, row, hours, hours_decimal, tip)

    def write_week(week, employee_names):
        for day_key, day_title, col in zip(days + ['We'], day_titles + ['Woche'], ['B', 'E', 'H', 'K', 'N', 'Q', 'T', 'W']):
            write_day_col(day_key, day_title, col, week, employee_names)

    set_column_width(column_width, cols[:cols.index('Z')])
    set_borders(len(employee_names) + 6, cols[:cols.index('Z')])
    write_employee_col(employee_names)
    write_week(week, employee_names)

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    return output
