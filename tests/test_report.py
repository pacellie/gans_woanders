import openpyxl

from helpers import tips
from trinkgeld.calculation import calculate_tip_week
from trinkgeld.report import calculate_output_excel

EURO = '"€"#,##0.00'


def render(worked_hours, daily_tips):
    week, employee_names = calculate_tip_week(worked_hours, daily_tips)
    return openpyxl.load_workbook(calculate_output_excel(week, employee_names)).active


def test_report_day_header():
    ws = render({'Anna': {'Mo': 2}, 'Ben': {'Mo': 1}}, tips(Mo=10))

    assert ws['B1'].value == 'Montag'
    assert (ws['D2'].value, ws['D2'].number_format) == (10, EURO)
    assert (ws['D3'].value, ws['D3'].number_format) == (3, '0.00')
    assert (ws['D4'].value, ws['D4'].number_format) == (3.33, EURO)  # 10 / 3, rounded
    assert ws['W1'].value == 'Woche'
    assert ws['Y2'].value == 10


def test_report_employee_rows():
    ws = render({'Anna': {'Mo': 2 + 20 / 60}, 'Ben': {'Di': 1}}, tips(Mo=10, Di=5))

    assert [ws['A6'].value, ws['A7'].value] == ['Anna', 'Ben']
    # Anna, Monday: HH:MM, decimal hours rounded to 2 places, tip in euros
    assert ws['B6'].value == '02:20'
    assert (ws['C6'].value, ws['C6'].number_format) == (2.33, '0.00')
    assert (ws['D6'].value, ws['D6'].number_format) == (10, EURO)
    # Ben did not work on Monday: cells stay empty
    assert [ws['B7'].value, ws['C7'].value, ws['D7'].value] == [None, None, None]
    # Week column
    assert [ws['W6'].value, ws['Y6'].value] == ['02:20', 10]
    assert [ws['W7'].value, ws['Y7'].value] == ['01:00', 5]


def test_report_with_closed_day():
    ws = render({'Anna': {'Di': 5}}, tips(Mo=20, Di=10))
    assert (ws['D3'].value, ws['D4'].value) == (0, 0)
    assert ws['D6'].value is None
