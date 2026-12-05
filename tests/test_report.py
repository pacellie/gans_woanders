from datetime import timedelta

import openpyxl

from helpers import WEEK_START, tips
from trinkgeld.calculation import calculate_tip_week
from trinkgeld.report import calculate_output_excel

EURO = '"€"#,##0.00'


def render(worked_hours, daily_tips):
    return openpyxl.load_workbook(calculate_output_excel([calculate_tip_week(worked_hours, daily_tips, WEEK_START)])).active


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


def load(weeks):
    return openpyxl.load_workbook(calculate_output_excel(weeks))


def test_report_for_one_week_has_only_the_week_sheet():
    wb = load([calculate_tip_week({'Anna': {'Mo': 2}}, tips(Mo=10), WEEK_START)])
    assert wb.sheetnames == ['KW 47 (16.11.-22.11.2026)']


def test_report_for_several_weeks_has_summary_first():
    week_1 = calculate_tip_week({'Anna': {'Mo': 2}, 'Ben': {'Mo': 2}}, tips(Mo=10), WEEK_START - timedelta(days=7))
    week_2 = calculate_tip_week({'Anna': {'Di': 1}, 'Cem': {'Di': 3}}, tips(Di=20), WEEK_START)

    wb = load([week_1, week_2])

    assert wb.sheetnames == ['Gesamt', 'KW 46 (09.11.-15.11.2026)', 'KW 47 (16.11.-22.11.2026)']
    ws = wb['Gesamt']
    # one block per week, then the sum of all weeks
    assert [ws['B1'].value, ws['E1'].value, ws['H1'].value] == ['KW 46 (09.11.-15.11.2026)', 'KW 47 (16.11.-22.11.2026)', 'Gesamt']
    assert [ws['D2'].value, ws['G2'].value, ws['J2'].value] == [10, 20, 30]
    assert ws['J3'].value == 8  # hours of all weeks
    # all employees of all weeks; who wasn't in a week has empty cells there
    assert [ws['A6'].value, ws['A7'].value, ws['A8'].value] == ['Anna', 'Ben', 'Cem']
    assert [ws['D6'].value, ws['G6'].value, ws['J6'].value] == [5, 5, 10]
    assert [ws['D7'].value, ws['G7'].value, ws['J7'].value] == [5, None, 5]
    assert [ws['D8'].value, ws['G8'].value, ws['J8'].value] == [None, 15, 15]
    assert ws['H6'].value == '03:00'
    # the week sheets keep their own layout and employees
    assert wb['KW 47 (16.11.-22.11.2026)']['W1'].value == 'Woche'
    assert [wb['KW 47 (16.11.-22.11.2026)']['A6'].value, wb['KW 47 (16.11.-22.11.2026)']['A7'].value] == ['Anna', 'Cem']
