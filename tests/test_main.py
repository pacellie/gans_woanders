import random
from io import BytesIO

import openpyxl
import pandas as pd
import pytest

from trinkgeld.calculation import calculate_tip_week, get_undistributed_tip_days, split_tip
from trinkgeld.hours import decimal_from_hours, hours_from_decimal
from trinkgeld.report import calculate_output_excel
from trinkgeld.timesheet import read_worked_hours
from trinkgeld.week import days


def cents(amount):
    return round(amount * 100)


def tips(**per_day):
    """Daily tips, 0 for every day not given: tips(Mo=10, Di=5)."""
    return {day: float(per_day.get(day, 0)) for day in days}


# Fake timesheet in the layout of the time-tracking export

DAY_DATES = {
    'Mo': 'Mo 16.11.2026', 'Di': 'Di 17.11.2026', 'Mi': 'Mi 18.11.2026', 'Do': 'Do 19.11.2026',
    'Fr': 'Fr 20.11.2026', 'Sa': 'Sa 21.11.2026', 'So': 'So 22.11.2026',
}


def make_timesheet(employees):
    """employees: {name: [(day, typ, duration 'HH:MM'), ...]} -> pd.ExcelFile

    Mirrors the real export: an 'Übersicht' sheet, then one sheet per employee with a few
    metadata rows, a header row starting with 'Tag', one row per entry and a 'Summe:' row.
    """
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
        ws.append(['Abrechnungszeitraum:', '16.11.2026 - 22.11.2026'])
        ws.append(['Exportdatum:', '25.11.2026 - 20:27'])
        ws.append(['Personalnummer:', 1])
        ws.append([])
        ws.append(['Tag', 'Typ', 'Startzeit', 'Endzeit', 'Pause (min)', 'Dauer netto (h)'])
        for day, typ, duration in entries:
            if typ == 'A':
                ws.append([DAY_DATES[day], typ, '17:00', '23:00', 30, duration])
            else:
                # absences have 00:00 as start and end time, not an empty cell
                ws.append([DAY_DATES[day], typ, '00:00', '00:00', '-', duration])
        ws.append(['Summe:', None, None, None, '30 min', '99:99'])

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return pd.ExcelFile(output)


# split_tip

def test_split_tip_is_proportional_to_hours():
    assert split_tip(8, {'Anna': 2, 'Ben': 6}) == {'Anna': 2.0, 'Ben': 6.0}


def test_split_tip_gives_leftover_cent_to_largest_remainder():
    shares = split_tip(10, {'Anna': 1, 'Ben': 1, 'Cem': 1})
    assert sorted(shares.values()) == [3.33, 3.33, 3.34]

    shares = split_tip(1, {'Anna': 1, 'Ben': 2})  # exact: 0.333 / 0.667
    assert shares == {'Anna': 0.33, 'Ben': 0.67}


def test_split_tip_always_adds_up_to_total():
    rng = random.Random(42)
    for _ in range(2000):
        total = round(rng.uniform(0, 500), 2)
        hours = {f'E{i}': rng.choice([0, rng.randint(1, 600) / 60]) for i in range(rng.randint(1, 25))}
        if sum(hours.values()) == 0:
            continue
        shares = split_tip(total, hours)
        assert sum(cents(share) for share in shares.values()) == cents(total)
        assert all(share >= 0 for share in shares.values())


def test_split_tip_gives_nothing_to_employee_without_hours():
    assert split_tip(10, {'Anna': 4, 'Ben': 0}) == {'Anna': 10.0, 'Ben': 0.0}


def test_split_tip_without_hours_gives_nobody_anything():
    assert split_tip(25, {'Anna': 0, 'Ben': 0}) == {'Anna': 0, 'Ben': 0}


def test_split_tip_without_tip_gives_nobody_anything():
    assert split_tip(0, {'Anna': 3, 'Ben': 5}) == {'Anna': 0.0, 'Ben': 0.0}


# Hour conversion

@pytest.mark.parametrize('minutes', range(60))
def test_hours_round_trip(minutes):
    text = f'07:{minutes:02}'
    assert hours_from_decimal(decimal_from_hours(text)) == text


def test_hours_above_24():
    assert decimal_from_hours('39:32') == pytest.approx(39 + 32 / 60)
    assert hours_from_decimal(decimal_from_hours('39:32')) == '39:32'


def test_summed_hours_are_not_a_minute_short():
    total = sum(decimal_from_hours('00:20') for _ in range(3))
    assert hours_from_decimal(total) == '01:00'


# Reading the timesheet

def test_only_worked_shifts_count():
    xl = make_timesheet({
        'Anna': [('Mo', 'A', '06:00')],
        'Ben': [('Mo', 'A', '02:00')],
        'Sick': [('Mo', 'K (b)', '08:00'), ('Di', 'K', '00:00')],
        'Vacation': [('Mo', 'U (b)', '08:00'), ('Di', 'U', '00:00')],
    })
    week, _ = calculate_tip_week(read_worked_hours(xl), tips(Mo=80, Di=10))

    assert week['Mo']['metadata']['total_hours'] == 8
    for name in ['Sick', 'Vacation']:
        assert week['Mo']['employees'][name] == {'hours': 0, 'tip': 0}
        assert week['We']['employees'][name] == {'hours': 0, 'tip': 0}
    assert week['Mo']['employees']['Anna']['tip'] == 60
    assert week['Mo']['employees']['Ben']['tip'] == 20


def test_overview_sheet_is_not_an_employee_and_names_are_sorted():
    xl = make_timesheet({'Ben': [('Mo', 'A', '01:00')], 'Anna': [('Mo', 'A', '01:00')]})
    _, employee_names = calculate_tip_week(read_worked_hours(xl), tips())
    assert employee_names == ['Anna', 'Ben']


def test_two_shifts_on_one_day_are_added():
    xl = make_timesheet({'Anna': [('Fr', 'A', '03:30'), ('Fr', 'A', '02:15')]})
    week, _ = calculate_tip_week(read_worked_hours(xl), tips(Fr=10))
    assert hours_from_decimal(week['Fr']['employees']['Anna']['hours']) == '05:45'


def test_entries_land_on_their_weekday():
    xl = make_timesheet({'Anna': [(day, 'A', f'0{i + 1}:00') for i, day in enumerate(days)]})
    week, _ = calculate_tip_week(read_worked_hours(xl), tips())
    for i, day in enumerate(days):
        assert week[day]['employees']['Anna']['hours'] == i + 1
    assert week['We']['employees']['Anna']['hours'] == sum(range(1, 8))


# Whole week

def make_busy_week():
    rng = random.Random(7)
    return make_timesheet({
        f'Employee {i}': [
            (day, 'A', f'{rng.randint(2, 9):02}:{rng.randint(0, 59):02}')
            for day in days if rng.random() < 0.7
        ] + [('Mi', 'K (b)', '08:00')]
        for i in range(12)
    })


def test_payouts_add_up_per_day_and_week():
    daily_tips = tips(Mo=16.1, Di=14.2, Mi=12, Do=1.5, Fr=4, Sa=3.8, So=8)
    week, _ = calculate_tip_week(read_worked_hours(make_busy_week()), daily_tips)

    for day in days:
        paid = sum(cents(e['tip']) for e in week[day]['employees'].values())
        assert paid == cents(daily_tips[day]), day

    paid_week = sum(cents(e['tip']) for e in week['We']['employees'].values())
    assert paid_week == cents(sum(daily_tips.values()))


def test_employee_sick_all_week_gets_nothing():
    xl = make_timesheet({
        'Anna': [(day, 'A', '06:00') for day in days],
        'Sick': [(day, 'K (b)', '08:00') for day in days],
    })
    week, _ = calculate_tip_week(read_worked_hours(xl), tips(**{day: 10 for day in days}))
    assert week['We']['employees']['Sick'] == {'hours': 0, 'tip': 0}
    assert week['We']['employees']['Anna']['tip'] == 70


def test_closed_day_with_tips_is_reported_and_does_not_crash():
    xl = make_timesheet({'Anna': [('Di', 'A', '05:00')]})
    week, employee_names = calculate_tip_week(read_worked_hours(xl), tips(Mo=20, Di=10))

    assert get_undistributed_tip_days(week) == ['Montag']
    assert week['Mo']['employees']['Anna']['tip'] == 0
    calculate_output_excel(week, employee_names)


def test_closed_day_without_tips_is_not_reported():
    xl = make_timesheet({'Anna': [('Di', 'A', '05:00')]})
    week, _ = calculate_tip_week(read_worked_hours(xl), tips(Di=10))
    assert get_undistributed_tip_days(week) == []


# Excel report

EURO = '"€"#,##0.00'


def render(employees, daily_tips):
    week, employee_names = calculate_tip_week(read_worked_hours(make_timesheet(employees)), daily_tips)
    return openpyxl.load_workbook(calculate_output_excel(week, employee_names)).active


def test_report_day_header():
    ws = render({'Anna': [('Mo', 'A', '02:00')], 'Ben': [('Mo', 'A', '01:00')]}, tips(Mo=10))

    assert ws['B1'].value == 'Montag'
    assert (ws['D2'].value, ws['D2'].number_format) == (10, EURO)
    assert (ws['D3'].value, ws['D3'].number_format) == (3, '0.00')
    assert (ws['D4'].value, ws['D4'].number_format) == (3.33, EURO)  # 10 / 3, rounded
    assert ws['W1'].value == 'Woche'
    assert ws['Y2'].value == 10


def test_report_employee_rows():
    ws = render({'Anna': [('Mo', 'A', '02:20')], 'Ben': [('Di', 'A', '01:00')]}, tips(Mo=10, Di=5))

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
