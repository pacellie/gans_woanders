from datetime import date

import pytest

from helpers import WEEK_START, make_timesheet, tips
from trinkgeld.calculation import calculate_tip_week
from trinkgeld.timesheet import read_week_start, read_worked_hours
from trinkgeld.week import EmployeeDay, days


def test_only_worked_shifts_count():
    xl = make_timesheet({
        'Anna': [('Mo', 'A', '06:00')],
        'Ben': [('Mo', 'A', '02:00')],
        'Sick': [('Mo', 'K (b)', '08:00'), ('Di', 'K', '00:00')],
        'Vacation': [('Mo', 'U (b)', '08:00'), ('Di', 'U', '00:00')],
    })
    assert read_worked_hours(xl) == {
        'Anna': {'Mo': 6},
        'Ben': {'Mo': 2},
        'Sick': {},
        'Vacation': {},
    }


def test_overview_sheet_is_not_an_employee():
    xl = make_timesheet({'Ben': [('Mo', 'A', '01:00')], 'Anna': [('Mo', 'A', '01:00')]})
    assert set(read_worked_hours(xl)) == {'Anna', 'Ben'}


def test_two_shifts_on_one_day_are_added():
    xl = make_timesheet({'Anna': [('Fr', 'A', '03:30'), ('Fr', 'A', '02:15')]})
    assert read_worked_hours(xl) == {'Anna': {'Fr': 5.75}}


def test_entries_land_on_their_weekday():
    xl = make_timesheet({'Anna': [(day, 'A', f'0{i + 1}:00') for i, day in enumerate(days)]})
    assert read_worked_hours(xl) == {'Anna': {day: i + 1 for i, day in enumerate(days)}}


def test_unexpected_day_format_fails_with_clear_message():
    xl = make_timesheet({'Anna': [('16.11.2026', 'A', '06:00')]})
    with pytest.raises(ValueError, match="Unbekannter Wochentag '16'"):
        read_worked_hours(xl)


def test_absences_earn_no_tip_end_to_end():
    xl = make_timesheet({
        'Anna': [('Mo', 'A', '06:00')],
        'Ben': [('Mo', 'A', '02:00')],
        'Sick': [('Mo', 'K (b)', '08:00')],
    })
    week = calculate_tip_week(read_worked_hours(xl), tips(Mo=80), WEEK_START)

    assert week.days['Mo'].employees['Anna'].tip == 60
    assert week.days['Mo'].employees['Ben'].tip == 20
    assert week.total.employees['Sick'] == EmployeeDay(hours=0, tip=0)


def test_week_start_is_the_monday():
    xl = make_timesheet({'Anna': [('Fr', 'A', '06:00')]}, week_start=date(2026, 11, 9))
    assert read_week_start(xl) == date(2026, 11, 9)


def test_week_start_from_absences_only():
    xl = make_timesheet({'Sick': [('Mi', 'K (b)', '08:00')]})
    assert read_week_start(xl) == WEEK_START


def test_week_start_rejects_file_with_several_weeks():
    xl = make_timesheet({
        'Anna': [('Mo', 'A', '06:00')],
        'Ben': [('Mo 23.11.2026', 'A', '06:00')],
    })
    with pytest.raises(ValueError, match='mehreren Wochen'):
        read_week_start(xl)


def test_week_start_needs_a_dated_entry():
    xl = make_timesheet({'Anna': []})
    with pytest.raises(ValueError, match='keine Einträge mit Datum'):
        read_week_start(xl)
