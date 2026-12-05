from datetime import date

import pytest

from trinkgeld.week import Day, EmployeeDay, days, sum_days, to_day_key, week_label


@pytest.mark.parametrize('day', days)
def test_to_day_key_accepts_day_keys(day):
    assert to_day_key(day) == day


@pytest.mark.parametrize('text', ['MO', 'We', 'Montag', '', '16'])
def test_to_day_key_rejects_other_text(text):
    with pytest.raises(ValueError, match='Unbekannter Wochentag'):
        to_day_key(text)


def test_week_label_has_calendar_week_and_dates():
    assert week_label(date(2026, 11, 16)) == 'KW 47 (16.11.-22.11.2026)'
    assert week_label(date(2026, 12, 28)) == 'KW 53 (28.12.-03.01.2027)'  # a week across New Year


def test_week_label_is_a_valid_sheet_name():
    label = week_label(date(2026, 11, 16))
    assert len(label) <= 31
    assert not set(label) & set(':\\/?*[]')


def test_sum_days_counts_missing_employees_as_zero():
    monday = Day('Montag', 10, {'Anna': EmployeeDay(2, 10)})
    tuesday = Day('Dienstag', 5, {'Anna': EmployeeDay(1, 2.5), 'Ben': EmployeeDay(1, 2.5)})

    total = sum_days('Summe', [monday, tuesday], ['Anna', 'Ben', 'Cem'])

    assert total.title == 'Summe'
    assert total.total_tip == 15
    assert total.employees == {
        'Anna': EmployeeDay(3, 12.5),
        'Ben': EmployeeDay(1, 2.5),
        'Cem': EmployeeDay(0, 0),
    }
