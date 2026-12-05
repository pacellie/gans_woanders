import pytest

from trinkgeld.hours import decimal_from_hours, hours_from_decimal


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
