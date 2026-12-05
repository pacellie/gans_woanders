import pytest

from trinkgeld.week import days, to_day_key


@pytest.mark.parametrize('day', days)
def test_to_day_key_accepts_day_keys(day):
    assert to_day_key(day) == day


@pytest.mark.parametrize('text', ['MO', 'We', 'Montag', '', '16'])
def test_to_day_key_rejects_other_text(text):
    with pytest.raises(ValueError, match='Unbekannter Wochentag'):
        to_day_key(text)
