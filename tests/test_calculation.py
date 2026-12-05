import random

from helpers import cents, tips
from trinkgeld.calculation import calculate_tip_week, get_undistributed_tip_days, split_tip
from trinkgeld.week import days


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


# Whole week

def test_employee_names_are_sorted():
    _, employee_names = calculate_tip_week({'Ben': {}, 'Anna': {}}, tips())
    assert employee_names == ['Anna', 'Ben']


def test_hours_are_summed_per_day_and_week():
    worked_hours = {'Anna': {'Mo': 6, 'Di': 4}, 'Ben': {'Mo': 2}}
    week, _ = calculate_tip_week(worked_hours, tips(Mo=80, Di=10))

    assert week['Mo']['metadata']['total_hours'] == 8
    assert week['Di']['metadata']['total_hours'] == 4
    assert week['We']['metadata']['total_hours'] == 12
    assert week['We']['employees']['Anna'] == {'hours': 10, 'tip': 70}
    assert week['We']['employees']['Ben'] == {'hours': 2, 'tip': 20}


def test_payouts_add_up_per_day_and_week():
    rng = random.Random(7)
    worked_hours = {
        f'Employee {i}': {day: rng.randint(120, 600) / 60 for day in days if rng.random() < 0.7}
        for i in range(12)
    }
    daily_tips = tips(Mo=16.1, Di=14.2, Mi=12, Do=1.5, Fr=4, Sa=3.8, So=8)
    week, _ = calculate_tip_week(worked_hours, daily_tips)

    for day in days:
        paid = sum(cents(e['tip']) for e in week[day]['employees'].values())
        assert paid == cents(daily_tips[day]), day

    paid_week = sum(cents(e['tip']) for e in week['We']['employees'].values())
    assert paid_week == cents(sum(daily_tips.values()))


def test_employee_without_worked_hours_gets_nothing():
    worked_hours = {'Anna': {day: 6 for day in days}, 'Sick': {}}
    week, _ = calculate_tip_week(worked_hours, tips(**{day: 10 for day in days}))
    assert week['We']['employees']['Sick'] == {'hours': 0, 'tip': 0}
    assert week['We']['employees']['Anna']['tip'] == 70


def test_closed_day_with_tips_is_reported():
    week, _ = calculate_tip_week({'Anna': {'Di': 5}}, tips(Mo=20, Di=10))
    assert get_undistributed_tip_days(week) == ['Montag']
    assert week['Mo']['employees']['Anna']['tip'] == 0


def test_closed_day_without_tips_is_not_reported():
    week, _ = calculate_tip_week({'Anna': {'Di': 5}}, tips(Di=10))
    assert get_undistributed_tip_days(week) == []
