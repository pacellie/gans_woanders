"""Splitting the daily tips among employees and summarising the week."""

from trinkgeld.week import create_week, day_titles, days


def tip_per_hour(tip, hours):
    if hours == 0:
        return 0
    return tip / hours


def split_tip(total_tip, hours_by_employee):
    # Split total_tip proportionally to hours, in whole cents, so that the shares add up exactly to total_tip
    # (largest remainder method: round everyone down, then give the leftover cents to the largest remainders)
    total_hours = sum(hours_by_employee.values())
    if total_hours == 0:
        return { employee_name: 0 for employee_name in hours_by_employee }

    total_cents = round(total_tip * 100)
    exact_cents = { employee_name: total_cents * hours / total_hours for employee_name, hours in hours_by_employee.items() }
    cents = { employee_name: int(exact) for employee_name, exact in exact_cents.items() }

    leftover_cents = total_cents - sum(cents.values())
    by_remainder = sorted(exact_cents, key=lambda employee_name: exact_cents[employee_name] - cents[employee_name], reverse=True)
    for employee_name in by_remainder[:leftover_cents]:
        cents[employee_name] += 1

    return { employee_name: c / 100 for employee_name, c in cents.items() }


def calculate_tips(week):
    for day_name in days:
        day = week[day_name]
        employees = day['employees']

        hours_by_employee = { employee_name: employee['hours'] for employee_name, employee in employees.items() }
        tips = split_tip(day['metadata']['total_tip'], hours_by_employee)

        for employee_name, employee in employees.items():
            employee['tip'] = tips[employee_name]


def calculate_summary(week):
    we = week['We']

    for day in days:
        we['metadata']['total_hours'] += week[day]['metadata']['total_hours']
        for employee_name, hours_tip in week[day]['employees'].items():
            we['employees'][employee_name]['hours'] += hours_tip['hours']
            we['employees'][employee_name]['tip'] += hours_tip['tip']

    for employee in we['employees'].values():
        employee['tip'] = round(employee['tip'], 2)


def get_undistributed_tip_days(week):
    """Days with tips but without any worked hours: their tips cannot be split."""
    return [
        day_title for day, day_title in zip(days, day_titles)
        if week[day]['metadata']['total_tip'] > 0 and week[day]['metadata']['total_hours'] == 0
    ]


def calculate_tip_week(worked_hours, total_daily_tips):
    """Build the week from worked hours ({employee: {day: hours}}) and daily tips ({day: tip}), and split the tips.

    Returns the week and the sorted employee names.
    """
    employee_names = sorted(worked_hours)
    week = create_week(total_daily_tips, employee_names)

    for employee_name, hours_by_day in worked_hours.items():
        for day, hours in hours_by_day.items():
            week[day]['metadata']['total_hours'] += hours
            week[day]['employees'][employee_name]['hours'] += hours

    calculate_tips(week)
    calculate_summary(week)

    return week, employee_names
