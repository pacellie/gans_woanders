"""Splitting the daily tips among employees and summarising the week."""

from trinkgeld.week import create_week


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


def calculate_tip_week(worked_hours, total_daily_tips):
    """Build the week from worked hours ({employee: {day: hours}}) and daily tips ({day: tip}), and split the tips."""
    week = create_week(total_daily_tips, sorted(worked_hours))

    for employee_name, hours_by_day in worked_hours.items():
        for day, hours in hours_by_day.items():
            week.days[day].employees[employee_name].hours += hours

    for day in week.days.values():
        hours_by_employee = { employee_name: employee.hours for employee_name, employee in day.employees.items() }
        tips = split_tip(day.total_tip, hours_by_employee)

        for employee_name, employee in day.employees.items():
            employee.tip = tips[employee_name]

    return week


def get_undistributed_tip_days(week):
    """Titles of the days with tips but without any worked hours: their tips cannot be split."""
    return [day.title for day in week.days.values() if day.has_undistributed_tip]
