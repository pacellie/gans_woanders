"""Splitting the daily tips among employees."""

from __future__ import annotations

from datetime import date

from trinkgeld.week import DailyTips, EmployeeName, Week, WorkedHours, create_week


def split_tip(total_tip: float, hours_by_employee: dict[EmployeeName, float]) -> dict[EmployeeName, float]:
    """Split a day's tip among employees in proportion to their worked hours.

    Works in whole cents: everyone is rounded down, then the leftover cents go to the
    employees with the largest remainders, so the shares always add up exactly to total_tip.

    Args:
        total_tip: The day's total tip in euros, e.g. 16.10.
        hours_by_employee: Worked hours per employee, e.g. {'Anna': 6.5, 'Ben': 0}.

    Returns:
        The tip per employee in euros, e.g. {'Anna': 16.10, 'Ben': 0.0}. Everyone gets 0
        if nobody worked.
    """
    total_hours = sum(hours_by_employee.values())
    if total_hours == 0:
        return { employee_name: 0.0 for employee_name in hours_by_employee }

    total_cents = round(total_tip * 100)
    exact_cents = { employee_name: total_cents * hours / total_hours for employee_name, hours in hours_by_employee.items() }
    cents = { employee_name: int(exact) for employee_name, exact in exact_cents.items() }

    leftover_cents = total_cents - sum(cents.values())
    by_remainder = sorted(exact_cents, key=lambda employee_name: exact_cents[employee_name] - cents[employee_name], reverse=True)
    for employee_name in by_remainder[:leftover_cents]:
        cents[employee_name] += 1

    return { employee_name: c / 100 for employee_name, c in cents.items() }


def calculate_tip_week(worked_hours: WorkedHours, total_daily_tips: DailyTips, start: date) -> Week:
    """Build the week from the worked hours and split each day's tip among the employees who worked that day.

    Args:
        worked_hours: Worked hours per employee and day, as returned by timesheet.read_worked_hours,
            e.g. {'Anna': {'Mo': 6.0}, 'Ben': {}}.
        total_daily_tips: The tip per day in euros, for every day 'Mo' … 'So', e.g. {'Mo': 16.1, 'Di': 0, …}.
        start: The week's Monday, as returned by timesheet.read_week_start.

    Returns:
        The week with hours and tips per employee and day; Week.total has the whole week.
    """
    week = create_week(total_daily_tips, sorted(worked_hours), start)

    for employee_name, hours_by_day in worked_hours.items():
        for day_key, hours in hours_by_day.items():
            week.days[day_key].employees[employee_name].hours += hours

    for day in week.days.values():
        hours_by_employee = { employee_name: employee.hours for employee_name, employee in day.employees.items() }
        tips = split_tip(day.total_tip, hours_by_employee)

        for employee_name, employee in day.employees.items():
            employee.tip = tips[employee_name]

    return week


def get_undistributed_tip_days(week: Week) -> list[str]:
    """List the days with tips but without any worked hours, e.g. ['Montag'].

    Nobody can get these tips, so the UI warns about them instead of dropping them silently.
    """
    return [day.title for day in week.days.values() if day.has_undistributed_tip]
