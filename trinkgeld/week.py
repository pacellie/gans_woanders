"""The data model for a week of tips."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal, get_args

# Types for the domain. They are used in signatures across the package, so a dict's meaning is visible from its type.
DayKey = Literal['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So']
EmployeeName = str
DailyTips = dict[DayKey, float]  # the tip per day in euros, e.g. {'Mo': 16.1, 'Di': 0, …}
HoursByDay = dict[DayKey, float]  # one employee's worked hours per day, e.g. {'Mo': 6.0, 'Fr': 5.75}
WorkedHours = dict[EmployeeName, HoursByDay]  # worked hours per employee and day, e.g. {'Anna': {'Mo': 6.0}, 'Ben': {}}

days: list[DayKey] = list(get_args(DayKey))
day_titles = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag']


def to_day_key(text: str) -> DayKey:
    """Check that text is a day key ('Mo' … 'So') and return it typed as DayKey.

    Raises:
        ValueError: If text isn't a day key.
    """
    # Returning the matching element of days (rather than casting text) types it as DayKey on every mypy version;
    # newer ones narrow `text in days` themselves and flag a cast as redundant.
    for day in days:
        if day == text:
            return day
    raise ValueError(f"Unbekannter Wochentag '{text}', erwartet: {', '.join(days)}")


@dataclass
class EmployeeDay:
    """One employee's worked hours (decimal) and tip (euros) on one day, or in the whole week."""
    hours: float = 0
    tip: float = 0


@dataclass
class Day:
    """One day of the week (or the whole week): its total tip and every employee's hours and tip."""
    title: str  # 'Montag', … or 'Woche' for the week total
    total_tip: float
    employees: dict[EmployeeName, EmployeeDay] = field(default_factory=dict)

    @property
    def total_hours(self) -> float:
        """Hours worked by all employees together."""
        return sum(employee.hours for employee in self.employees.values())

    @property
    def tip_per_hour(self) -> float:
        """Total tip divided by total hours, or 0 if nobody worked."""
        total_hours = self.total_hours
        if total_hours == 0:
            return 0
        return self.total_tip / total_hours

    @property
    def has_undistributed_tip(self) -> bool:
        """Whether tips were entered although nobody worked, so they can't be split.

        Nobody gets such tips, so they are reported to the user (see calculation.get_undistributed_tip_days)
        instead of disappearing silently.
        """
        return self.total_tip > 0 and self.total_hours == 0


@dataclass
class Week:
    """A week of tips: the days 'Mo' … 'So', each with an EmployeeDay for every employee."""
    employee_names: list[EmployeeName]  # sorted
    days: dict[DayKey, Day]

    @property
    def total(self) -> Day:
        """The whole week as one Day titled 'Woche', with tips and hours summed per employee."""
        return Day(
            title='Woche',
            total_tip=sum(day.total_tip for day in self.days.values()),
            employees={
                employee_name: EmployeeDay(
                    hours=sum(day.employees[employee_name].hours for day in self.days.values()),
                    tip=round(sum(day.employees[employee_name].tip for day in self.days.values()), 2),
                )
                for employee_name in self.employee_names
            },
        )


def create_week(total_daily_tips: DailyTips, employee_names: list[EmployeeName]) -> Week:
    """Create a week with the given daily tips and no worked hours yet.

    Args:
        total_daily_tips: The tip per day in euros, for every day 'Mo' … 'So'.
        employee_names: All employees; each day gets an empty EmployeeDay for each of them.

    Returns:
        The empty week.
    """
    return Week(
        employee_names=list(employee_names),
        days={
            day: Day(
                title=title,
                total_tip=total_daily_tips[day],
                employees={employee_name: EmployeeDay() for employee_name in employee_names},
            )
            for day, title in zip(days, day_titles)
        },
    )
