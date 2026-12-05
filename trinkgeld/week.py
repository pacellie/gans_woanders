"""The data model for a week of tips."""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import date, timedelta
from typing import Literal, get_args

# Types for the domain. They are used in signatures across the package, so a dict's meaning is visible from its type.
DayKey = Literal['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So']
EmployeeName = str
DailyTips = dict[DayKey, float]  # the tip per day in euros, e.g. {'Mo': 16.1, 'Di': 0, …}
HoursByDay = dict[DayKey, float]  # one employee's worked hours per day, e.g. {'Mo': 6.0, 'Fr': 5.75}
WorkedHours = dict[EmployeeName, HoursByDay]  # worked hours per employee and day, e.g. {'Anna': {'Mo': 6.0}, 'Ben': {}}

days: list[DayKey] = list(get_args(DayKey))
day_titles = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag']


def week_label(start: date) -> str:
    """Name a week by its ISO calendar week and dates, e.g. 'KW 47 (16.11.-22.11.2026)'.

    The label is also the week's sheet name in the report, so it stays under Excel's 31 characters
    and avoids the characters Excel forbids there (: \\ / ? * [ ]).

    Args:
        start: The week's Monday.
    """
    end = start + timedelta(days=6)
    return f'KW {start.isocalendar()[1]:02} ({start:%d.%m.}-{end:%d.%m.%Y})'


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
    start: date  # the Monday
    employee_names: list[EmployeeName]  # sorted
    days: dict[DayKey, Day]

    @property
    def label(self) -> str:
        """The week's name in the UI and the report, e.g. 'KW 47 (16.11.-22.11.2026)'."""
        return week_label(self.start)

    @property
    def total(self) -> Day:
        """The whole week as one Day titled 'Woche', with tips and hours summed per employee."""
        return sum_days('Woche', self.days.values(), self.employee_names)


def sum_days(title: str, days_to_sum: Iterable[Day], employee_names: list[EmployeeName]) -> Day:
    """Add up several days (or weeks' totals) into one Day: total tips, and hours and tips per employee.

    An employee missing from one of the days counts as 0 hours and 0 tip there. That happens when summing
    weeks, because each week only has the employees of its own timesheet.

    Args:
        title: The title of the sum, e.g. 'Woche' or 'Gesamt'.
        days_to_sum: The days to add up.
        employee_names: The employees of the sum, in report order.
    """
    summands = list(days_to_sum)
    return Day(
        title=title,
        total_tip=sum(day.total_tip for day in summands),
        employees={
            employee_name: EmployeeDay(
                hours=sum(day.employees.get(employee_name, EmployeeDay()).hours for day in summands),
                tip=round(sum(day.employees.get(employee_name, EmployeeDay()).tip for day in summands), 2),
            )
            for employee_name in employee_names
        },
    )


def create_week(total_daily_tips: DailyTips, employee_names: list[EmployeeName], start: date) -> Week:
    """Create a week with the given daily tips and no worked hours yet.

    Args:
        total_daily_tips: The tip per day in euros, for every day 'Mo' … 'So'.
        employee_names: All employees; each day gets an empty EmployeeDay for each of them.
        start: The week's Monday.

    Returns:
        The empty week.
    """
    return Week(
        start=start,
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
