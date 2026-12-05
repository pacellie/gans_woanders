"""The data model for a week of tips."""

from dataclasses import dataclass, field

days = ['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So']
day_titles = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag']


@dataclass
class EmployeeDay:
    """One employee's worked hours and tip on one day (or in the whole week)."""
    hours: float = 0
    tip: float = 0


@dataclass
class Day:
    title: str  # 'Montag', … or 'Woche' for the week total
    total_tip: float
    employees: dict = field(default_factory=dict)  # employee name -> EmployeeDay

    @property
    def total_hours(self):
        return sum(employee.hours for employee in self.employees.values())

    @property
    def tip_per_hour(self):
        total_hours = self.total_hours
        if total_hours == 0:
            return 0
        return self.total_tip / total_hours

    @property
    def has_undistributed_tip(self):
        """Tips were entered, but nobody worked, so they can't be split."""
        return self.total_tip > 0 and self.total_hours == 0


@dataclass
class Week:
    employee_names: list  # sorted; every day has an EmployeeDay for each of them
    days: dict  # 'Mo' … 'So' -> Day

    @property
    def total(self):
        """The whole week as one Day ('Woche'): tips and hours summed per employee."""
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


def create_week(total_daily_tips, employee_names):
    """An empty week: the daily tips ({'Mo': 12.5, …}) and no worked hours yet."""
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
