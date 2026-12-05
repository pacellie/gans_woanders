"""The data model for a week of tips.

A week is a dict keyed by day ('Mo' … 'So', plus 'We' for the whole-week summary):

    {
        'Mo': {
            'metadata': {'total_tip': 123, 'total_hours': 3},
            'employees': {'Anna': {'hours': 3, 'tip': 123}},
        },
        ...
        'We': {...},
    }
"""

days = ['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So']
day_titles = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag']


def create_metadata(total_daily_tip):
    return {
        'total_tip': total_daily_tip,
        'total_hours': 0
    }


def create_employees(employee_names):
    return {
        employee_name: {
            'hours': 0,
            'tip': 0
        } for employee_name in employee_names
    }


def create_day(total_daily_tip, employee_names):
    return {
        'metadata': create_metadata(total_daily_tip),
        'employees': create_employees(employee_names)
    }


def create_week(total_daily_tips, employee_names):
    week = { day: create_day(total_daily_tips[day], employee_names) for day in days }
    week['We'] = create_day(sum(total_daily_tips.values()), employee_names)
    return week
