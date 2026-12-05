"""Conversion between 'HH:MM' strings and decimal hours."""


def hours_from_decimal(decimal):
    hours, minutes = divmod(round(decimal * 60), 60)
    return f"{hours:02}:{minutes:02}"


def decimal_from_hours(hours):
    hours, minutes = map(int, hours.split(':'))
    return hours + (minutes / 60)
