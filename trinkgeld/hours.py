"""Conversion between 'HH:MM' strings and decimal hours."""

from __future__ import annotations


def hours_from_decimal(decimal: float) -> str:
    """Format decimal hours as 'HH:MM', e.g. 5.75 -> '05:45' (rounded to the nearest minute)."""
    hours, minutes = divmod(round(decimal * 60), 60)
    return f"{hours:02}:{minutes:02}"


def decimal_from_hours(hours: str) -> float:
    """Parse 'HH:MM' into decimal hours, e.g. '05:45' -> 5.75. Hours may exceed 24, e.g. '39:32'.

    The result is not rounded: rounding here would add up over many shifts (3 x '00:20' would give
    0.99 instead of 1.0 hours). Round only for display.
    """
    whole_hours, minutes = map(int, hours.split(':'))
    return whole_hours + (minutes / 60)
