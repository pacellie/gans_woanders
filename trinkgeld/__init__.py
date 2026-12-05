"""Tip calculator: splits a restaurant's daily tips among employees by worked hours.

The flow has three steps, one module each:

1. timesheet: read the timesheet export into worked hours per employee and day.
2. calculation: build the Week (see week) and split each day's tip by those hours.
3. report: write the Week as an Excel report.
"""
