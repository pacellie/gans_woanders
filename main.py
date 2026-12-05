"""Streamlit UI of the tip calculator ("Trinkgeld Rechner").

This file is the entry point that Streamlit Cloud runs (streamlit run main.py). It only handles the UI;
the logic is in the trinkgeld package.
"""

from __future__ import annotations

from datetime import date, timedelta

import pandas as pd
import streamlit as st
from streamlit.runtime.uploaded_file_manager import UploadedFile

from trinkgeld.calculation import calculate_tip_week, get_undistributed_tip_days
from trinkgeld.report import calculate_output_excel
from trinkgeld.timesheet import read_week_start, read_worked_hours
from trinkgeld.week import DailyTips, Week, WorkedHours, days, week_label


def main() -> None:
    """Show the timesheet upload, then the tip inputs for each uploaded week, and offer the report for download.

    Streamlit reruns this on every input change, so the report is recalculated whenever the tips change.
    """
    st.title('Trinkgeld Rechner')

    st.write('Tägliche Arbeitszeiten')
    uploaded_files = st.file_uploader('Bitte Excel Datei hochladen (eine pro Woche)', type=['xls', 'xlsx'], accept_multiple_files=True)
    if not uploaded_files:
        return

    timesheets = read_timesheets(uploaded_files)

    weeks: list[Week] = []
    for start in sorted(timesheets):
        st.subheader(week_label(start))
        total_daily_tips = tip_inputs(start)
        week = calculate_tip_week(timesheets[start], total_daily_tips, start)

        undistributed_tip_days = get_undistributed_tip_days(week)
        if undistributed_tip_days:
            st.warning(f'Für folgende Tage wurde Trinkgeld eingetragen, aber niemand hat gearbeitet. Dieses Trinkgeld wird nicht verteilt: {", ".join(undistributed_tip_days)}')

        weeks.append(week)

    st.write('Trinkgeld wurde berechnet')
    st.download_button('Download', calculate_output_excel(weeks), 'trinkgeld.xlsx')


def read_timesheets(uploaded_files: list[UploadedFile]) -> dict[date, WorkedHours]:
    """Read the uploaded exports, one per week, keyed by the week's Monday.

    Stops the app with an error if a file can't be read or two files cover the same week.
    """
    timesheets: dict[date, WorkedHours] = {}
    file_names: dict[date, str] = {}
    for uploaded_file in uploaded_files:
        xl = pd.ExcelFile(uploaded_file)
        try:
            start = read_week_start(xl)
            worked_hours = read_worked_hours(xl)
        except ValueError as error:
            st.error(f'{uploaded_file.name}: {error}')
            st.stop()

        if start in timesheets:
            st.error(f'{file_names[start]} und {uploaded_file.name} enthalten beide die Woche {week_label(start)}. Bitte nur eine Datei pro Woche hochladen.')
            st.stop()

        timesheets[start] = worked_hours
        file_names[start] = uploaded_file.name

    return timesheets


def tip_inputs(start: date) -> DailyTips:
    """Show the tip inputs Mo … So of one week, labeled with their dates, and return the entered tips.

    Each input's key contains the week, so the entries stay with their week when files are added or removed.
    """
    total_daily_tips: DailyTips = {}
    columns = st.columns(len(days))
    for i, (col, day) in enumerate(zip(columns, days)):
        label = f'{day} {start + timedelta(days=i):%d.%m.}'
        total_daily_tips[day] = col.number_input(label, min_value=0.0, value=0.0, step=0.01, format='%.2f', key=f'tip-{start.isoformat()}-{day}')
    return total_daily_tips


# streamlit run executes this file as __main__; importing it (e.g. from tests) does not start the UI
if __name__ == '__main__':
    main()
