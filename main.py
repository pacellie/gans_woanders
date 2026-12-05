"""Streamlit UI of the tip calculator ("Trinkgeld Rechner").

This file is the entry point that Streamlit Cloud runs (streamlit run main.py). It only handles the UI;
the logic is in the trinkgeld package.
"""

import pandas as pd
import streamlit as st

from trinkgeld.calculation import calculate_tip_week, get_undistributed_tip_days
from trinkgeld.report import calculate_output_excel
from trinkgeld.timesheet import read_worked_hours
from trinkgeld.week import DailyTips, day_titles, days


def main() -> None:
    """Show the tip inputs and the timesheet upload, then offer the report for download.

    Streamlit reruns this on every input change, so the report is recalculated whenever the tips change.
    """
    total_daily_tips: DailyTips = {}

    st.title('Trinkgeld Rechner')

    st.write('Tägliches Trinkgeld')

    columns = st.columns(len(days))
    for col, day, day_title in zip(columns, days, day_titles):
        total_daily_tips[day] = col.number_input(f'{day_title}:', min_value=0.0, value=0.0, step=0.01, format='%.2f')

    st.write('Tägliche Arbeitszeiten')
    uploaded_file = st.file_uploader('Bitte Excel Datei hochladen', type=['xls', 'xlsx'])

    if uploaded_file is not None:
        worked_hours = read_worked_hours(pd.ExcelFile(uploaded_file))

        st.write(f'Trinkgeld wurde berechnet')

        week = calculate_tip_week(worked_hours, total_daily_tips)

        undistributed_tip_days = get_undistributed_tip_days(week)
        if undistributed_tip_days:
            st.warning(f'Für folgende Tage wurde Trinkgeld eingetragen, aber niemand hat gearbeitet. Dieses Trinkgeld wird nicht verteilt: {", ".join(undistributed_tip_days)}')

        tip_excel = calculate_output_excel(week)

        st.download_button('Download', tip_excel, 'trinkgeld.xlsx')

# streamlit run executes this file as __main__; importing it (e.g. from tests) does not start the UI
if __name__ == '__main__':
    main()
