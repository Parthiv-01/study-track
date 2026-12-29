"""100-day study tracker. Run: streamlit run app.py"""
from datetime import datetime, time, timedelta
from io import BytesIO
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill

IST = ZoneInfo("Asia/Kolkata")
NAME = "study_progress.xlsx"
DAYS = 100
SUBJECTS = ["Physics", "Inorganic Chem", "Organic Chem", "Physical Chem",
            "Botany", "Zoology", "Maths"]


def new_plan(start):
    rows = []
    for i in range(DAYS):
        d = start + timedelta(days=i)
        row = {"Day": i + 1, "Date": d, "Weekday": d.strftime("%A")}
        for s in SUBJECTS:
            row[f"{s} Task"] = ""
            row[f"{s} Done"] = False
        row["Progress %"] = 0
        row["Notes"] = ""
        rows.append(row)
    return pd.DataFrame(rows)


def load(file):
    df = pd.read_excel(file, sheet_name="Progress")
    df["Date"] = pd.to_datetime(df["Date"]).dt.date
    for s in SUBJECTS:
        df[f"{s} Task"] = df[f"{s} Task"].fillna("").astype(str)
        df[f"{s} Done"] = df[f"{s} Done"].fillna(False).astype(bool)
    df["Notes"] = df["Notes"].fillna("").astype(str)
    assert len(df) == DAYS
    return df


def to_excel(df):
    done_cols = [f"{s} Done" for s in SUBJECTS]
    df["Progress %"] = (df[done_cols].sum(axis=1) / len(SUBJECTS) * 100).round().astype(int)
    out = BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Progress", index=False)
        ws = writer.sheets["Progress"]
        ws.freeze_panes = "D2"
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E5F")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            ws.column_dimensions[cell.column_letter].width = (
                30 if cell.value.endswith(("Task", "Notes")) else 14)
        for (cell,) in ws.iter_rows(min_row=2, min_col=2, max_col=2):
            cell.number_format = "DD-MMM-YYYY"
        # Keep typed text as text, so "=..." never becomes a formula
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
    return out.getvalue()


def calendar_file(start, at):
    first = datetime.combine(start, at)
    lines = [
        "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//StudyTracker//EN",
        "BEGIN:VEVENT", "UID:study-100-days@localhost",
        f"DTSTAMP:{datetime.now():%Y%m%dT%H%M%S}",
        f"DTSTART;TZID=Asia/Kolkata:{first:%Y%m%dT%H%M%S}", "DURATION:PT15M",
        f"RRULE:FREQ=DAILY;COUNT={DAYS}",
        "SUMMARY:Update your study tracker",
        "BEGIN:VALARM", "ACTION:DISPLAY", "DESCRIPTION:Study reminder",
        "TRIGGER:PT0M", "END:VALARM", "END:VEVENT", "END:VCALENDAR",
    ]
    return "\r\n".join(lines) + "\r\n"


st.set_page_config(page_title="100-day study tracker", page_icon="📚", layout="wide")
st.title("📚 100-day study tracker")

today = datetime.now(IST).date()

if "df" not in st.session_state:
    up = st.file_uploader("Continue: upload your latest study sheet", type="xlsx")
    if up:
        try:
            st.session_state.df = load(up)
        except Exception:
            st.error("This is not a tracker sheet. Upload the file you downloaded from this app.")
            st.stop()
        st.rerun()
    st.subheader("First time? Start a new plan")
    start = st.date_input("Date of Day 1", today, format="DD/MM/YYYY")
    if st.button("Create my 100-day plan", type="primary"):
        st.session_state.df = new_plan(start)
        st.rerun()
    st.stop()

df = st.session_state.df
start = df["Date"].iloc[0]
today_day = (today - start).days + 1

with st.sidebar:
    st.header("Daily reminder")
    at = st.time_input("Remind me at", time(20, 0))
    st.caption("The in-app alert needs this page open. For alerts when it is closed, "
               "add the calendar file to your phone or computer calendar.")
    st.download_button("Download calendar reminder", calendar_file(start, at),
                       "study_reminder.ics", "text/calendar")
    st.header("Your sheet")
    st.warning("Save your day, then download before closing or refreshing this page.")
    st.download_button("Download Excel sheet", to_excel(df), NAME, type="primary")
    if st.button("Upload a different sheet"):
        st.session_state.clear()
        st.rerun()


@st.fragment(run_every="60s")
def reminder():
    data = st.session_state.df
    now = datetime.now(IST)
    row = data[data["Date"] == now.date()]
    if row.empty:
        return
    left = [s for s in SUBJECTS if not row.iloc[0][f"{s} Done"]]
    if not left:
        st.success("All of today's subjects are done.")
    elif now.time() >= at:
        st.error(f"Reminder: still pending today: {', '.join(left)}")
        st.toast(f"{len(left)} subjects pending today", icon="⏰")
    else:
        st.info(f"{len(left)} subjects to finish today. Reminder at {at:%I:%M %p}.")


reminder()

done = df[[f"{s} Done" for s in SUBJECTS]]
past = df[df["Date"] < today]
c1, c2, c3 = st.columns(3)
c1.metric("Today", f"Day {today_day}" if 1 <= today_day <= DAYS else "Outside plan")
c2.metric("Overall progress", f"{done.values.mean():.1%}")
c3.metric("Past days incomplete", int((past["Progress %"] < 100).sum()))

tab_day, tab_stats, tab_sheet = st.tabs(["Day entry", "Subject progress", "Full sheet"])

with tab_day:
    day = st.selectbox(
        "Day", range(1, DAYS + 1), index=min(max(today_day, 1), DAYS) - 1,
        format_func=lambda n: f"Day {n}: {df.at[n - 1, 'Date']:%d %b %Y, %A}")
    i = day - 1
    with st.form(f"day_{day}"):
        values = {}
        for s in SUBJECTS:
            a, b = st.columns([5, 1], vertical_alignment="bottom")
            values[f"{s} Task"] = a.text_input(s, df.at[i, f"{s} Task"], key=f"t{day}{s}")
            values[f"{s} Done"] = b.checkbox("Done", bool(df.at[i, f"{s} Done"]), key=f"d{day}{s}")
        values["Notes"] = st.text_area("Notes", df.at[i, "Notes"], key=f"n{day}")
        if st.form_submit_button("Save day", type="primary"):
            for col, val in values.items():
                df.at[i, col] = val
            done_cols = [f"{s} Done" for s in SUBJECTS]
            df["Progress %"] = (df[done_cols].sum(axis=1) / len(SUBJECTS) * 100).round().astype(int)
            st.session_state.saved = day
            st.rerun()
    if st.session_state.pop("saved", None):
        st.success("Saved. Now download the sheet from the sidebar.")

with tab_stats:
    for s in SUBJECTS:
        n = int(df[f"{s} Done"].sum())
        st.progress(n / DAYS, text=f"{s}: {n} of {DAYS} days")
    st.line_chart(df.set_index("Day")["Progress %"])

with tab_sheet:
    st.dataframe(df, hide_index=True,
                 column_config={"Date": st.column_config.DateColumn(format="DD/MM/YYYY")})