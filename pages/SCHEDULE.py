"""Browse and edit the blast schedule in Philippine time."""

from __future__ import annotations

import calendar
import sqlite3
from datetime import date, datetime
from html import escape
from importlib import reload

import streamlit as st

import app_startup
import blast_schedule

# Streamlit can run this page with an older app entry point still in memory.
with app_startup._REFRESH_LOCK:
    if not hasattr(blast_schedule, "MIN_PLANNED_CHANNELS"):
        reload(blast_schedule)

from blast_schedule import (
    CALENDAR_END, CALENDAR_START, CHANNELS, HOLIDAYS, HOLIDAY_SOURCES, MIN_PLANNED_CHANNELS, STATUSES,
    BlastDay, build_schedule, load_overrides, save_override,
)
from branding import render_bank_branding
from folder_output import MANILA_TIMEZONE


MONTHS = tuple(
    date(year, month, 1)
    for year in range(CALENDAR_START.year, CALENDAR_END.year + 1)
    for month in range(1, 13)
)

CALENDAR_STYLE = """
<style>
.blast-calendar { overflow-x: auto; border: 1px solid #405c4f; border-radius: 12px; }
.blast-calendar:focus-visible { outline: 2px solid #e5bd78; outline-offset: 3px; }
.blast-calendar table { width: 100%; min-width: 620px; table-layout: fixed; border-collapse: collapse; }
.blast-calendar th { padding: .55rem .35rem; color: #ffdda0; background: #254238; text-align: left; }
.blast-calendar td { height: 6rem; padding: .45rem .35rem; vertical-align: top;
    border: 1px solid #405c4f; color: #f7f3e9; background: #142722; }
.blast-calendar .off { background: #10201c; }
.blast-calendar .holiday { background: #302a1c; }
.blast-calendar .today { box-shadow: inset 0 0 0 2px #e5bd78; }
.blast-calendar time { display: block; margin-bottom: .25rem; font-weight: 700; }
.blast-calendar small { display: block; color: #d9ded3; line-height: 1.3; margin-top: .22rem; }
.blast-calendar .holiday-name { color: #ffdda0; }
.blast-calendar .channel { display: inline-block; margin: 0 .14rem .16rem 0; padding: .12rem .32rem;
    border-radius: 5px; font-size: .72rem; font-weight: 650; white-space: nowrap; }
.blast-calendar .email { background: #24445c; color: #d9edff; }
.blast-calendar .viber { background: #443462; color: #f0e3ff; }
.blast-calendar .sms { background: #5c4325; color: #ffe5b8; }
</style>
"""


def calendar_html(month: date, today: date, entries: dict[date, BlastDay]) -> str:
    month_calendar = calendar.Calendar(firstweekday=calendar.SUNDAY)
    headers = "".join(f'<th scope="col">{calendar.day_abbr[day]}</th>' for day in month_calendar.iterweekdays())
    weeks = []
    for week in month_calendar.monthdatescalendar(month.year, month.month):
        cells = []
        for day in week:
            if day.month != month.month:
                cells.append('<td class="off"></td>')
                continue
            holiday = HOLIDAYS.get(day)
            entry = entries.get(day)
            classes = ["holiday"] if holiday else ["off"] if day.weekday() >= 5 else []
            if day == today:
                classes.append("today")
            current = ' aria-current="date"' if day == today else ""
            label = f'<time datetime="{day.isoformat()}"{current}>{day.day}</time>'
            note = f'<small class="holiday-name">{escape(holiday[0])} · {escape(holiday[1])}</small>' if holiday else ""
            planned_channels = entry.channels if entry else ()
            channels = "".join(
                f'<span class="channel {channel.lower()}">{channel}</span>'
                for channel in planned_channels if channel in CHANNELS
            )
            status = f"<small>{escape(entry.status)}</small>" if entry and entry.status != "Planned" else ""
            cells.append(f'<td class="{" ".join(classes)}">{label}{channels}{status}{note}</td>')
        weeks.append(f'<tr>{"".join(cells)}</tr>')
    title = month.strftime("%B %Y")
    return (
        f'{CALENDAR_STYLE}<div class="blast-calendar" role="region" aria-label="Blast calendar for {title}" tabindex="0">'
        f'<table aria-label="{title}"><thead><tr>{headers}</tr></thead><tbody>{"".join(weeks)}</tbody></table></div>'
    )


def render_day_editor(month: date, today: date, entries: dict[date, BlastDay], overrides: dict[date, BlastDay]) -> None:
    st.subheader("Edit a day")
    end = month.replace(day=calendar.monthrange(month.year, month.month)[1])
    day = st.date_input(
        "Philippine date", today if month <= today <= end else month,
        min_value=month, max_value=end, format="YYYY-MM-DD", key=f"blast_day_{month.isoformat()}",
    )
    if day is None:
        return
    holiday = HOLIDAYS.get(day)
    if holiday:
        st.caption(f"{holiday[0]} · {holiday[1]}")
    entry = entries.get(day, BlastDay((), "Planned"))
    with st.form(f"blast_day_edit_{day}_{entry.status}_{'-'.join(entry.channels)}"):
        channels = st.multiselect("Channels", CHANNELS, default=entry.channels, help="Pick channels in blast order.")
        status = st.selectbox("Status", STATUSES, index=STATUSES.index(entry.status))
        saved = st.form_submit_button("Save day", type="primary", width="stretch")
    restore = day in overrides and st.button("Restore default", width="stretch")
    if saved and status == "Planned" and len(channels) < MIN_PLANNED_CHANNELS:
        st.error("Choose two or three channels for a planned blast.")
    elif saved and status == "Completed" and not channels:
        st.error("Choose a channel or set the day to Skipped.")
    elif saved or restore:
        update = BlastDay(() if status == "Skipped" else tuple(channels), status)
        try:
            save_override(day, None if restore else update)
        except (OSError, sqlite3.Error):
            st.error("Could not save the day. Check write access to the app’s settings folder.")
        else:
            st.session_state["blast_schedule_notice"] = f"Schedule updated for {day:%B} {day.day}."
            st.rerun()


def render_schedule() -> None:
    render_bank_branding()
    st.title("SCHEDULE")
    today = datetime.now(MANILA_TIMEZONE).date()
    st.caption(f"Philippine time (PHT) · {today:%A, %B} {today.day}, {today.year}")
    try:
        overrides = load_overrides()
    except (OSError, sqlite3.Error, ValueError):
        st.error("The saved blast schedule could not be loaded. Check the app’s settings folder.")
        return
    entries = build_schedule(overrides)
    if notice := st.session_state.pop("blast_schedule_notice", None):
        st.success(notice)
    current = entries.get(today)
    next_sms = next(
        (day for day in sorted(entries) if day > today and "SMS" in entries[day].channels
         and entries[day].status == "Planned"), None,
    )
    today_col, sms_col = st.columns(2)
    today_col.metric("Today’s blast", " · ".join(current.channels) if current and current.channels else "No blast")
    sms_col.metric("Next SMS", f"{next_sms:%a, %b} {next_sms.day}" if next_sms else "Unscheduled")
    st.caption("The plan rotates two- and three-channel blasts across Philippine working days.")

    initial_month = min(max(today.replace(day=1), MONTHS[0]), MONTHS[-1])
    calendar_col, editor_col = st.columns([3, 1], gap="large")
    with calendar_col:
        month = st.selectbox("Month", MONTHS, index=MONTHS.index(initial_month),
                             format_func=lambda value: value.strftime("%B %Y"), key="blast_schedule_month")
        st.html(calendar_html(month, today, entries))
        source_links = " · ".join(f"[{label}]({url})" for label, url in HOLIDAY_SOURCES[month.year])
        st.caption(f"Nationwide Philippine holiday sources · {source_links}")
        if month.year == 2027:
            st.caption("The 2027 Eid holidays will be announced by separate proclamation.")
    with editor_col:
        render_day_editor(month, today, entries, overrides)
        st.caption("Set a local holiday or other day off to Skipped to pause the channel rotation.")


if __name__ == "__main__":
    render_schedule()
