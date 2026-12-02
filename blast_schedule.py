"""Philippine calendar and saved per-day blast plans."""

from __future__ import annotations

import sqlite3
from contextlib import closing
from dataclasses import dataclass
from datetime import date, timedelta
from itertools import cycle
from pathlib import Path


CALENDAR_START = date(2026, 1, 1)
CALENDAR_END = date(2027, 12, 31)
FIRST_BLAST = date(2026, 12, 1)
CHANNELS = ("Email", "Viber", "SMS")
MIN_PLANNED_CHANNELS = 2
CHANNEL_ROTATION = (
    ("Email", "Viber", "SMS"),
    ("Email", "Viber"),
    ("SMS", "Viber"),
    ("Email", "Viber"),
    ("Email", "SMS"),
    ("Viber", "Email"),
    ("Viber", "SMS"),
    ("Viber", "Email"),
)
STATUSES = ("Planned", "Completed", "Skipped")
SETTINGS_PATH = Path(__file__).resolve().parent / "settings" / "blast_schedule.sqlite3"
CREATE_TABLE = (
    "CREATE TABLE IF NOT EXISTS blast_day (day TEXT PRIMARY KEY, channels TEXT NOT NULL, status TEXT NOT NULL)"
)

HOLIDAY_SOURCES = {
    2026: (
        ("Proclamation 1006", "https://pco.gov.ph/issuances/proclamation-no-1006-declaring-the-regular-holidays-and-special-non-working-days-for-the-year-2026/"),
        ("Eid’l Fitr", "https://pco.gov.ph/news_releases/palace-declares-march-20-regular-holiday-nationwide-for-eidl-fitr/"),
        ("Eid’l Adha", "https://pco.gov.ph/news_releases/palace-declares-may-27-as-a-regular-holiday-for-eidl-adha-observance/"),
    ),
    2027: (
        ("Proclamation 1427", "https://pco.gov.ph/issuances/proclamation-no-1427-declaring-the-regular-holidays-and-special-non-working-days-for-the-year-2027/"),
    ),
}

REGULAR = "Regular holiday"
NON_WORKING = "Special non-working day"
WORKING = "Special working day"

# Nationwide dates from the linked proclamations. The 2027 Eid dates are declared separately.
HOLIDAYS = {
    date(2026, 1, 1): ("New Year’s Day", REGULAR),
    date(2026, 2, 17): ("Chinese New Year", NON_WORKING),
    date(2026, 2, 25): ("EDSA People Power Anniversary", WORKING),
    date(2026, 3, 20): ("Eid’l Fitr", REGULAR),
    date(2026, 4, 2): ("Maundy Thursday", REGULAR),
    date(2026, 4, 3): ("Good Friday", REGULAR),
    date(2026, 4, 4): ("Black Saturday", NON_WORKING),
    date(2026, 4, 9): ("Araw ng Kagitingan", REGULAR),
    date(2026, 5, 1): ("Labor Day", REGULAR),
    date(2026, 5, 27): ("Eid’l Adha", REGULAR),
    date(2026, 6, 12): ("Independence Day", REGULAR),
    date(2026, 8, 21): ("Ninoy Aquino Day", NON_WORKING),
    date(2026, 8, 31): ("National Heroes Day", REGULAR),
    date(2026, 11, 1): ("All Saints’ Day", NON_WORKING),
    date(2026, 11, 2): ("All Souls’ Day", NON_WORKING),
    date(2026, 11, 30): ("Bonifacio Day", REGULAR),
    date(2026, 12, 8): ("Immaculate Conception", NON_WORKING),
    date(2026, 12, 24): ("Christmas Eve", NON_WORKING),
    date(2026, 12, 25): ("Christmas Day", REGULAR),
    date(2026, 12, 30): ("Rizal Day", REGULAR),
    date(2026, 12, 31): ("Last Day of the Year", NON_WORKING),
    date(2027, 1, 1): ("New Year’s Day", REGULAR),
    date(2027, 2, 6): ("Chinese New Year", NON_WORKING),
    date(2027, 2, 25): ("EDSA People Power Anniversary", WORKING),
    date(2027, 3, 25): ("Maundy Thursday", REGULAR),
    date(2027, 3, 26): ("Good Friday", REGULAR),
    date(2027, 3, 27): ("Black Saturday", NON_WORKING),
    date(2027, 4, 9): ("Araw ng Kagitingan", REGULAR),
    date(2027, 5, 1): ("Labor Day", REGULAR),
    date(2027, 6, 12): ("Independence Day", REGULAR),
    date(2027, 8, 21): ("Ninoy Aquino Day", NON_WORKING),
    date(2027, 8, 30): ("National Heroes Day", REGULAR),
    date(2027, 11, 1): ("All Saints’ Day", NON_WORKING),
    date(2027, 11, 2): ("All Souls’ Day", NON_WORKING),
    date(2027, 11, 30): ("Bonifacio Day", REGULAR),
    date(2027, 12, 8): ("Immaculate Conception", NON_WORKING),
    date(2027, 12, 24): ("Christmas Eve", NON_WORKING),
    date(2027, 12, 25): ("Christmas Day", REGULAR),
    date(2027, 12, 30): ("Rizal Day", REGULAR),
    date(2027, 12, 31): ("Last Day of the Year", NON_WORKING),
}


@dataclass(frozen=True)
class BlastDay:
    channels: tuple[str, ...]
    status: str


def is_working_day(day: date) -> bool:
    holiday = HOLIDAYS.get(day)
    return day.weekday() < 5 and (holiday is None or holiday[1] == WORKING)


def build_schedule(overrides: dict[date, BlastDay]) -> dict[date, BlastDay]:
    """Advance the channel rotation only on eligible days."""
    schedule = {}
    rotation = cycle(CHANNEL_ROTATION)
    for offset in range((CALENDAR_END - FIRST_BLAST).days + 1):
        day = FIRST_BLAST + timedelta(days=offset)
        if is_working_day(day) and (day not in overrides or overrides[day].status != "Skipped"):
            status = "Completed" if day == FIRST_BLAST else "Planned"
            schedule[day] = BlastDay(next(rotation), status)
    for day, entry in overrides.items():
        if entry.status == "Planned" and len(entry.channels) < MIN_PLANNED_CHANNELS:
            default = schedule.get(day)
            fallback = default.channels if default else CHANNELS
            available = dict.fromkeys((*entry.channels, *fallback))
            entry = BlastDay(tuple(available)[:MIN_PLANNED_CHANNELS], entry.status)
        schedule[day] = entry
    return schedule


def load_overrides() -> dict[date, BlastDay]:
    if not SETTINGS_PATH.exists():
        return {}
    with closing(sqlite3.connect(SETTINGS_PATH)) as database:
        database.execute(CREATE_TABLE)
        return {
            date.fromisoformat(day): BlastDay(tuple(channels.split(",")) if channels else (), status)
            for day, channels, status in database.execute("SELECT day, channels, status FROM blast_day")
        }


def save_override(day: date, blast: BlastDay | None) -> None:
    """Save one day atomically. A missing override restores that day's default."""
    SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(SETTINGS_PATH)) as database, database:
        database.execute(CREATE_TABLE)
        if blast is None:
            database.execute("DELETE FROM blast_day WHERE day = ?", (day.isoformat(),))
        else:
            database.execute(
                "INSERT INTO blast_day (day, channels, status) VALUES (?, ?, ?) "
                "ON CONFLICT(day) DO UPDATE SET channels = excluded.channels, status = excluded.status",
                (day.isoformat(), ",".join(blast.channels), blast.status),
            )
