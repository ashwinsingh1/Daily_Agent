"""
Calendar Reader — reads meetings/events from the local Outlook calendar
using win32com.client. No API keys required.
"""

from __future__ import annotations
from datetime import datetime, timedelta, timezone

try:
    import win32com.client
    import pythoncom
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False


def _get_calendar():
    pythoncom.CoInitialize()
    try:
        app = win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        app = win32com.client.Dispatch("Outlook.Application")
    ns = app.GetNamespace("MAPI")
    # 9 = olFolderCalendar
    return ns.GetDefaultFolder(9)


def _to_local_iso(pywintypes_dt) -> str:
    """Convert a UTC pywintypes.datetime to a naive local ISO string."""
    if pywintypes_dt is None:
        return "unknown"
    utc = datetime(
        pywintypes_dt.year, pywintypes_dt.month, pywintypes_dt.day,
        pywintypes_dt.hour, pywintypes_dt.minute, pywintypes_dt.second,
        tzinfo=timezone.utc
    )
    return utc.astimezone().replace(tzinfo=None).isoformat(timespec="seconds")


def _event_to_dict(item) -> dict:
    start = getattr(item, "Start", None)
    end = getattr(item, "End", None)
    return {
        "subject": getattr(item, "Subject", "(no subject)"),
        "start": _to_local_iso(start),
        "end": _to_local_iso(end),
        "location": getattr(item, "Location", "") or "",
        "organizer": getattr(item, "Organizer", "") or "",
        "body_preview": (getattr(item, "Body", "") or "")[:300].strip(),
        "is_recurring": getattr(item, "IsRecurring", False),
        "all_day": getattr(item, "AllDayEvent", False),
        "meeting_status": getattr(item, "MeetingStatus", 0),
        "required_attendees": getattr(item, "RequiredAttendees", "") or "",
        "optional_attendees": getattr(item, "OptionalAttendees", "") or "",
    }


def _query_events(start_dt: datetime, end_dt: datetime) -> list[dict]:
    """
    Fetch calendar items in [start_dt, end_dt).
    IncludeRecurrences breaks Restrict, so we iterate all items and
    filter in Python — fast enough for a personal calendar.
    """
    calendar = _get_calendar()
    items = calendar.Items
    items.IncludeRecurrences = True
    items.Sort("[Start]")

    results = []
    for item in items:
        try:
            raw_start = getattr(item, "Start", None)
            if raw_start is None:
                continue
            # pywintypes.datetime is always UTC — convert to naive local time
            utc_dt = datetime(
                raw_start.year, raw_start.month, raw_start.day,
                raw_start.hour, raw_start.minute, raw_start.second,
                tzinfo=timezone.utc
            )
            item_start = utc_dt.astimezone().replace(tzinfo=None)
            if item_start < start_dt:
                continue
            if item_start >= end_dt:
                break          # Items are sorted so we can stop early
            results.append(_event_to_dict(item))
        except Exception:
            continue
    return results


def get_today_events() -> list[dict]:
    """Return all calendar events for today, sorted by start time."""
    if not OUTLOOK_AVAILABLE:
        raise RuntimeError("pywin32 not installed.")
    today = datetime.now().date()
    start_dt = datetime(today.year, today.month, today.day, 0, 0, 0)
    end_dt   = datetime(today.year, today.month, today.day, 23, 59, 59)
    return _query_events(start_dt, end_dt)


def get_upcoming_events(days: int = 7) -> list[dict]:
    """Return calendar events for the next `days` days, sorted by start time."""
    if not OUTLOOK_AVAILABLE:
        raise RuntimeError("pywin32 not installed.")
    start_dt = datetime.now().replace(second=0, microsecond=0)
    end_dt   = start_dt + timedelta(days=days)
    return _query_events(start_dt, end_dt)
