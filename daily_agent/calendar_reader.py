"""
Calendar Reader — reads meetings/events from the local Outlook calendar
using win32com.client. No API keys required.
"""

from __future__ import annotations
from datetime import datetime, timedelta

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


def _event_to_dict(item) -> dict:
    start = getattr(item, "Start", None)
    end = getattr(item, "End", None)
    return {
        "subject": getattr(item, "Subject", "(no subject)"),
        "start": str(start) if start else "unknown",
        "end": str(end) if end else "unknown",
        "location": getattr(item, "Location", "") or "",
        "organizer": getattr(item, "Organizer", "") or "",
        "body_preview": (getattr(item, "Body", "") or "")[:300].strip(),
        "is_recurring": getattr(item, "IsRecurring", False),
        "all_day": getattr(item, "AllDayEvent", False),
        "meeting_status": getattr(item, "MeetingStatus", 0),
        "required_attendees": getattr(item, "RequiredAttendees", "") or "",
        "optional_attendees": getattr(item, "OptionalAttendees", "") or "",
    }


def get_today_events() -> list[dict]:
    """Return all calendar events for today, sorted by start time."""
    if not OUTLOOK_AVAILABLE:
        raise RuntimeError("pywin32 not installed.")

    calendar = _get_calendar()
    today = datetime.now().date()
    start_str = today.strftime("%m/%d/%Y 12:00 AM")
    end_str = today.strftime("%m/%d/%Y 11:59 PM")

    # Use Restrict to filter by date — much faster than iterating all 126+ items
    calendar.Items.IncludeRecurrences = True
    calendar.Items.Sort("[Start]")
    restriction = (
        f"[Start] >= '{start_str}' AND [Start] <= '{end_str}'"
    )
    restricted = calendar.Items.Restrict(restriction)

    results = []
    for item in restricted:
        try:
            results.append(_event_to_dict(item))
        except Exception:
            continue
    return results


def get_upcoming_events(days: int = 7) -> list[dict]:
    """Return calendar events for the next `days` days, sorted by start time."""
    if not OUTLOOK_AVAILABLE:
        raise RuntimeError("pywin32 not installed.")

    calendar = _get_calendar()
    now = datetime.now()
    future = now + timedelta(days=days)

    start_str = now.strftime("%m/%d/%Y %I:%M %p")
    end_str = future.strftime("%m/%d/%Y %I:%M %p")

    calendar.Items.IncludeRecurrences = True
    calendar.Items.Sort("[Start]")
    restriction = f"[Start] >= '{start_str}' AND [Start] <= '{end_str}'"
    restricted = calendar.Items.Restrict(restriction)

    results = []
    for item in restricted:
        try:
            results.append(_event_to_dict(item))
        except Exception:
            continue
    return results
