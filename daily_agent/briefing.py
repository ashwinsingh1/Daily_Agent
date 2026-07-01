"""
Daily Briefing — combines pending todos + unread emails + today's calendar into a morning summary.
"""

from __future__ import annotations
from datetime import datetime
from todo_manager import pending_todos
from email_reader import get_unread_emails, OUTLOOK_AVAILABLE


def generate_briefing() -> dict:
    """
    Returns a dict with:
      - date           : today's date string
      - pending_todos  : list of pending tasks
      - unread_emails  : list of unread email summaries
      - today_events   : list of today's calendar events
      - summary_text   : plain-English summary string
    """
    now = datetime.now()
    today = now.strftime("%A, %B %d %Y — %I:%M %p")
    hour = now.hour
    if hour < 12:
        greeting = "Good morning"
    elif hour < 17:
        greeting = "Good afternoon"
    elif hour < 21:
        greeting = "Good evening"
    else:
        greeting = "Good night"

    todos = pending_todos()

    emails = []
    email_error = None
    today_events = []
    calendar_error = None

    if OUTLOOK_AVAILABLE:
        try:
            emails = get_unread_emails(max_count=15)
        except Exception as e:
            import traceback
            email_error = traceback.format_exc()

        try:
            from calendar_reader import get_today_events
            today_events = get_today_events()
        except Exception as e:
            import traceback
            calendar_error = traceback.format_exc()
    else:
        email_error = "Outlook not available (pywin32 not installed)."
        calendar_error = "Outlook not available."

    lines: list[str] = []
    lines.append(f"{greeting}! Here is your daily briefing for {today}.\n")

    # ── Calendar ──
    lines.append("--- TODAY'S MEETINGS ---")
    if calendar_error:
        lines.append(f"  ⚠ Could not read calendar: {calendar_error}")
    elif today_events:
        for e in today_events:
            all_day = " [All Day]" if e["all_day"] else ""
            loc = f"  📍 {e['location']}" if e["location"] else ""
            attendees = f"  👥 {e['required_attendees']}" if e["required_attendees"] else ""
            lines.append(f"  🗓  {e['start'][11:16]} – {e['end'][11:16]}{all_day}  {e['subject']}")
            if loc:
                lines.append(f"      {loc}")
            if attendees:
                lines.append(f"      {attendees}")
    else:
        lines.append("  ✓ No meetings today — free day!")
    lines.append("")

    # ── Todos ──
    lines.append("--- TODO LIST ---")
    if todos:
        for t in todos:
            priority_tag = {"high": "[HIGH] ", "low": "[LOW] ", "normal": ""}.get(t["priority"], "")
            due = f"  (due: {t['due_date']})" if t.get("due_date") else ""
            lines.append(f"  #{t['id']} {priority_tag}{t['title']}{due}")
    else:
        lines.append("  ✓ No pending tasks — you are all caught up!")
    lines.append("")

    # ── Emails ──
    lines.append("--- UNREAD EMAILS ---")
    if email_error:
        lines.append(f"  ⚠ Could not read emails: {email_error}")
    elif emails:
        for i, e in enumerate(emails, 1):
            attach = "  [has attachments]" if e["has_attachments"] else ""
            lines.append(f"  {i}. From: {e['sender']} <{e['sender_email']}>")
            lines.append(f"     Subject : {e['subject']}")
            lines.append(f"     Received: {e['received']}{attach}")
            lines.append(f"     Preview : {e['body_preview']}")
            lines.append("")
    else:
        lines.append("  ✓ No unread emails.")

    summary_text = "\n".join(lines)

    return {
        "date": today,
        "pending_todos": todos,
        "unread_emails": emails,
        "today_events": today_events,
        "email_error": email_error,
        "calendar_error": calendar_error,
        "summary_text": summary_text,
    }
