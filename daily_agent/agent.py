"""
Daily Agent — Main interactive runner.

Run with:
    python agent.py

Features:
  - Daily briefing (emails + todos + calendar)
  - Todo management (add / complete / delete / edit)
  - Outlook email reader + full detail view
  - Send / reply / forward emails via Outlook
  - Calendar — today's meetings + upcoming events
  - Teams messaging via Incoming Webhook
  - Scheduled automatic morning briefing
"""

from __future__ import annotations
import sys
import os

# Force UTF-8 output on Windows so Rich renders correctly
os.environ["PYTHONIOENCODING"] = "utf-8"

sys.path.insert(0, os.path.dirname(__file__))

import schedule
import time
import threading

from rich.console import Console
from rich.table import Table
from rich.panel import Panel
from rich.prompt import Prompt, IntPrompt
from rich.text import Text
from rich import box

from todo_manager import (
    list_todos, add_todo, complete_todo, delete_todo,
    pending_todos, edit_todo,
)
from email_reader import (
    get_unread_emails, get_recent_emails, get_email_detail,
    mark_as_read, OUTLOOK_AVAILABLE,
)
from email_sender import send_email, reply_to_email, forward_email, create_draft
from calendar_reader import get_today_events, get_upcoming_events
from teams_messenger import (
    get_saved_webhooks, save_webhook, send_message, send_briefing_to_teams,
)
from briefing import generate_briefing

console = Console()


# ─────────────────────────────────────────────────────────────
# DISPLAY HELPERS
# ─────────────────────────────────────────────────────────────

def display_todos(tasks: list[dict]) -> None:
    if not tasks:
        console.print("[dim]No tasks found.[/dim]")
        return
    table = Table(box=box.ROUNDED, show_header=True, header_style="bold cyan")
    table.add_column("ID", style="dim", width=4)
    table.add_column("Title", min_width=30)
    table.add_column("Priority", width=8)
    table.add_column("Status", width=9)
    table.add_column("Due", width=12)
    table.add_column("Created", width=20)
    priority_styles = {"high": "red", "normal": "white", "low": "dim"}
    status_styles = {"pending": "yellow", "done": "green"}
    for t in tasks:
        p_style = priority_styles.get(t["priority"], "white")
        s_style = status_styles.get(t["status"], "white")
        table.add_row(
            str(t["id"]),
            t["title"],
            Text(t["priority"].upper(), style=p_style),
            Text(t["status"].upper(), style=s_style),
            t.get("due_date") or "—",
            t["created_at"][:16],
        )
    console.print(table)


def display_emails(emails: list[dict]) -> None:
    if not emails:
        console.print("[dim]No emails found.[/dim]")
        return
    for i, e in enumerate(emails, 1):
        unread_marker = "[bold yellow]●[/bold yellow] " if e["unread"] else "  "
        attach_marker = " [dim][attachment][/dim]" if e["has_attachments"] else ""
        console.print(
            f"{unread_marker}[bold]{i:>2}.[/bold] "
            f"[cyan]{e['sender']}[/cyan]{attach_marker}\n"
            f"      [bold white]{e['subject']}[/bold white]\n"
            f"      [dim]{e['received']}[/dim]\n"
            f"      {e['body_preview']}\n"
        )


def display_events(events: list[dict]) -> None:
    if not events:
        console.print("[dim]No events found.[/dim]")
        return
    table = Table(box=box.ROUNDED, show_header=True, header_style="bold magenta")
    table.add_column("Start", width=18)
    table.add_column("End", width=18)
    table.add_column("Subject", min_width=30)
    table.add_column("Location", min_width=15)
    table.add_column("Organizer", min_width=15)
    for e in events:
        all_day = " [All Day]" if e["all_day"] else ""
        table.add_row(
            e["start"][5:16] + all_day,
            e["end"][5:16],
            e["subject"],
            e["location"] or "—",
            e["organizer"] or "—",
        )
    console.print(table)


# ─────────────────────────────────────────────────────────────
# TODO ACTIONS
# ─────────────────────────────────────────────────────────────

def action_list_todos() -> None:
    tasks = list_todos()
    console.print(f"\n[bold]All Tasks[/bold] — {len(tasks)} total\n")
    display_todos(tasks)


def action_add_todo() -> None:
    title = Prompt.ask("\n[cyan]Task title[/cyan]")
    priority = Prompt.ask(
        "[cyan]Priority[/cyan]",
        choices=["low", "normal", "high"],
        default="normal",
    )
    due = Prompt.ask("[cyan]Due date (YYYY-MM-DD) or leave blank[/cyan]", default="")
    task = add_todo(title, priority=priority, due_date=due or None)
    console.print(f"\n[green]Task #{task['id']} added:[/green] {task['title']}")


def action_complete_todo() -> None:
    action_list_todos()
    task_id = IntPrompt.ask("\n[cyan]Enter task ID to mark as done[/cyan]")
    if complete_todo(task_id):
        console.print(f"[green]Task #{task_id} marked as done.[/green]")
    else:
        console.print(f"[red]Task #{task_id} not found.[/red]")


def action_delete_todo() -> None:
    action_list_todos()
    task_id = IntPrompt.ask("\n[cyan]Enter task ID to delete[/cyan]")
    confirm = Prompt.ask(f"[red]Delete task #{task_id}? (yes/no)[/red]", default="no")
    if confirm.lower() == "yes":
        if delete_todo(task_id):
            console.print(f"[green]Task #{task_id} deleted.[/green]")
        else:
            console.print(f"[red]Task #{task_id} not found.[/red]")


def action_edit_todo() -> None:
    action_list_todos()
    task_id = IntPrompt.ask("\n[cyan]Enter task ID to edit[/cyan]")
    title    = Prompt.ask("[cyan]New title (blank = keep)[/cyan]", default="")
    priority = Prompt.ask(
        "[cyan]New priority (blank = keep)[/cyan]",
        choices=["low", "normal", "high", ""],
        default="",
    )
    due = Prompt.ask("[cyan]New due date YYYY-MM-DD (blank = keep)[/cyan]", default="")
    if edit_todo(task_id, title=title or None, priority=priority or None, due_date=due or None):
        console.print(f"[green]Task #{task_id} updated.[/green]")
    else:
        console.print(f"[red]Task #{task_id} not found.[/red]")


# ─────────────────────────────────────────────────────────────
# EMAIL ACTIONS
# ─────────────────────────────────────────────────────────────

def _require_outlook() -> bool:
    if not OUTLOOK_AVAILABLE:
        console.print("[red]Outlook (win32com) not available. Make sure Outlook is installed.[/red]")
        return False
    return True


def action_read_emails() -> None:
    if not _require_outlook():
        return
    console.print("\n[bold blue]Fetching recent emails…[/bold blue]\n")
    try:
        emails = get_recent_emails(max_count=20)
        display_emails(emails)
    except Exception as e:
        console.print(f"[red]Error: {e}[/red]")
        console.print("[dim]Make sure Microsoft Outlook is installed and open.[/dim]")


def action_email_detail() -> None:
    if not _require_outlook():
        return
    console.print("\n[bold blue]Fetching recent emails…[/bold blue]\n")
    try:
        emails = get_recent_emails(max_count=20)
        if not emails:
            console.print("[dim]No emails found.[/dim]")
            return
        display_emails(emails)
        idx = IntPrompt.ask("[cyan]Enter email number to read in full[/cyan]")
        if not (1 <= idx <= len(emails)):
            console.print("[red]Invalid selection.[/red]")
            return
        entry_id = emails[idx - 1]["entry_id"]
        detail = get_email_detail(entry_id)
        if detail:
            console.print(Panel(
                f"[bold]From:[/bold]     {detail['sender']} <{detail['sender_email']}>\n"
                f"[bold]Subject:[/bold]  {detail['subject']}\n"
                f"[bold]Received:[/bold] {detail['received']}\n\n"
                f"{detail['body_preview']}",
                title="[bold]Email Detail[/bold]",
                border_style="cyan",
            ))
            mark_read = Prompt.ask("[cyan]Mark as read? (yes/no)[/cyan]", default="yes")
            if mark_read.lower() == "yes":
                mark_as_read(entry_id)
                console.print("[green]Marked as read.[/green]")
        else:
            console.print("[red]Could not fetch email detail.[/red]")
    except Exception as e:
        console.print(f"[red]Error: {e}[/red]")


def action_send_email() -> None:
    if not _require_outlook():
        return
    console.print("\n[bold]Compose a new email[/bold]\n")
    to      = Prompt.ask("[cyan]To[/cyan] (semicolon-separated)")
    cc      = Prompt.ask("[cyan]CC[/cyan] (leave blank if none)", default="")
    subject = Prompt.ask("[cyan]Subject[/cyan]")
    console.print("[cyan]Body[/cyan] (type your message, end with a line containing just '.')")
    lines: list[str] = []
    while True:
        line = input()
        if line.strip() == ".":
            break
        lines.append(line)
    body = "\n".join(lines)
    confirm = Prompt.ask(f"\n[yellow]Send to {to}? (yes/no)[/yellow]", default="yes")
    if confirm.lower() == "yes":
        try:
            send_email(to, subject, body, cc=cc)
            console.print("[green]Email sent.[/green]")
        except Exception as e:
            console.print(f"[red]Failed to send: {e}[/red]")


def action_reply_email() -> None:
    if not _require_outlook():
        return
    console.print("\n[bold blue]Fetching recent emails…[/bold blue]\n")
    try:
        emails = get_recent_emails(max_count=20)
        if not emails:
            console.print("[dim]No emails found.[/dim]")
            return
        display_emails(emails)
        idx = IntPrompt.ask("[cyan]Enter email number to reply to[/cyan]")
        if not (1 <= idx <= len(emails)):
            console.print("[red]Invalid selection.[/red]")
            return
        reply_all = Prompt.ask("[cyan]Reply All? (yes/no)[/cyan]", default="no")
        console.print("[cyan]Your reply[/cyan] (end with a line containing just '.')")
        lines: list[str] = []
        while True:
            line = input()
            if line.strip() == ".":
                break
            lines.append(line)
        body = "\n".join(lines)
        entry_id = emails[idx - 1]["entry_id"]
        reply_to_email(entry_id, body, reply_all=(reply_all.lower() == "yes"))
        console.print("[green]Reply sent.[/green]")
    except Exception as e:
        console.print(f"[red]Error: {e}[/red]")


def action_forward_email() -> None:
    if not _require_outlook():
        return
    console.print("\n[bold blue]Fetching recent emails…[/bold blue]\n")
    try:
        emails = get_recent_emails(max_count=20)
        if not emails:
            console.print("[dim]No emails found.[/dim]")
            return
        display_emails(emails)
        idx = IntPrompt.ask("[cyan]Enter email number to forward[/cyan]")
        if not (1 <= idx <= len(emails)):
            console.print("[red]Invalid selection.[/red]")
            return
        to   = Prompt.ask("[cyan]Forward to[/cyan]")
        note = Prompt.ask("[cyan]Add a note (leave blank for none)[/cyan]", default="")
        entry_id = emails[idx - 1]["entry_id"]
        forward_email(entry_id, to, note=note)
        console.print(f"[green]Forwarded to {to}.[/green]")
    except Exception as e:
        console.print(f"[red]Error: {e}[/red]")


# ─────────────────────────────────────────────────────────────
# CALENDAR ACTIONS
# ─────────────────────────────────────────────────────────────

def action_today_calendar() -> None:
    if not _require_outlook():
        return
    console.print("\n[bold magenta]Today's meetings[/bold magenta]\n")
    try:
        events = get_today_events()
        display_events(events)
        if not events:
            console.print("[dim]No meetings today.[/dim]")
    except Exception as e:
        console.print(f"[red]Error reading calendar: {e}[/red]")


def action_upcoming_calendar() -> None:
    if not _require_outlook():
        return
    days = IntPrompt.ask("\n[cyan]Show events for how many days ahead?[/cyan]", default=7)
    console.print(f"\n[bold magenta]Upcoming events — next {days} days[/bold magenta]\n")
    try:
        events = get_upcoming_events(days=days)
        display_events(events)
        if not events:
            console.print("[dim]No events in that range.[/dim]")
    except Exception as e:
        console.print(f"[red]Error reading calendar: {e}[/red]")


# ─────────────────────────────────────────────────────────────
# TEAMS ACTIONS
# ─────────────────────────────────────────────────────────────

def _get_webhook_url() -> str | None:
    """Return a webhook URL — pick saved or enter new."""
    webhooks = get_saved_webhooks()
    if webhooks:
        console.print("\n[bold]Saved webhooks:[/bold]")
        names = list(webhooks.keys())
        for i, name in enumerate(names, 1):
            console.print(f"  {i}. {name}")
        console.print(f"  {len(names) + 1}. Enter a new webhook URL")
        choice = IntPrompt.ask("[cyan]Choose[/cyan]", default=1)
        if 1 <= choice <= len(names):
            return webhooks[names[choice - 1]]

    url = Prompt.ask("[cyan]Paste your Teams Incoming Webhook URL[/cyan]")
    name = Prompt.ask("[cyan]Give this webhook a name (e.g. 'General channel')[/cyan]", default="default")
    save_webhook(name, url)
    console.print(f"[green]Webhook '{name}' saved.[/green]")
    return url


def action_teams_send() -> None:
    console.print("\n[bold]Send a message to Teams[/bold]\n")
    url = _get_webhook_url()
    if not url:
        return
    title = Prompt.ask("[cyan]Message title (leave blank for none)[/cyan]", default="")
    console.print("[cyan]Message[/cyan] (end with a line containing just '.')")
    lines: list[str] = []
    while True:
        line = input()
        if line.strip() == ".":
            break
        lines.append(line)
    message = "\n".join(lines)
    try:
        send_message(url, message, title=title)
        console.print("[green]Message sent to Teams.[/green]")
    except Exception as e:
        console.print(f"[red]Failed: {e}[/red]")


def action_teams_briefing() -> None:
    console.print("\n[bold blue]Generating briefing and sending to Teams…[/bold blue]\n")
    url = _get_webhook_url()
    if not url:
        return
    b = generate_briefing()
    try:
        send_briefing_to_teams(b["summary_text"], url)
        console.print("[green]Daily briefing posted to Teams.[/green]")
    except Exception as e:
        console.print(f"[red]Failed: {e}[/red]")


# ─────────────────────────────────────────────────────────────
# BRIEFING + SCHEDULER
# ─────────────────────────────────────────────────────────────

def action_briefing() -> None:
    console.print("\n[bold blue]Generating your daily briefing…[/bold blue]\n")
    b = generate_briefing()
    console.print(Panel(b["summary_text"], title="[bold]Daily Briefing[/bold]", border_style="blue"))


def _scheduled_briefing() -> None:
    b = generate_briefing()
    console.print("\n")
    console.print(Panel(b["summary_text"], title="[bold]Scheduled Morning Briefing[/bold]", border_style="blue"))


def action_auto_schedule() -> None:
    run_time = Prompt.ask("[cyan]Run daily briefing at what time? (HH:MM, 24h)[/cyan]", default="08:00")
    also_teams = Prompt.ask("[cyan]Also post to Teams? (yes/no)[/cyan]", default="no")
    teams_url: str | None = None
    if also_teams.lower() == "yes":
        teams_url = _get_webhook_url()

    def _job():
        _scheduled_briefing()
        if teams_url:
            try:
                b = generate_briefing()
                send_briefing_to_teams(b["summary_text"], teams_url)
            except Exception:
                pass

    schedule.every().day.at(run_time).do(_job)
    console.print(f"[green]Scheduled daily briefing at {run_time}. Running in background…[/green]")
    console.print("[dim]Press Ctrl+C or choose Exit to stop.[/dim]")

    def _run():
        while True:
            schedule.run_pending()
            time.sleep(30)

    t = threading.Thread(target=_run, daemon=True)
    t.start()


# ─────────────────────────────────────────────────────────────
# MAIN MENU
# ─────────────────────────────────────────────────────────────

MENU = """
[bold cyan]Daily Agent[/bold cyan] -- What would you like to do?

  [bold magenta]--- OVERVIEW ---[/bold magenta]
   [bold]1.[/bold]  Daily briefing (emails + todos + calendar)

  [bold magenta]--- TODOS ---[/bold magenta]
   [bold]2.[/bold]  List all todos
   [bold]3.[/bold]  Add a todo
   [bold]4.[/bold]  Complete a todo
   [bold]5.[/bold]  Delete a todo
   [bold]6.[/bold]  Edit a todo

  [bold magenta]--- EMAIL ---[/bold magenta]
   [bold]7.[/bold]  Read recent emails
   [bold]8.[/bold]  Read an email in full detail
   [bold]9.[/bold]  Send a new email
   [bold]10.[/bold] Reply to an email
   [bold]11.[/bold] Forward an email

  [bold magenta]--- CALENDAR ---[/bold magenta]
   [bold]12.[/bold] Today's meetings
   [bold]13.[/bold] Upcoming events (next N days)

  [bold magenta]--- TEAMS ---[/bold magenta]
   [bold]14.[/bold] Send a message to Teams
   [bold]15.[/bold] Post daily briefing to Teams

  [bold magenta]--- SETTINGS ---[/bold magenta]
   [bold]16.[/bold] Schedule automatic morning briefing
   [bold]0.[/bold]  Exit
"""

ACTIONS: dict[str, object] = {
    "1":  action_briefing,
    "2":  action_list_todos,
    "3":  action_add_todo,
    "4":  action_complete_todo,
    "5":  action_delete_todo,
    "6":  action_edit_todo,
    "7":  action_read_emails,
    "8":  action_email_detail,
    "9":  action_send_email,
    "10": action_reply_email,
    "11": action_forward_email,
    "12": action_today_calendar,
    "13": action_upcoming_calendar,
    "14": action_teams_send,
    "15": action_teams_briefing,
    "16": action_auto_schedule,
}


def main() -> None:
    console.print(Panel(
        "[bold]Welcome to your Personal Daily Agent[/bold]\n"
        "[dim]Todos • Emails • Calendar • Teams — all local, no cloud required[/dim]",
        border_style="blue",
        padding=(1, 4),
    ))

    while True:
        console.print(MENU)
        choice = Prompt.ask("[bold]Enter choice[/bold]", default="1")

        if choice == "0":
            console.print("\n[dim]Goodbye! Have a productive day.[/dim]\n")
            break

        action = ACTIONS.get(choice)
        if action:
            try:
                action()
            except KeyboardInterrupt:
                console.print("\n[dim]Action cancelled.[/dim]")
        else:
            console.print("[red]Invalid choice. Please enter 0–16.[/red]")

        console.print("\n[dim]-----------------------------------------[/dim]")


if __name__ == "__main__":
    main()
