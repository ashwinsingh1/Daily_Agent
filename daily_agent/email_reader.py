"""
Email Reader — reads from the locally installed Microsoft Outlook app
using win32com.client (no internet / API keys required).
"""

from __future__ import annotations
import textwrap
from datetime import datetime

try:
    import win32com.client
    import pythoncom
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False


def _get_outlook():
    if not OUTLOOK_AVAILABLE:
        raise RuntimeError("pywin32 is not installed. Run: pip install pywin32")
    pythoncom.CoInitialize()
    try:
        # Latch onto the already-running Outlook instance
        app = win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        app = win32com.client.Dispatch("Outlook.Application")
    return app.GetNamespace("MAPI")


def _folder_inbox(namespace):
    # 6 = olFolderInbox
    return namespace.GetDefaultFolder(6)


def get_unread_emails(max_count: int = 20) -> list[dict]:
    """
    Return up to `max_count` unread emails from the Outlook Inbox,
    sorted newest-first.
    """
    ns = _get_outlook()
    inbox = _folder_inbox(ns)
    messages = inbox.Items
    messages.Sort("[ReceivedTime]", True)  # descending

    results = []
    for msg in messages:
        if len(results) >= max_count:
            break
        try:
            if msg.UnRead:
                results.append(_msg_to_dict(msg))
        except Exception:
            continue
    return results


def get_recent_emails(max_count: int = 20) -> list[dict]:
    """
    Return up to `max_count` recent emails (read + unread) from Inbox,
    sorted newest-first.
    """
    ns = _get_outlook()
    inbox = _folder_inbox(ns)
    messages = inbox.Items
    messages.Sort("[ReceivedTime]", True)

    results = []
    for msg in messages:
        if len(results) >= max_count:
            break
        try:
            results.append(_msg_to_dict(msg))
        except Exception:
            continue
    return results


def get_email_detail(entry_id: str) -> dict | None:
    """Fetch full body of a specific email by its EntryID."""
    ns = _get_outlook()
    try:
        msg = ns.GetItemFromID(entry_id)
        return _msg_to_dict(msg, full_body=True)
    except Exception:
        return None


def mark_as_read(entry_id: str) -> bool:
    """Mark an email as read."""
    ns = _get_outlook()
    try:
        msg = ns.GetItemFromID(entry_id)
        msg.UnRead = False
        msg.Save()
        return True
    except Exception:
        return False


def _msg_to_dict(msg, full_body: bool = False) -> dict:
    received = getattr(msg, "ReceivedTime", None)
    if received:
        try:
            received = str(received)
        except Exception:
            received = "unknown"

    body = getattr(msg, "Body", "") or ""
    if not full_body:
        # Truncate preview to first 300 chars
        body = textwrap.shorten(body.strip(), width=300, placeholder="…")

    return {
        "entry_id": getattr(msg, "EntryID", ""),
        "subject": getattr(msg, "Subject", "(no subject)"),
        "sender": getattr(msg, "SenderName", "Unknown"),
        "sender_email": getattr(msg, "SenderEmailAddress", ""),
        "received": received,
        "unread": getattr(msg, "UnRead", False),
        "body_preview": body,
        "has_attachments": getattr(msg, "Attachments", None) and msg.Attachments.Count > 0,
    }


def get_folders() -> list[str]:
    """List all top-level mail folder names."""
    ns = _get_outlook()
    folders = []
    try:
        for store in ns.Stores:
            root = store.GetRootFolder()
            for folder in root.Folders:
                folders.append(f"{store.DisplayName} / {folder.Name}")
    except Exception:
        pass
    return folders
