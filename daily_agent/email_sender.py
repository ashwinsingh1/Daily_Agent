"""
Email Sender — compose, send, and reply to emails via the local Outlook app.
Uses win32com.client — no SMTP credentials needed.
"""

from __future__ import annotations

try:
    import win32com.client
    import pythoncom
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False


def _get_outlook():
    if not OUTLOOK_AVAILABLE:
        raise RuntimeError("pywin32 not installed. Run: pip install pywin32")
    pythoncom.CoInitialize()
    try:
        return win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        return win32com.client.Dispatch("Outlook.Application")


def send_email(to: str, subject: str, body: str, cc: str = "") -> bool:
    """
    Send a new email via Outlook.
    `to` and `cc` can be semicolon-separated addresses.
    Returns True on success.
    """
    app = _get_outlook()
    mail = app.CreateItem(0)  # 0 = olMailItem
    mail.To = to
    if cc:
        mail.CC = cc
    mail.Subject = subject
    mail.Body = body
    mail.Send()
    return True


def reply_to_email(entry_id: str, reply_body: str, reply_all: bool = False) -> bool:
    """
    Reply to an existing email identified by its EntryID.
    Set reply_all=True to Reply All.
    Returns True on success.
    """
    app = _get_outlook()
    ns = app.GetNamespace("MAPI")
    original = ns.GetItemFromID(entry_id)

    reply = original.ReplyAll() if reply_all else original.Reply()
    # Prepend the new text above the quoted original
    reply.Body = reply_body + "\n\n" + reply.Body
    reply.Send()
    return True


def forward_email(entry_id: str, to: str, note: str = "") -> bool:
    """
    Forward an email to one or more recipients.
    `to` can be semicolon-separated.
    Returns True on success.
    """
    app = _get_outlook()
    ns = app.GetNamespace("MAPI")
    original = ns.GetItemFromID(entry_id)

    fwd = original.Forward()
    fwd.To = to
    if note:
        fwd.Body = note + "\n\n" + fwd.Body
    fwd.Send()
    return True


def create_draft(to: str, subject: str, body: str, cc: str = "") -> bool:
    """
    Save an email as a draft in Outlook (does not send).
    Returns True on success.
    """
    app = _get_outlook()
    mail = app.CreateItem(0)
    mail.To = to
    if cc:
        mail.CC = cc
    mail.Subject = subject
    mail.Body = body
    mail.Save()
    return True
