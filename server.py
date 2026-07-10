"""
Daily Agent — FastAPI backend
Run with: python server.py
Then open: http://localhost:8000
"""

from __future__ import annotations
import sys
import os

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "daily_agent"))

from fastapi import FastAPI, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from typing import Optional
import traceback

app = FastAPI(title="Daily Agent API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

assets_dir = os.path.join(os.path.dirname(__file__), "assets")
if os.path.isdir(assets_dir):
    app.mount("/assets", StaticFiles(directory=assets_dir), name="assets")

# ── Pydantic models ──────────────────────────────────────────

class SlackTokenSave(BaseModel):
    token: str

class SlackChannelMessage(BaseModel):
    channel_id: str
    message: str

class SlackDMMessage(BaseModel):
    user_id: str
    message: str

class TeamsWebhookSave(BaseModel):
    name: str
    url: str

class TeamsWebhookSend(BaseModel):
    name: str
    message: str
    title: str = ""

class TodoCreate(BaseModel):
    title: str
    priority: str = "normal"
    due_date: Optional[str] = None

class TodoEdit(BaseModel):
    title: Optional[str] = None
    priority: Optional[str] = None
    due_date: Optional[str] = None

class EmailSend(BaseModel):
    to: str
    subject: str
    body: str
    cc: str = ""

class EmailReply(BaseModel):
    entry_id: str
    body: str
    reply_all: bool = False

class EmailForward(BaseModel):
    entry_id: str
    to: str
    note: str = ""


# ── Briefing ─────────────────────────────────────────────────

@app.get("/api/briefing")
def get_briefing():
    try:
        from briefing import generate_briefing
        b = generate_briefing()
        return b
    except Exception as e:
        raise HTTPException(500, detail=traceback.format_exc())


# ── Todos ─────────────────────────────────────────────────────

@app.get("/api/todos")
def list_todos():
    from todo_manager import list_todos as _list
    return _list()

@app.post("/api/todos")
def add_todo(data: TodoCreate):
    from todo_manager import add_todo as _add
    return _add(data.title, priority=data.priority, due_date=data.due_date)

@app.patch("/api/todos/{task_id}/complete")
def complete_todo(task_id: int):
    from todo_manager import complete_todo as _complete
    if not _complete(task_id):
        raise HTTPException(404, detail="Task not found")
    return {"ok": True}

@app.patch("/api/todos/{task_id}")
def edit_todo(task_id: int, data: TodoEdit):
    from todo_manager import edit_todo as _edit
    if not _edit(task_id, title=data.title, priority=data.priority, due_date=data.due_date):
        raise HTTPException(404, detail="Task not found")
    return {"ok": True}

@app.delete("/api/todos/{task_id}")
def delete_todo(task_id: int):
    from todo_manager import delete_todo as _delete
    if not _delete(task_id):
        raise HTTPException(404, detail="Task not found")
    return {"ok": True}


# ── Emails ────────────────────────────────────────────────────

@app.get("/api/emails")
def get_emails(unread_only: bool = False, limit: int = 20):
    try:
        from email_reader import get_unread_emails, get_recent_emails
        emails = get_unread_emails(limit) if unread_only else get_recent_emails(limit)
        return emails
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.get("/api/emails/{entry_id}")
def get_email(entry_id: str):
    try:
        from email_reader import get_email_detail
        detail = get_email_detail(entry_id)
        if not detail:
            raise HTTPException(404, detail="Email not found")
        return detail
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.post("/api/emails/{entry_id}/read")
def mark_read(entry_id: str):
    from email_reader import mark_as_read
    mark_as_read(entry_id)
    return {"ok": True}

@app.post("/api/emails/send")
def send_email(data: EmailSend):
    try:
        from email_sender import send_email as _send
        _send(data.to, data.subject, data.body, cc=data.cc)
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.post("/api/emails/reply")
def reply_email(data: EmailReply):
    try:
        from email_sender import reply_to_email
        reply_to_email(data.entry_id, data.body, reply_all=data.reply_all)
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.post("/api/emails/forward")
def forward_email(data: EmailForward):
    try:
        from email_sender import forward_email as _fwd
        _fwd(data.entry_id, data.to, note=data.note)
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, detail=str(e))


# ── Calendar ──────────────────────────────────────────────────

@app.get("/api/calendar/today")
def today_events():
    try:
        from calendar_reader import get_today_events
        return get_today_events()
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.get("/api/calendar/upcoming")
def upcoming_events(days: int = 7):
    try:
        from calendar_reader import get_upcoming_events
        return get_upcoming_events(days=days)
    except Exception as e:
        raise HTTPException(500, detail=str(e))


# ── Teams Webhooks ────────────────────────────────────────────

@app.get("/api/teams/webhooks")
def teams_get_webhooks():
    from teams_messenger import get_saved_webhooks
    webhooks = get_saved_webhooks()
    return [{"name": k, "url": v} for k, v in webhooks.items()]

@app.post("/api/teams/webhooks")
def teams_save_webhook(data: TeamsWebhookSave):
    try:
        from teams_messenger import save_webhook
        save_webhook(data.name, data.url)
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.delete("/api/teams/webhooks/{name}")
def teams_delete_webhook(name: str):
    from teams_messenger import delete_webhook
    if not delete_webhook(name):
        raise HTTPException(404, detail="Webhook not found")
    return {"ok": True}

@app.post("/api/teams/send")
def teams_send(data: TeamsWebhookSend):
    try:
        from teams_messenger import get_saved_webhooks, send_message
        webhooks = get_saved_webhooks()
        if data.name not in webhooks:
            raise HTTPException(404, detail="Webhook not found")
        send_message(webhooks[data.name], data.message, title=data.title)
        return {"ok": True}
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, detail=str(e))


# ── Slack ─────────────────────────────────────────────────────

@app.get("/api/slack/status")
def slack_status():
    from slack_messenger import is_configured, test_auth, get_token
    if not is_configured():
        return {"configured": False}
    try:
        info = test_auth()
        return {"configured": True, **info}
    except Exception as e:
        return {"configured": False, "error": str(e)}

@app.post("/api/slack/setup")
def slack_setup(data: SlackTokenSave):
    try:
        from slack_messenger import save_token, test_auth
        save_token(data.token)
        info = test_auth()
        return {"ok": True, **info}
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.get("/api/slack/channels")
def slack_channels():
    try:
        from slack_messenger import list_channels
        return list_channels()
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.get("/api/slack/users")
def slack_users():
    try:
        from slack_messenger import list_users
        return list_users()
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.post("/api/slack/send/channel")
def slack_send_channel(data: SlackChannelMessage):
    try:
        from slack_messenger import send_channel_message
        send_channel_message(data.channel_id, data.message)
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, detail=str(e))

@app.post("/api/slack/send/dm")
def slack_send_dm(data: SlackDMMessage):
    try:
        from slack_messenger import send_dm
        send_dm(data.user_id, data.message)
        return {"ok": True}
    except Exception as e:
        raise HTTPException(500, detail=str(e))


# ── Serve frontend ────────────────────────────────────────────

@app.get("/", response_class=HTMLResponse)
def serve_ui():
    html_path = os.path.join(os.path.dirname(__file__), "index.html")
    with open(html_path, encoding="utf-8") as f:
        return f.read()


if __name__ == "__main__":
    import uvicorn
    print("\n  Daily Agent is running at http://localhost:8000\n")
    uvicorn.run("server:app", host="127.0.0.1", port=8000, reload=False)
