# Daily Agent

A fully local personal productivity agent for Windows that manages your todos, reads your Outlook emails, shows your calendar, and posts to Microsoft Teams — all from your machine with no cloud or API keys required.

## Features

- **Daily Briefing** — unread emails + pending todos + today's meetings in one view
- **Todo Manager** — add, complete, edit, delete tasks (stored locally in JSON)
- **Email Reader** — read, reply, forward emails via Outlook desktop
- **Calendar** — today's meetings and upcoming events from Outlook
- **Teams Messaging** — send messages via Incoming Webhook
- **Web UI** — clean light-themed browser interface
- **Terminal UI** — interactive Rich-powered CLI

## Requirements

- Windows 10/11
- Python 3.10+
- Microsoft Outlook (desktop app, must be open for email/calendar features)

## Setup

```bash
pip install pywin32 rich schedule fastapi uvicorn
```

## Run

**Terminal UI:**
```
run_agent.bat
```

**Web UI:**
```
run_web.bat
```
Then open [http://localhost:8000](http://localhost:8000) in your browser.

## Project Structure

```
├── server.py               # FastAPI backend
├── index.html              # Web frontend
├── run_agent.bat           # Launch terminal UI
├── run_web.bat             # Launch web UI
└── daily_agent/
    ├── agent.py            # Terminal menu
    ├── briefing.py         # Daily briefing generator
    ├── todo_manager.py     # Todo CRUD (local JSON)
    ├── email_reader.py     # Outlook email reader
    ├── email_sender.py     # Send / reply / forward emails
    ├── calendar_reader.py  # Outlook calendar
    └── teams_messenger.py  # Teams Incoming Webhook
```

## Notes

- Email and calendar features require **Microsoft Outlook desktop** to be running
- Todos are saved to `daily_agent/todos.json` (excluded from git)
- Teams webhook URLs are saved to `daily_agent/teams_config.json` (excluded from git)
