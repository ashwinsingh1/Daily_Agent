"""
Slack Messenger — send messages to channels and DMs via Slack Bot Token.

Setup (one-time, ~3 minutes):
  1. Go to https://api.slack.com/apps → Create New App → From scratch.
  2. Name it "Daily Agent", pick your workspace → Create App.
  3. Left sidebar → OAuth & Permissions → Scopes → Bot Token Scopes → Add:
       chat:write        — send messages
       channels:read     — list public channels
       groups:read       — list private channels
       users:read        — list workspace members
       im:write          — open DM channels
  4. Click "Install to Workspace" → Allow.
  5. Copy the "Bot User OAuth Token" (starts with xoxb-).
  6. Paste it in the app under Slack → Setup.

Token is saved in slack_config.json next to this file.
"""

from __future__ import annotations
import json
import urllib.request
import urllib.parse
import urllib.error
from pathlib import Path
from typing import Optional

CONFIG_FILE = Path(__file__).parent / "slack_config.json"
SLACK_API   = "https://slack.com/api"


# ── Config ────────────────────────────────────────────────────

def _load_config() -> dict:
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def _save_config(config: dict) -> None:
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2)


def save_token(token: str) -> None:
    cfg = _load_config()
    cfg["bot_token"] = token
    _save_config(cfg)


def get_token() -> Optional[str]:
    return _load_config().get("bot_token")


def is_configured() -> bool:
    t = get_token()
    return bool(t and t.startswith("xoxb-"))


# ── Slack API helper ──────────────────────────────────────────

def _slack(method: str, payload: dict | None = None, http_method: str = "POST") -> dict:
    token = get_token()
    if not token:
        raise RuntimeError("Slack not configured. Please add your Bot Token first.")
    url = f"{SLACK_API}/{method}"
    data = json.dumps(payload or {}).encode("utf-8")
    req = urllib.request.Request(
        url, data=data,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type":  "application/json; charset=utf-8",
        },
        method=http_method,
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            result = json.loads(resp.read())
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"Slack API {method} failed: {e.code} {e.read().decode()}") from e

    if not result.get("ok"):
        raise RuntimeError(f"Slack error: {result.get('error', 'unknown')}")
    return result


# ── Public API ────────────────────────────────────────────────

def test_auth() -> dict:
    """Verify token and return bot info."""
    result = _slack("auth.test")
    return {
        "user":      result.get("user", ""),
        "team":      result.get("team", ""),
        "user_id":   result.get("user_id", ""),
        "team_id":   result.get("team_id", ""),
    }


def list_channels(limit: int = 50) -> list[dict]:
    """List public and private channels the bot has access to."""
    result = _slack("conversations.list", {
        "types":           "public_channel,private_channel",
        "exclude_archived": True,
        "limit":           limit,
    })
    channels = []
    for c in result.get("channels", []):
        channels.append({
            "id":         c["id"],
            "name":       c.get("name", ""),
            "is_private": c.get("is_private", False),
            "is_member":  c.get("is_member", False),
            "topic":      (c.get("topic") or {}).get("value", ""),
            "num_members": c.get("num_members", 0),
        })
    return sorted(channels, key=lambda x: x["name"])


def list_users(limit: int = 100) -> list[dict]:
    """List workspace members (excluding bots)."""
    result = _slack("users.list", {"limit": limit})
    users = []
    for u in result.get("members", []):
        if u.get("is_bot") or u.get("deleted") or u.get("id") == "USLACKBOT":
            continue
        profile = u.get("profile", {})
        users.append({
            "id":           u["id"],
            "name":         u.get("name", ""),
            "display_name": profile.get("display_name") or profile.get("real_name") or u.get("name", ""),
            "real_name":    profile.get("real_name", ""),
            "email":        profile.get("email", ""),
        })
    return sorted(users, key=lambda x: x["display_name"].lower())


def send_channel_message(channel_id: str, message: str) -> bool:
    """Send a message to a channel by channel ID."""
    _slack("chat.postMessage", {
        "channel": channel_id,
        "text":    message,
    })
    return True


def send_dm(user_id: str, message: str) -> bool:
    """Open a DM with a user and send a message."""
    # Open/get the DM channel
    result = _slack("conversations.open", {"users": user_id})
    dm_channel = result["channel"]["id"]
    _slack("chat.postMessage", {
        "channel": dm_channel,
        "text":    message,
    })
    return True
