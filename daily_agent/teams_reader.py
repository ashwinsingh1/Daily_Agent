"""
Teams Reader — reads chats, mentions, and sends messages via Microsoft Graph API.

Authentication: Device Code Flow using Microsoft's own public client ID.
No Azure portal registration needed — just sign in with your work account.

Setup (one-time, ~30 seconds):
  1. In the Daily Agent UI, go to Teams > Setup and click "Sign In".
  2. A code appears (e.g. ABCD1234). Open aka.ms/devicelogin and enter it.
  3. Sign in with your work Microsoft/Teams account.
  4. Done — tokens are cached locally and auto-refreshed.
"""

from __future__ import annotations
import json
import time
import urllib.request
import urllib.parse
import urllib.error
from pathlib import Path
from typing import Optional

TOKEN_FILE  = Path(__file__).parent / "teams_token.json"

# Microsoft Graph Explorer public client — registered by Microsoft for interactive
# delegated access to Graph APIs. Works with any org/work account tenant.
CLIENT_ID = "de8bc8b5-d9f9-48b1-a8ad-b748da725064"
SCOPES    = "Chat.Read Chat.ReadWrite User.Read User.ReadBasic.All offline_access"
GRAPH_BASE = "https://graph.microsoft.com/v1.0"


# ── Token helpers ─────────────────────────────────────────────

def _load_token() -> Optional[dict]:
    if TOKEN_FILE.exists():
        with open(TOKEN_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return None


def _save_token(data: dict) -> None:
    with open(TOKEN_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def is_configured() -> bool:
    """Return True if we have a valid or refreshable token."""
    t = _load_token()
    if not t:
        return False
    # Has refresh token = configured (even if access token expired)
    return bool(t.get("refresh_token"))


def get_token_status() -> dict:
    t = _load_token()
    if not t:
        return {"state": "not_configured"}
    if t.get("expires_at", 0) > time.time() + 30:
        return {"state": "valid", "user": t.get("user", "")}
    if t.get("refresh_token"):
        return {"state": "needs_refresh", "user": t.get("user", "")}
    return {"state": "expired"}


def _refresh_access_token(refresh_token: str, tenant_id: str) -> dict:
    url  = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
    body = urllib.parse.urlencode({
        "grant_type":    "refresh_token",
        "client_id":     CLIENT_ID,
        "refresh_token": refresh_token,
        "scope":         SCOPES,
    }).encode("utf-8")
    req = urllib.request.Request(url, data=body,
                                  headers={"Content-Type": "application/x-www-form-urlencoded"},
                                  method="POST")
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            return json.loads(resp.read())
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"Token refresh failed: {e.code} {e.read().decode()}") from e


def _get_access_token() -> str:
    t = _load_token()
    if not t:
        raise RuntimeError("Not signed in. Please complete Teams sign-in first.")
    if t.get("expires_at", 0) > time.time() + 30:
        return t["access_token"]
    if not t.get("refresh_token"):
        raise RuntimeError("Session expired. Please sign in again.")
    # Refresh
    tenant_id = t.get("tenant_id", "common")
    new_tokens = _refresh_access_token(t["refresh_token"], tenant_id)
    t["access_token"] = new_tokens["access_token"]
    t["expires_at"]   = time.time() + new_tokens.get("expires_in", 3600)
    if "refresh_token" in new_tokens:
        t["refresh_token"] = new_tokens["refresh_token"]
    _save_token(t)
    return t["access_token"]


# ── Device Code Flow ──────────────────────────────────────────

def start_device_code_flow() -> dict:
    """
    Initiate device code flow. Returns:
      { user_code, device_code, verification_uri, expires_in, interval, message }
    The caller should show user_code + verification_uri to the user.
    """
    url  = "https://login.microsoftonline.com/common/oauth2/v2.0/devicecode"
    body = urllib.parse.urlencode({
        "client_id": CLIENT_ID,
        "scope":     SCOPES,
    }).encode("utf-8")
    req = urllib.request.Request(url, data=body,
                                  headers={"Content-Type": "application/x-www-form-urlencoded"},
                                  method="POST")
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            return json.loads(resp.read())
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"Device code request failed: {e.code} {e.read().decode()}") from e


def poll_device_code(device_code: str, interval: int = 5) -> dict:
    """
    Poll once for a token using the device code.
    Returns:
      {"status": "pending"}                   — user hasn't signed in yet
      {"status": "success", "user": "..."}    — signed in, token saved
      {"status": "error", "detail": "..."}    — expired or denied
    """
    url  = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
    body = urllib.parse.urlencode({
        "grant_type":  "urn:ietf:params:oauth:grant-type:device_code",
        "client_id":   CLIENT_ID,
        "device_code": device_code,
    }).encode("utf-8")
    req = urllib.request.Request(url, data=body,
                                  headers={"Content-Type": "application/x-www-form-urlencoded"},
                                  method="POST")
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read())
    except urllib.error.HTTPError as e:
        err = json.loads(e.read().decode())
        error_code = err.get("error", "")
        if error_code == "authorization_pending":
            return {"status": "pending"}
        if error_code == "slow_down":
            return {"status": "pending"}
        return {"status": "error", "detail": err.get("error_description", error_code)}

    # Decode JWT to get user info (no verification needed — just display)
    user_info = _decode_id_token_claims(data.get("id_token", ""))
    # Extract tenant from token
    tenant_id = user_info.get("tid", "common")
    token_record = {
        "access_token":  data["access_token"],
        "refresh_token": data.get("refresh_token", ""),
        "expires_at":    time.time() + data.get("expires_in", 3600),
        "tenant_id":     tenant_id,
        "user":          user_info.get("upn") or user_info.get("preferred_username") or user_info.get("name", ""),
    }
    _save_token(token_record)
    return {"status": "success", "user": token_record["user"]}


def _decode_id_token_claims(id_token: str) -> dict:
    """Decode JWT payload without verification (display only)."""
    try:
        import base64
        parts = id_token.split(".")
        if len(parts) < 2:
            return {}
        payload = parts[1]
        # Add padding
        payload += "=" * (4 - len(payload) % 4)
        return json.loads(base64.urlsafe_b64decode(payload))
    except Exception:
        return {}


def sign_out() -> None:
    if TOKEN_FILE.exists():
        TOKEN_FILE.unlink()


# ── Graph HTTP helper ─────────────────────────────────────────

def _graph(path: str, method: str = "GET", body: dict | None = None) -> dict:
    token = _get_access_token()
    url   = GRAPH_BASE + path
    data  = json.dumps(body).encode("utf-8") if body else None
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type":  "application/json",
        "Accept":        "application/json",
    }
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            raw = resp.read()
            return json.loads(raw) if raw else {}
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"Graph {method} {path} → {e.code}: {e.read().decode()}") from e


# ── Public API ────────────────────────────────────────────────

def get_my_chats(limit: int = 20) -> list[dict]:
    data = _graph(f"/me/chats?$top={limit}&$expand=members&$orderby=lastMessagePreview/createdDateTime desc")
    chats = []
    for c in data.get("value", []):
        preview = c.get("lastMessagePreview") or {}
        members = c.get("members", [])
        display_name = c.get("topic") or ""
        if not display_name:
            names = [m.get("displayName", "") for m in members if m.get("displayName")]
            display_name = ", ".join(names) if names else "(No name)"
        chats.append({
            "id":           c["id"],
            "chat_type":    c.get("chatType", ""),
            "display_name": display_name,
            "last_message": (preview.get("body") or {}).get("content", "") if preview else "",
            "last_sender":  ((preview.get("from") or {}).get("user") or {}).get("displayName", "") if preview else "",
            "last_time":    preview.get("createdDateTime", "") if preview else "",
        })
    return chats


def get_chat_messages(chat_id: str, limit: int = 30) -> list[dict]:
    data = _graph(f"/me/chats/{chat_id}/messages?$top={limit}")
    messages = []
    for m in data.get("value", []):
        sender_info = (m.get("from") or {}).get("user") or {}
        messages.append({
            "id":           m["id"],
            "sender":       sender_info.get("displayName", "Unknown"),
            "body":         (m.get("body") or {}).get("content", ""),
            "content_type": (m.get("body") or {}).get("contentType", "text"),
            "created_at":   m.get("createdDateTime", ""),
            "is_deleted":   m.get("deletedDateTime") is not None,
        })
    return messages


def get_my_mentions(limit: int = 20) -> list[dict]:
    # Get recent chats and check for messages mentioning the user
    chats_data = _graph("/me/chats?$top=10&$orderby=lastMessagePreview/createdDateTime desc")
    mentions = []
    for c in chats_data.get("value", []):
        chat_id = c["id"]
        try:
            msgs = _graph(f"/me/chats/{chat_id}/messages?$top=20")
            for m in msgs.get("value", []):
                if m.get("mentions"):
                    sender_info = (m.get("from") or {}).get("user") or {}
                    mentions.append({
                        "id":         m["id"],
                        "chat_id":    chat_id,
                        "sender":     sender_info.get("displayName", "Unknown"),
                        "body":       (m.get("body") or {}).get("content", ""),
                        "created_at": m.get("createdDateTime", ""),
                    })
                    if len(mentions) >= limit:
                        return mentions
        except Exception:
            continue
    return mentions


def send_chat_message(chat_id: str, message: str) -> bool:
    _graph(f"/me/chats/{chat_id}/messages", method="POST", body={
        "body": {"content": message, "contentType": "text"}
    })
    return True


def search_users(query: str, limit: int = 10) -> list[dict]:
    q = urllib.parse.quote(query)
    data = _graph(f"/users?$search=\"displayName:{q}\"&$top={limit}&$select=id,displayName,mail&ConsistencyLevel=eventual")
    users = []
    for u in data.get("value", []):
        users.append({
            "id":           u["id"],
            "display_name": u.get("displayName", ""),
            "email":        u.get("mail", ""),
        })
    return users


def get_or_create_chat(user_id: str) -> str:
    """Get or create a 1:1 chat with a user. Returns chat_id."""
    data = _graph("/me/chats?$filter=chatType eq 'oneOnOne'&$expand=members")
    for c in data.get("value", []):
        ids = [m.get("userId", "") for m in c.get("members", [])]
        if user_id in ids:
            return c["id"]
    me_data = _graph("/me?$select=id")
    result = _graph("/chats", method="POST", body={
        "chatType": "oneOnOne",
        "members": [
            {"@odata.type": "#microsoft.graph.aadUserConversationMember",
             "roles": ["owner"],
             "user@odata.bind": f"https://graph.microsoft.com/v1.0/users/{me_data['id']}"},
            {"@odata.type": "#microsoft.graph.aadUserConversationMember",
             "roles": ["owner"],
             "user@odata.bind": f"https://graph.microsoft.com/v1.0/users/{user_id}"},
        ]
    })
    return result["id"]
