"""
Teams Messenger — sends messages to Microsoft Teams via an Incoming Webhook URL.

Setup (one-time, 2 minutes):
  1. In Teams, go to the channel you want to post to.
  2. Click ··· > Connectors > Incoming Webhook > Configure.
  3. Give it a name (e.g. "Daily Agent") and click Create.
  4. Copy the webhook URL and paste it when the agent asks.
  5. The URL is saved in teams_config.json next to this file.

No API keys, no Azure registration, no login required.
"""

from __future__ import annotations
import json
import urllib.request
import urllib.error
from pathlib import Path

CONFIG_FILE = Path(__file__).parent / "teams_config.json"


def _load_config() -> dict:
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def _save_config(config: dict) -> None:
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2)


def get_saved_webhooks() -> dict[str, str]:
    """Return saved webhook name → URL mapping."""
    return _load_config().get("webhooks", {})


def save_webhook(name: str, url: str) -> None:
    """Save a webhook URL under a friendly name."""
    config = _load_config()
    config.setdefault("webhooks", {})[name] = url
    _save_config(config)


def delete_webhook(name: str) -> bool:
    """Remove a saved webhook by name. Returns True if it existed."""
    config = _load_config()
    webhooks = config.get("webhooks", {})
    if name not in webhooks:
        return False
    del webhooks[name]
    config["webhooks"] = webhooks
    _save_config(config)
    return True


def send_message(webhook_url: str, message: str, title: str = "") -> bool:
    """
    Send a plain-text message to a Teams channel via an Incoming Webhook URL.
    Returns True on success, raises on failure.
    """
    payload: dict = {
        "@type": "MessageCard",
        "@context": "http://schema.org/extensions",
        "text": message,
    }
    if title:
        payload["summary"] = title
        payload["sections"] = [{"activityTitle": title, "activityText": message}]
        payload.pop("text", None)

    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        webhook_url,
        data=data,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            return resp.status == 200
    except urllib.error.HTTPError as e:
        raise RuntimeError(f"Teams webhook returned HTTP {e.code}: {e.reason}") from e
    except urllib.error.URLError as e:
        raise RuntimeError(f"Could not reach Teams webhook: {e.reason}") from e


def send_briefing_to_teams(briefing_text: str, webhook_url: str) -> bool:
    """Send a daily briefing summary to a Teams channel."""
    return send_message(
        webhook_url,
        message=briefing_text,
        title="Daily Briefing",
    )
