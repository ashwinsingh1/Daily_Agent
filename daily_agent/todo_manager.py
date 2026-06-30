"""
Todo Manager — stores tasks in a local JSON file.
"""

import json
import os
from datetime import datetime
from pathlib import Path

TODO_FILE = Path(__file__).parent / "todos.json"


def _load() -> list[dict]:
    if not TODO_FILE.exists():
        return []
    with open(TODO_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def _save(tasks: list[dict]) -> None:
    with open(TODO_FILE, "w", encoding="utf-8") as f:
        json.dump(tasks, f, indent=2, ensure_ascii=False)


def list_todos() -> list[dict]:
    """Return all tasks."""
    return _load()


def add_todo(title: str, priority: str = "normal", due_date: str | None = None) -> dict:
    """Add a new task. Returns the created task."""
    tasks = _load()
    task = {
        "id": (max((t["id"] for t in tasks), default=0) + 1),
        "title": title,
        "priority": priority,          # low / normal / high
        "status": "pending",           # pending / done
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "due_date": due_date,
    }
    tasks.append(task)
    _save(tasks)
    return task


def complete_todo(task_id: int) -> bool:
    """Mark a task as done. Returns True if found."""
    tasks = _load()
    for t in tasks:
        if t["id"] == task_id:
            t["status"] = "done"
            t["completed_at"] = datetime.now().isoformat(timespec="seconds")
            _save(tasks)
            return True
    return False


def delete_todo(task_id: int) -> bool:
    """Delete a task. Returns True if found."""
    tasks = _load()
    new_tasks = [t for t in tasks if t["id"] != task_id]
    if len(new_tasks) == len(tasks):
        return False
    _save(new_tasks)
    return True


def pending_todos() -> list[dict]:
    """Return only pending tasks."""
    return [t for t in _load() if t["status"] == "pending"]


def edit_todo(task_id: int, title: str | None = None, priority: str | None = None, due_date: str | None = None) -> bool:
    """Edit a task's fields. Returns True if found."""
    tasks = _load()
    for t in tasks:
        if t["id"] == task_id:
            if title is not None:
                t["title"] = title
            if priority is not None:
                t["priority"] = priority
            if due_date is not None:
                t["due_date"] = due_date
            _save(tasks)
            return True
    return False
