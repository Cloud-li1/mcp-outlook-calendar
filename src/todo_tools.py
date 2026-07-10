"""Microsoft To Do task CRUD operations against Microsoft Graph API."""

from typing import Any

import httpx


async def _resolve_list_id(client: httpx.AsyncClient, list_id: str | None) -> str | None:
    """Resolve list_id: if None, return the default task list ID."""
    if list_id:
        return list_id

    resp = await client.get("/me/todo/lists")
    if resp.status_code != 200:
        return None
    data = resp.json()
    lists = data.get("value", [])

    # Prefer the well-known default list named "Tasks"
    for lst in lists:
        if lst.get("wellknownListName") == "defaultList":
            return lst["id"]

    # Fallback: first available list
    return lists[0]["id"] if lists else None


def _parse_task(t: dict[str, Any]) -> dict[str, Any]:
    due = t.get("dueDateTime") or {}
    reminder = t.get("reminderDateTime") or {}
    body = t.get("body") or {}
    return {
        "id": t.get("id", ""),
        "title": t.get("title", ""),
        "status": t.get("status", "notStarted"),
        "importance": t.get("importance", "normal"),
        "due": due.get("dateTime", ""),
        "reminder": reminder.get("dateTime", ""),
        "body": body.get("content", ""),
        "created": t.get("createdDateTime", ""),
        "last_modified": t.get("lastModifiedDateTime", ""),
        "is_reminder_on": t.get("isReminderOn", False),
    }


# ---------------------------------------------------------------------------
# Tools
# ---------------------------------------------------------------------------

async def list_task_lists(client: httpx.AsyncClient) -> dict[str, Any]:
    """List all task lists."""
    try:
        resp = await client.get("/me/todo/lists")
        resp.raise_for_status()
        data = resp.json()
        lists = [
            {
                "id": lst.get("id", ""),
                "display_name": lst.get("displayName", ""),
                "is_default": lst.get("wellknownListName") == "defaultList",
            }
            for lst in data.get("value", [])
        ]
        return {"lists": lists}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def list_tasks(
    client: httpx.AsyncClient,
    list_id: str | None = None,
    status: str | None = None,
    limit: int = 50,
) -> dict[str, Any]:
    """List tasks, optionally filtered by list and status.

    status: notStarted, inProgress, completed, waitingOnOthers, deferred
    """
    try:
        lid = await _resolve_list_id(client, list_id)
        if lid is None:
            return {"error": "No task lists found. Create one in Microsoft To Do first."}

        params: dict[str, Any] = {"$top": min(max(limit, 1), 200)}
        if status:
            params["$filter"] = f"status eq '{status}'"

        resp = await client.get(f"/me/todo/lists/{lid}/tasks", params=params)
        resp.raise_for_status()
        data = resp.json()
        tasks = [_parse_task(t) for t in data.get("value", [])]
        return {"tasks": tasks, "count": len(tasks), "list_id": lid}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def create_task(
    client: httpx.AsyncClient,
    title: str,
    list_id: str | None = None,
    body: str | None = None,
    due_datetime: str | None = None,
    importance: str = "normal",
    reminder_datetime: str | None = None,
    status: str = "notStarted",
) -> dict[str, Any]:
    """Create a new task.

    importance: low, normal, high
    status: notStarted, inProgress, completed, waitingOnOthers, deferred
    """
    try:
        lid = await _resolve_list_id(client, list_id)
        if lid is None:
            return {"error": "No task lists found."}

        task: dict[str, Any] = {
            "title": title,
            "importance": importance,
            "status": status,
        }
        if body:
            task["body"] = {"contentType": "text", "content": body}
        if due_datetime:
            task["dueDateTime"] = {
                "dateTime": due_datetime,
                "timeZone": "Asia/Shanghai",
            }
        if reminder_datetime:
            task["reminderDateTime"] = {
                "dateTime": reminder_datetime,
                "timeZone": "Asia/Shanghai",
            }

        resp = await client.post(f"/me/todo/lists/{lid}/tasks", json=task)
        resp.raise_for_status()
        created = resp.json()
        return {"task": _parse_task(created), "created": True}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def update_task(
    client: httpx.AsyncClient,
    task_id: str,
    list_id: str | None = None,
    title: str | None = None,
    body: str | None = None,
    due_datetime: str | None = None,
    importance: str | None = None,
    status: str | None = None,
    reminder_datetime: str | None = None,
) -> dict[str, Any]:
    """Update an existing task. Only provided fields are modified.

    status: notStarted, inProgress, completed, waitingOnOthers, deferred
    importance: low, normal, high
    """
    try:
        lid = await _resolve_list_id(client, list_id)
        if lid is None:
            return {"error": "No task lists found."}

        patch: dict[str, Any] = {}
        if title is not None:
            patch["title"] = title
        if body is not None:
            patch["body"] = {"contentType": "text", "content": body}
        if due_datetime is not None:
            patch["dueDateTime"] = {
                "dateTime": due_datetime,
                "timeZone": "Asia/Shanghai",
            }
        if importance is not None:
            patch["importance"] = importance
        if status is not None:
            patch["status"] = status
        if reminder_datetime is not None:
            patch["reminderDateTime"] = {
                "dateTime": reminder_datetime,
                "timeZone": "Asia/Shanghai",
            }

        if not patch:
            return {"error": "No fields to update"}

        resp = await client.patch(
            f"/me/todo/lists/{lid}/tasks/{task_id}", json=patch
        )
        resp.raise_for_status()
        updated = resp.json()
        return {"task": _parse_task(updated), "updated": True}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def delete_task(
    client: httpx.AsyncClient,
    task_id: str,
    list_id: str | None = None,
) -> dict[str, Any]:
    """Delete a task."""
    try:
        lid = await _resolve_list_id(client, list_id)
        if lid is None:
            return {"error": "No task lists found."}

        resp = await client.delete(f"/me/todo/lists/{lid}/tasks/{task_id}")
        resp.raise_for_status()
        return {"deleted": True, "task_id": task_id}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def get_task(
    client: httpx.AsyncClient,
    task_id: str,
    list_id: str | None = None,
) -> dict[str, Any]:
    """Get full details of a single task."""
    try:
        lid = await _resolve_list_id(client, list_id)
        if lid is None:
            return {"error": "No task lists found."}

        resp = await client.get(f"/me/todo/lists/{lid}/tasks/{task_id}")
        resp.raise_for_status()
        return {"task": _parse_task(resp.json())}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}
