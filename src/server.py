"""MCP Server for Outlook Calendar via Microsoft Graph API.

Usage: python3 src/server.py
Requires env vars: OUTLOOK_CLIENT_ID, OUTLOOK_TENANT_ID (optional, defaults to "common")
"""

import sys
from pathlib import Path
from typing import Any

from dotenv import load_dotenv

load_dotenv()

# Support both `python3 src/server.py` (direct) and `python3 -m src.server` (module)
if __package__ is None:
    _src = Path(__file__).resolve().parent
    if str(_src.parent) not in sys.path:
        sys.path.insert(0, str(_src.parent))
    __package__ = "src"

from mcp.server.fastmcp import FastMCP

from .auth import get_graph_client
from . import calendar_tools
from . import todo_tools

mcp = FastMCP("outlook-calendar")


# ---------------------------------------------------------------------------
# Tool registrations
# ---------------------------------------------------------------------------

@mcp.tool()
async def list_calendars() -> dict[str, Any]:
    """List all Outlook calendars the user has access to."""
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed. Check stderr for device code instructions."}
    async with client:
        return await calendar_tools.list_calendars(client)


@mcp.tool()
async def list_events(
    calendar_id: str | None = None,
    start_datetime: str | None = None,
    end_datetime: str | None = None,
    limit: int = 50,
) -> dict[str, Any]:
    """List calendar events, optionally filtered by calendar, date range, and limit.

    Args:
        calendar_id: Specific calendar ID (uses default calendar if omitted).
        start_datetime: ISO 8601 start datetime (e.g., "2026-07-10T00:00:00").
        end_datetime: ISO 8601 end datetime.
        limit: Max events to return (1-500, default 50).
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await calendar_tools.list_events(
            client,
            calendar_id=calendar_id,
            start_datetime=start_datetime,
            end_datetime=end_datetime,
            limit=limit,
        )


@mcp.tool()
async def create_event(
    subject: str,
    start_datetime: str,
    end_datetime: str,
    calendar_id: str | None = None,
    body: str | None = None,
    location: str | None = None,
    attendees: list[str] | None = None,
    is_online_meeting: bool = False,
    reminder_minutes_before_start: int | None = None,
) -> dict[str, Any]:
    """Create a new calendar event.

    Args:
        subject: Event title.
        start_datetime: ISO 8601 start datetime.
        end_datetime: ISO 8601 end datetime.
        calendar_id: Target calendar (uses default if omitted).
        body: Event description (plain text).
        location: Event location.
        attendees: List of attendee email addresses.
        is_online_meeting: Create as Teams online meeting.
        reminder_minutes_before_start: Reminder lead time in minutes.
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await calendar_tools.create_event(
            client,
            subject=subject,
            start_datetime=start_datetime,
            end_datetime=end_datetime,
            calendar_id=calendar_id,
            body=body,
            location=location,
            attendees=attendees,
            is_online_meeting=is_online_meeting,
            reminder_minutes_before_start=reminder_minutes_before_start,
        )


@mcp.tool()
async def update_event(
    event_id: str,
    calendar_id: str | None = None,
    subject: str | None = None,
    start_datetime: str | None = None,
    end_datetime: str | None = None,
    body: str | None = None,
    location: str | None = None,
    attendees: list[str] | None = None,
    is_online_meeting: bool | None = None,
    reminder_minutes_before_start: int | None = None,
) -> dict[str, Any]:
    """Update an existing event. Only provided fields are modified.

    Args:
        event_id: The ID of the event to update.
        calendar_id: Calendar containing the event (uses default if omitted).
        subject: New event title.
        start_datetime: New ISO 8601 start datetime.
        end_datetime: New ISO 8601 end datetime.
        body: New event description.
        location: New event location.
        attendees: New list of attendee emails.
        is_online_meeting: Toggle Teams online meeting.
        reminder_minutes_before_start: New reminder lead time.
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await calendar_tools.update_event(
            client,
            event_id=event_id,
            calendar_id=calendar_id,
            subject=subject,
            start_datetime=start_datetime,
            end_datetime=end_datetime,
            body=body,
            location=location,
            attendees=attendees,
            is_online_meeting=is_online_meeting,
            reminder_minutes_before_start=reminder_minutes_before_start,
        )


@mcp.tool()
async def delete_event(
    event_id: str,
    calendar_id: str | None = None,
) -> dict[str, Any]:
    """Delete a calendar event.

    Args:
        event_id: The ID of the event to delete.
        calendar_id: Calendar containing the event (uses default if omitted).
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await calendar_tools.delete_event(
            client,
            event_id=event_id,
            calendar_id=calendar_id,
        )


@mcp.tool()
async def get_event(
    event_id: str,
    calendar_id: str | None = None,
) -> dict[str, Any]:
    """Get full details of a single event.

    Args:
        event_id: The ID of the event to retrieve.
        calendar_id: Calendar containing the event (uses default if omitted).
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await calendar_tools.get_event(
            client,
            event_id=event_id,
            calendar_id=calendar_id,
        )


# ---------------------------------------------------------------------------
# To Do task tools
# ---------------------------------------------------------------------------

@mcp.tool()
async def list_task_lists() -> dict[str, Any]:
    """List all Microsoft To Do task lists."""
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await todo_tools.list_task_lists(client)


@mcp.tool()
async def list_tasks(
    list_id: str | None = None,
    status: str | None = None,
    limit: int = 50,
) -> dict[str, Any]:
    """List tasks, optionally filtered by list and status.

    Args:
        list_id: Specific task list ID (uses default "Tasks" list if omitted).
        status: Filter by status: notStarted, inProgress, completed, waitingOnOthers, deferred.
        limit: Max tasks to return (1-200, default 50).
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await todo_tools.list_tasks(
            client,
            list_id=list_id,
            status=status,
            limit=limit,
        )


@mcp.tool()
async def create_task(
    title: str,
    list_id: str | None = None,
    body: str | None = None,
    due_datetime: str | None = None,
    importance: str = "normal",
    reminder_datetime: str | None = None,
    status: str = "notStarted",
) -> dict[str, Any]:
    """Create a new task.

    Args:
        title: Task title.
        list_id: Target task list (uses default "Tasks" if omitted).
        body: Task description/notes.
        due_datetime: ISO 8601 due datetime.
        importance: low, normal, high.
        reminder_datetime: ISO 8601 reminder datetime.
        status: notStarted, inProgress, completed, waitingOnOthers, deferred.
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await todo_tools.create_task(
            client,
            title=title,
            list_id=list_id,
            body=body,
            due_datetime=due_datetime,
            importance=importance,
            reminder_datetime=reminder_datetime,
            status=status,
        )


@mcp.tool()
async def update_task(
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

    Args:
        task_id: The ID of the task to update.
        list_id: Task list containing the task.
        title: New task title.
        body: New task description.
        due_datetime: New ISO 8601 due datetime.
        importance: low, normal, high.
        status: notStarted, inProgress, completed, waitingOnOthers, deferred.
        reminder_datetime: New ISO 8601 reminder datetime.
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await todo_tools.update_task(
            client,
            task_id=task_id,
            list_id=list_id,
            title=title,
            body=body,
            due_datetime=due_datetime,
            importance=importance,
            status=status,
            reminder_datetime=reminder_datetime,
        )


@mcp.tool()
async def delete_task(
    task_id: str,
    list_id: str | None = None,
) -> dict[str, Any]:
    """Delete a task.

    Args:
        task_id: The ID of the task to delete.
        list_id: Task list containing the task.
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await todo_tools.delete_task(
            client,
            task_id=task_id,
            list_id=list_id,
        )


@mcp.tool()
async def get_task(
    task_id: str,
    list_id: str | None = None,
) -> dict[str, Any]:
    """Get full details of a single task.

    Args:
        task_id: The ID of the task to retrieve.
        list_id: Task list containing the task.
    """
    client = await get_graph_client()
    if client is None:
        return {"error": "Authentication failed."}
    async with client:
        return await todo_tools.get_task(
            client,
            task_id=task_id,
            list_id=list_id,
        )


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import asyncio

    async def _pre_auth() -> None:
        print("Outlook Calendar MCP Server starting...", file=sys.stderr)
        client = await get_graph_client()
        if client is None:
            print("FATAL: Authentication failed. Server cannot start.", file=sys.stderr)
            sys.exit(1)
        await client.aclose()
        print("Authentication successful. Server ready.", file=sys.stderr)

    asyncio.run(_pre_auth())
    mcp.run(transport="stdio")
