"""Calendar CRUD operations against Microsoft Graph API."""

from datetime import datetime, timedelta, timezone
from typing import Any

import httpx


def _iso_or_default(dt_str: str | None, *, offset_hours: int = 0) -> str | None:
    if dt_str:
        return dt_str
    now = datetime.now(timezone.utc) + timedelta(hours=offset_hours)
    return now.strftime("%Y-%m-%dT%H:%M:%S")


def _parse_event(e: dict[str, Any]) -> dict[str, Any]:
    start = e.get("start") or {}
    end = e.get("end") or {}
    return {
        "id": e.get("id", ""),
        "subject": e.get("subject", ""),
        "start": start.get("dateTime", start.get("date", "")),
        "end": end.get("dateTime", end.get("date", "")),
        "is_all_day": e.get("isAllDay", False),
        "location": (e.get("location") or {}).get("displayName", ""),
        "organizer": (
            (e.get("organizer") or {})
            .get("emailAddress", {})
            .get("name", "")
        ),
        "online_meeting_url": (
            (e.get("onlineMeeting") or {})
            .get("joinUrl", "")
        ),
        "reminder_minutes": e.get("reminderMinutesBeforeStart"),
    }


def _build_attendees(emails: list[str] | None) -> list[dict[str, dict[str, str]]] | None:
    if not emails:
        return None
    return [
        {"emailAddress": {"address": email.strip()}, "type": "required"}
        for email in emails
    ]


async def list_calendars(client: httpx.AsyncClient) -> dict[str, Any]:
    """List all user's calendars."""
    try:
        resp = await client.get("/me/calendars")
        resp.raise_for_status()
        data = resp.json()
        calendars = [
            {
                "id": cal.get("id", ""),
                "name": cal.get("name", ""),
                "is_default": cal.get("isDefaultCalendar", False),
            }
            for cal in data.get("value", [])
        ]
        return {"calendars": calendars}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


def _build_event_url(
    client: httpx.AsyncClient,  # noqa: ARG001  kept for consistent signature
    calendar_id: str | None,
    event_id: str | None = None,
) -> str:
    if calendar_id:
        base = f"/me/calendars/{calendar_id}/events"
    else:
        base = "/me/calendar/events"

    if event_id:
        return f"{base}/{event_id}"
    return base


async def list_events(
    client: httpx.AsyncClient,
    calendar_id: str | None = None,
    start_datetime: str | None = None,
    end_datetime: str | None = None,
    limit: int = 50,
) -> dict[str, Any]:
    """List events, optionally filtered by calendar and date range."""
    try:
        url = _build_event_url(client, calendar_id)
        params: dict[str, Any] = {"$top": min(max(limit, 1), 500), "$orderby": "start/dateTime"}

        filters = []
        if start_datetime:
            filters.append(f"start/dateTime ge '{start_datetime}'")
        if end_datetime:
            filters.append(f"end/dateTime le '{end_datetime}'")
        if filters:
            params["$filter"] = " and ".join(filters)

        resp = await client.get(url, params=params)
        resp.raise_for_status()
        data = resp.json()
        events = [_parse_event(e) for e in data.get("value", [])]
        return {"events": events, "count": len(events)}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def create_event(
    client: httpx.AsyncClient,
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
    """Create a calendar event."""
    try:
        url = _build_event_url(client, calendar_id)

        event: dict[str, Any] = {
            "subject": subject,
            "start": {
                "dateTime": start_datetime,
                "timeZone": "Asia/Shanghai",
            },
            "end": {
                "dateTime": end_datetime,
                "timeZone": "Asia/Shanghai",
            },
        }

        if body:
            event["body"] = {"contentType": "text", "content": body}
        if location:
            event["location"] = {"displayName": location}
        if attendees:
            event["attendees"] = _build_attendees(attendees)
        if is_online_meeting:
            event["isOnlineMeeting"] = True
        if reminder_minutes_before_start is not None:
            event["reminderMinutesBeforeStart"] = reminder_minutes_before_start

        resp = await client.post(url, json=event)
        resp.raise_for_status()
        created = resp.json()
        return {"event": _parse_event(created), "created": True}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def update_event(
    client: httpx.AsyncClient,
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
    """Update an existing event. Only provided fields are modified."""
    try:
        url = _build_event_url(client, calendar_id, event_id)
        patch: dict[str, Any] = {}

        if subject is not None:
            patch["subject"] = subject
        if start_datetime is not None:
            patch["start"] = {"dateTime": start_datetime, "timeZone": "Asia/Shanghai"}
        if end_datetime is not None:
            patch["end"] = {"dateTime": end_datetime, "timeZone": "Asia/Shanghai"}
        if body is not None:
            patch["body"] = {"contentType": "text", "content": body}
        if location is not None:
            patch["location"] = {"displayName": location}
        if attendees is not None:
            patch["attendees"] = _build_attendees(attendees)
        if is_online_meeting is not None:
            patch["isOnlineMeeting"] = is_online_meeting
        if reminder_minutes_before_start is not None:
            patch["reminderMinutesBeforeStart"] = reminder_minutes_before_start

        if not patch:
            return {"error": "No fields to update"}

        resp = await client.patch(url, json=patch)
        resp.raise_for_status()
        updated = resp.json()
        return {"event": _parse_event(updated), "updated": True}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def delete_event(
    client: httpx.AsyncClient,
    event_id: str,
    calendar_id: str | None = None,
) -> dict[str, Any]:
    """Delete a calendar event."""
    try:
        url = _build_event_url(client, calendar_id, event_id)
        resp = await client.delete(url)
        resp.raise_for_status()
        return {"deleted": True, "event_id": event_id}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}


async def get_event(
    client: httpx.AsyncClient,
    event_id: str,
    calendar_id: str | None = None,
) -> dict[str, Any]:
    """Get full details of a single event."""
    try:
        url = _build_event_url(client, calendar_id, event_id)
        resp = await client.get(url)
        resp.raise_for_status()
        return {"event": _parse_event(resp.json())}
    except httpx.HTTPStatusError as e:
        return {"error": f"HTTP {e.response.status_code}: {e.response.text[:200]}"}
    except Exception as e:
        return {"error": str(e)}
