"""Calendar tools: list, create, update, delete, cancel, decline, availability."""

from __future__ import annotations

from datetime import UTC, datetime, timedelta
from typing import Annotated, Any

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations
from pydantic import Field

from microsoft_outlook_mcp.auth.msal_auth import AuthError
from microsoft_outlook_mcp.context import AppContext
from microsoft_outlook_mcp.graph.client import GraphError
from microsoft_outlook_mcp.tools.util import dumps

DEFAULT_TZ = "UTC"
EVENT_SELECT = "id,subject,start,end,organizer,attendees,body,importance,isCancelled,isAllDay"


def _parse_dt(value: str) -> datetime:
    """Parse an ISO-8601 string into a timezone-aware datetime (UTC if naive)."""
    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=UTC)
    return parsed


def _dt_value(parsed: datetime, time_zone: str) -> dict[str, str]:
    """Graph dateTimeTimeZone: ISO string plus a zone name."""
    return {"dateTime": parsed.isoformat(), "timeZone": time_zone}


def _validate_count(count: int) -> None:
    if not 1 <= count <= 50:
        raise ValueError("count must be between 1 and 50")


def list_events_impl(
    ctx: AppContext,
    count: int = 10,
    startDateTime: str | None = None,
    endDateTime: str | None = None,
) -> str:
    """Lists upcoming events in a date range, ascending by start (max 50)."""
    _validate_count(count)
    start = _parse_dt(startDateTime) if startDateTime else datetime.now(UTC)
    end = _parse_dt(endDateTime) if endDateTime else start + timedelta(days=30)
    if end <= start:
        raise ValueError("endDateTime must be after startDateTime")
    graph = ctx.client()
    filter_expr = (
        f"start/dateTime ge '{start.isoformat()}' and end/dateTime lt '{end.isoformat()}'"
    )
    params = {
        "$top": str(count),
        "$orderby": "start/dateTime asc",
        "$select": EVENT_SELECT,
        "$filter": filter_expr,
    }
    page = graph.get("me/events", params)
    value = page.get("value", []) if isinstance(page, dict) else []
    return dumps({"count": len(value), "events": value})


def create_event_impl(
    ctx: AppContext,
    subject: str,
    start: str,
    end: str,
    attendees: list[str] | None = None,
    body: str | None = None,
    time_zone: str | None = None,
) -> str:
    """Creates a new calendar event."""
    if not subject.strip():
        raise ValueError("subject must not be empty")
    start_dt = _parse_dt(start)
    end_dt = _parse_dt(end)
    if end_dt <= start_dt:
        raise ValueError("end must be after start")
    graph = ctx.client()
    zone = time_zone or DEFAULT_TZ
    event: dict[str, Any] = {
        "subject": subject.strip(),
        "start": _dt_value(start_dt, zone),
        "end": _dt_value(end_dt, zone),
    }
    if body is not None:
        event["body"] = {"contentType": "Text", "content": body}
    if attendees:
        event["attendees"] = [
            {"emailAddress": {"address": address.strip()}, "type": "required"}
            for address in attendees
            if address.strip()
        ]
    created = graph.post("me/events", event)
    created_id = created.get("id") if isinstance(created, dict) else None
    return f"Event created (id: {created_id})."


def update_event_impl(
    ctx: AppContext,
    eventId: str,
    subject: str | None = None,
    start: str | None = None,
    end: str | None = None,
    body: str | None = None,
    attendees: list[str] | None = None,
    importance: str | None = None,
    time_zone: str | None = None,
) -> str:
    """Updates one or more fields of an existing event (PATCH)."""
    if not eventId.strip():
        raise ValueError("eventId must not be empty")
    if importance is not None and importance not in ("normal", "high", "low"):
        raise ValueError("importance must be one of normal, high, low")
    if start and end and _parse_dt(end) <= _parse_dt(start):
        raise ValueError("end must be after start")
    graph = ctx.client()
    zone = time_zone or DEFAULT_TZ
    patch: dict[str, Any] = {}
    if subject is not None:
        patch["subject"] = subject
    if start is not None:
        patch["start"] = _dt_value(_parse_dt(start), zone)
    if end is not None:
        patch["end"] = _dt_value(_parse_dt(end), zone)
    if body is not None:
        patch["body"] = {"contentType": "Text", "content": body}
    if attendees is not None:
        patch["attendees"] = [
            {"emailAddress": {"address": address.strip()}, "type": "required"}
            for address in attendees
            if address.strip()
        ]
    if importance is not None:
        patch["importance"] = importance
    if not patch:
        raise ValueError("Nothing to update: provide at least one field")
    graph.patch(f"me/events/{eventId}", patch)
    return f"Event {eventId} updated."


def delete_event_impl(ctx: AppContext, eventId: str) -> str:
    """Deletes a calendar event."""
    if not eventId.strip():
        raise ValueError("eventId must not be empty")
    graph = ctx.client()
    graph.delete(f"me/events/{eventId}")
    return f"Event {eventId} deleted."


def cancel_event_impl(ctx: AppContext, eventId: str, comment: str | None = None) -> str:
    """Cancels an event (sends cancellation to attendees)."""
    if not eventId.strip():
        raise ValueError("eventId must not be empty")
    graph = ctx.client()
    graph.post(f"me/events/{eventId}/cancel", {"comment": comment or ""})
    return f"Event {eventId} cancelled."


def decline_event_impl(ctx: AppContext, eventId: str, comment: str | None = None) -> str:
    """Declines an event invitation."""
    if not eventId.strip():
        raise ValueError("eventId must not be empty")
    graph = ctx.client()
    graph.post(f"me/events/{eventId}/decline", {"comment": comment or ""})
    return f"Event {eventId} declined."


def check_availability_impl(
    ctx: AppContext,
    startDateTime: str,
    endDateTime: str,
    attendees: list[str] | None = None,
    time_zone: str | None = None,
    availabilityViewInterval: int = 60,
) -> str:
    """Fetches free/busy availability for a set of attendees over a range."""
    if not 5 <= availabilityViewInterval <= 1440:
        raise ValueError("availabilityViewInterval must be between 5 and 1440")
    start = _parse_dt(startDateTime)
    end = _parse_dt(endDateTime)
    if end <= start:
        raise ValueError("endDateTime must be after startDateTime")
    graph = ctx.client()
    schedules = [a.strip() for a in (attendees or []) if a.strip()]
    if not schedules:
        me = graph.get("me")
        if not isinstance(me, dict):
            raise GraphError(500, "unexpected_response", "could not resolve the current user")
        address = me.get("userPrincipalName") or me.get("mail")
        if not isinstance(address, str):
            raise GraphError(500, "unexpected_response", "current user has no resolvable address")
        schedules = [address]
    zone = time_zone or DEFAULT_TZ
    body = {
        "schedules": schedules,
        "startTime": _dt_value(start, zone),
        "endTime": _dt_value(end, zone),
        "availabilityViewInterval": availabilityViewInterval,
    }
    headers = {"Prefer": f'outlook.timezone="{zone}"'}
    result = graph.post("me/calendar/getSchedule", body, headers=headers)
    return dumps(result if isinstance(result, dict) else {"schedules": result})


def register_calendar_tools(server: MCPServer, ctx: AppContext) -> None:
    """Register calendar tools on the MCP server."""

    @server.tool(
        name="list-events",
        title="List events",
        description="Lists upcoming events from your calendar",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def list_events(
        count: Annotated[int, Field(description="Max results, 1-50", ge=1, le=50)] = 10,
        startDateTime: Annotated[str | None, Field(description="ISO-8601 range start")] = None,
        endDateTime: Annotated[
            str | None, Field(description="ISO-8601 range end (default start+30d)")
        ] = None,
    ) -> str:
        """Lists upcoming events from your calendar."""
        try:
            return list_events_impl(ctx, count, startDateTime, endDateTime)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="create-event",
        title="Create event",
        description="Creates a new calendar event",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def create_event(
        subject: Annotated[str, Field(description="Event subject")],
        start: Annotated[str, Field(description="ISO-8601 start time")],
        end: Annotated[str, Field(description="ISO-8601 end time")],
        attendees: Annotated[
            list[str] | None, Field(description="Attendee email addresses")
        ] = None,
        body: Annotated[str | None, Field(description="Event body (plain text)")] = None,
    ) -> str:
        """Creates a new calendar event."""
        try:
            return create_event_impl(ctx, subject, start, end, attendees, body)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="update-event",
        title="Update event",
        description="Updates an existing calendar event",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def update_event(
        eventId: Annotated[str, Field(description="Event id")],
        subject: Annotated[str | None, Field(description="New subject")] = None,
        start: Annotated[str | None, Field(description="ISO-8601 new start")] = None,
        end: Annotated[str | None, Field(description="ISO-8601 new end")] = None,
        body: Annotated[str | None, Field(description="New body (plain text)")] = None,
        attendees: Annotated[
            list[str] | None, Field(description="New attendee email addresses")
        ] = None,
        importance: Annotated[
            str | None, Field(description="normal, high, or low")
        ] = None,
    ) -> str:
        """Updates an existing calendar event."""
        try:
            return update_event_impl(
                ctx, eventId, subject, start, end, body, attendees, importance
            )
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="delete-event",
        title="Delete event",
        description="Deletes a calendar event",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def delete_event(eventId: Annotated[str, Field(description="Event id")]) -> str:
        """Deletes a calendar event."""
        try:
            return delete_event_impl(ctx, eventId)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="cancel-event",
        title="Cancel event",
        description="Cancels a calendar event",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def cancel_event(
        eventId: Annotated[str, Field(description="Event id")],
        comment: Annotated[str | None, Field(description="Cancellation note")] = None,
    ) -> str:
        """Cancels a calendar event."""
        try:
            return cancel_event_impl(ctx, eventId, comment)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="decline-event",
        title="Decline event",
        description="Declines a calendar event",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def decline_event(
        eventId: Annotated[str, Field(description="Event id")],
        comment: Annotated[str | None, Field(description="Decline note")] = None,
    ) -> str:
        """Declines a calendar event."""
        try:
            return decline_event_impl(ctx, eventId, comment)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="check-availability",
        title="Check availability",
        description="Checks free/busy availability for attendees over a time range",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def check_availability(
        startDateTime: Annotated[str, Field(description="ISO-8601 range start")],
        endDateTime: Annotated[str, Field(description="ISO-8601 range end")],
        attendees: Annotated[
            list[str] | None, Field(description="Email addresses (defaults to you)")
        ] = None,
        timeZone: Annotated[str | None, Field(description="IANA time zone name")] = None,
        availabilityViewInterval: Annotated[
            int, Field(description="Slot length in minutes, 5-1440", ge=5, le=1440)
        ] = 60,
    ) -> str:
        """Checks free/busy availability for attendees over a time range."""
        try:
            return check_availability_impl(
                ctx, startDateTime, endDateTime, attendees, timeZone, availabilityViewInterval
            )
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc
