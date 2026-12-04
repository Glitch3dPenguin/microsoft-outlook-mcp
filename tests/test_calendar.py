"""Tests for the calendar tools."""

from __future__ import annotations

import json

import pytest

from conftest import FakeGraph, make_ctx
from microsoft_outlook_mcp.tools.calendar import (
    cancel_event_impl,
    check_availability_impl,
    create_event_impl,
    decline_event_impl,
    delete_event_impl,
    list_events_impl,
    update_event_impl,
)


def test_list_events_builds_range_filter() -> None:
    fake = FakeGraph().route("GET", "me/events", {"value": [{"id": "e1"}]})
    ctx = make_ctx(fake)
    payload = json.loads(
        list_events_impl(ctx, 5, "2026-12-01T00:00:00Z", "2026-12-10T00:00:00Z")
    )
    assert payload["count"] == 1
    assert payload["events"][0]["id"] == "e1"
    assert fake.last_params is not None
    assert fake.last_params["$top"] == "5"
    assert fake.last_params["$orderby"] == "start/dateTime asc"
    assert "start/dateTime ge" in fake.last_params["$filter"]
    assert "end/dateTime lt" in fake.last_params["$filter"]
    assert "2026-12-01T00:00:00+00:00" in fake.last_params["$filter"]


def test_list_events_default_range_is_30_days() -> None:
    fake = FakeGraph().route("GET", "me/events", {"value": []})
    ctx = make_ctx(fake)
    list_events_impl(ctx, 10, startDateTime="2026-12-01T09:00:00Z")
    assert fake.last_params is not None
    assert "2026-12-31T09:00:00+00:00" in fake.last_params["$filter"]


def test_list_events_rejects_inverted_range() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="endDateTime"):
        list_events_impl(ctx, 10, "2026-12-10T00:00:00Z", "2026-12-01T00:00:00Z")
    with pytest.raises(ValueError, match="count"):
        list_events_impl(ctx, 51)


def test_list_events_rejects_bad_iso() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="isoformat"):
        list_events_impl(ctx, 10, "not-a-date")


def test_create_event_body_shape() -> None:
    fake = FakeGraph().route("POST", "me/events", {"id": "e9"})
    ctx = make_ctx(fake)
    result = create_event_impl(
        ctx,
        "Standup",
        "2026-12-04T09:00:00Z",
        "2026-12-04T09:30:00Z",
        attendees=["a@x.com", " b@x.com "],
        body="Daily",
    )
    assert "e9" in result
    body = fake.last_body
    assert body["subject"] == "Standup"
    assert body["start"] == {"dateTime": "2026-12-04T09:00:00+00:00", "timeZone": "UTC"}
    assert body["end"] == {"dateTime": "2026-12-04T09:30:00+00:00", "timeZone": "UTC"}
    assert body["attendees"] == [
        {"emailAddress": {"address": "a@x.com"}, "type": "required"},
        {"emailAddress": {"address": "b@x.com"}, "type": "required"},
    ]
    assert body["body"] == {"contentType": "Text", "content": "Daily"}


def test_create_event_rejects_bad_shape() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="subject"):
        create_event_impl(ctx, "  ", "2026-12-04T09:00:00Z", "2026-12-04T09:30:00Z")
    with pytest.raises(ValueError, match="end must be after start"):
        create_event_impl(ctx, "S", "2026-12-04T09:30:00Z", "2026-12-04T09:00:00Z")


def test_update_event_patches_only_given_fields() -> None:
    fake = FakeGraph().route("PATCH", "me/events/e1", {"id": "e1"})
    ctx = make_ctx(fake)
    result = update_event_impl(ctx, "e1", subject="New title", importance="high")
    assert "updated" in result
    assert fake.last_body == {"subject": "New title", "importance": "high"}


def test_update_event_with_time_and_attendees() -> None:
    fake = FakeGraph().route("PATCH", "me/events/e1", {"id": "e1"})
    ctx = make_ctx(fake)
    update_event_impl(
        ctx,
        "e1",
        start="2026-12-05T10:00:00+02:00",
        end="2026-12-05T11:00:00+02:00",
        attendees=["c@x.com"],
        body="notes",
    )
    body = fake.last_body
    assert body["start"] == {"dateTime": "2026-12-05T10:00:00+02:00", "timeZone": "UTC"}
    assert body["attendees"] == [{"emailAddress": {"address": "c@x.com"}, "type": "required"}]
    assert body["body"] == {"contentType": "Text", "content": "notes"}


def test_update_event_requires_something() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="Nothing to update"):
        update_event_impl(ctx, "e1")


def test_update_event_invalid_importance() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="importance"):
        update_event_impl(ctx, "e1", importance="urgent")


def test_delete_event() -> None:
    fake = FakeGraph().route("DELETE", "me/events/e1", None)
    ctx = make_ctx(fake)
    assert "deleted" in delete_event_impl(ctx, "e1")
    assert ("DELETE", "me/events/e1") in fake.calls


def test_cancel_event_sends_comment() -> None:
    fake = FakeGraph().route("POST", "me/events/e1/cancel", None)
    ctx = make_ctx(fake)
    result = cancel_event_impl(ctx, "e1", "Running late")
    assert "cancelled" in result
    assert fake.last_body == {"comment": "Running late"}


def test_decline_event_sends_comment() -> None:
    fake = FakeGraph().route("POST", "me/events/e1/decline", None)
    ctx = make_ctx(fake)
    result = decline_event_impl(ctx, "e1", "Conflict")
    assert "declined" in result
    assert fake.last_body == {"comment": "Conflict"}


def test_check_availability_explicit_attendees() -> None:
    fake = FakeGraph().route("POST", "me/calendar/getSchedule", {"schedules": []})
    ctx = make_ctx(fake)
    check_availability_impl(
        ctx,
        "2026-12-04T09:00:00Z",
        "2026-12-04T10:00:00Z",
        attendees=["a@x.com", "b@x.com"],
        time_zone="Europe/Berlin",
        availabilityViewInterval=30,
    )
    body = fake.last_body
    assert body["schedules"] == ["a@x.com", "b@x.com"]
    expected_start = {"dateTime": "2026-12-04T09:00:00+00:00", "timeZone": "Europe/Berlin"}
    assert body["startTime"] == expected_start
    assert body["endTime"]["timeZone"] == "Europe/Berlin"
    assert body["availabilityViewInterval"] == 30


def test_check_availability_defaults_to_me() -> None:
    fake = (
        FakeGraph()
        .route("GET", "me", {"userPrincipalName": "max@contoso.com"})
        .route("POST", "me/calendar/getSchedule", {"schedules": []})
    )
    ctx = make_ctx(fake)
    check_availability_impl(ctx, "2026-12-04T09:00:00Z", "2026-12-04T10:00:00Z")
    assert fake.last_body["schedules"] == ["max@contoso.com"]
    assert fake.last_body["startTime"]["timeZone"] == "UTC"


def test_check_availability_rejects_bad_interval_and_range() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="availabilityViewInterval"):
        check_availability_impl(
            ctx, "2026-12-04T09:00:00Z", "2026-12-04T10:00:00Z",
            availabilityViewInterval=3,
        )
    with pytest.raises(ValueError, match="endDateTime"):
        check_availability_impl(ctx, "2026-12-04T10:00:00Z", "2026-12-04T09:00:00Z")
