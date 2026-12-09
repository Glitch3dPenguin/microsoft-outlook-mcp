"""Tests for the core email tools (list, search, read, send, draft, mark, delete, move)."""

from __future__ import annotations

import json

import pytest

from conftest import FakeGraph, make_ctx
from microsoft_outlook_mcp.tools.email import (
    delete_email_impl,
    draft_email_impl,
    list_emails_impl,
    mark_as_read_impl,
    move_emails_impl,
    read_email_impl,
    search_emails_impl,
    send_email_impl,
)

TOP_FOLDERS = [
    {"id": "inbox-id", "displayName": "Inbox"},
    {"id": "sent-id", "displayName": "Sent Items"},
    {"id": "reports-id", "displayName": "Reports"},
]


def inbox_ctx() -> tuple[object, FakeGraph]:
    fake = FakeGraph().route("GET", "me/mailFolders", TOP_FOLDERS)
    return make_ctx(fake), fake


def test_list_emails_uses_folder_and_count() -> None:
    ctx, fake = inbox_ctx()
    page = {"value": [{"id": "m1", "subject": "One"}, {"id": "m2", "subject": "Two"}]}
    fake.route("GET", "me/mailFolders/inbox-id/messages", page)
    payload = json.loads(list_emails_impl(ctx, "inbox", 10))
    assert payload["folder"] == "inbox"
    assert payload["count"] == 2
    assert payload["messages"][0]["id"] == "m1"
    assert fake.last_params is not None
    assert fake.last_params["$top"] == "10"
    assert fake.last_params["$orderby"] == "receivedDateTime desc"


def test_list_emails_count_bounds() -> None:
    ctx, _ = inbox_ctx()
    with pytest.raises(ValueError, match="count"):
        list_emails_impl(ctx, "inbox", 51)
    with pytest.raises(ValueError, match="count"):
        list_emails_impl(ctx, "inbox", 0)


def test_list_emails_unknown_folder_is_error() -> None:
    ctx, _ = inbox_ctx()
    with pytest.raises(ValueError, match=r"Mail folder not found: 'Nope'"):
        list_emails_impl(ctx, "Nope", 10)


def test_search_builds_search_and_filters() -> None:
    ctx, fake = inbox_ctx()
    fake.route("GET", "me/mailFolders/inbox-id/messages", {"value": []})
    search_emails_impl(
        ctx,
        "quarterly report",
        "inbox",
        from_="adele@contoso.com",
        to="max@contoso.com",
        subject="Q3 'final'",
        hasAttachments=True,
        unreadOnly=True,
        count=25,
    )
    assert fake.last_params is not None
    assert fake.last_params["$search"] == '"quarterly report"'
    assert "$orderby" not in fake.last_params
    assert fake.last_params["$top"] == "25"
    filter_text = fake.last_params["$filter"]
    assert "from/emailAddress/address eq 'adele@contoso.com'" in filter_text
    assert "toRecipients/0/emailAddress/address eq 'max@contoso.com'" in filter_text
    assert "subject eq 'Q3 ''final'''" in filter_text
    assert "hasAttachments eq true" in filter_text
    assert "isRead eq false" in filter_text


def test_search_without_optional_filters_has_no_filter_param() -> None:
    ctx, fake = inbox_ctx()
    fake.route("GET", "me/mailFolders/inbox-id/messages", {"value": []})
    search_emails_impl(ctx, "hello", "inbox")
    assert fake.last_params is not None
    assert "$filter" not in fake.last_params
    assert fake.last_params["$search"] == '"hello"'


def test_search_requires_query() -> None:
    ctx, _ = inbox_ctx()
    with pytest.raises(ValueError, match="query"):
        search_emails_impl(ctx, "   ")


def test_read_email_html_sanitized() -> None:
    ctx, _ = inbox_ctx()
    html_body = (
        "<html><head><style>.x{display:none}</style>"
        "<script>var evil = 1;</script></head>"
        "<body><h1>Hi Max</h1><p>Line one</p><br><p>Line two</p>"
        "<span style='display:none'>hidden text</span></body></html>"
    )
    message = {
        "id": "m1",
        "subject": "Hello",
        "from": {"emailAddress": {"address": "sender@example.com"}},
        "toRecipients": [{"emailAddress": {"address": "me@example.com"}}],
        "receivedDateTime": "2026-12-03T10:00:00Z",
        "isRead": False,
        "importance": "high",
        "hasAttachments": False,
        "body": {"contentType": "HTML", "content": html_body},
    }
    fake = FakeGraph().route("GET", "me/messages/m1", message)
    ctx = make_ctx(fake)
    payload = json.loads(read_email_impl(ctx, "m1"))
    assert payload["from"] == "sender@example.com"
    assert payload["to"] == ["me@example.com"]
    text = payload["bodyText"]
    assert "Hi Max" in text
    assert "Line one" in text
    assert "Line two" in text
    assert "evil" not in text
    assert "display:none" not in text
    assert "hidden text" in text
    assert "rawHtml" not in payload


def test_read_email_raw_html_flag() -> None:
    ctx, _ = inbox_ctx()
    message = {
        "id": "m1",
        "subject": "Hello",
        "body": {"contentType": "HTML", "content": "<b>bold</b>"},
    }
    fake = FakeGraph().route("GET", "me/messages/m1", message)
    ctx = make_ctx(fake)
    payload = json.loads(read_email_impl(ctx, "m1", True))
    assert payload["rawHtml"] == "<b>bold</b>"
    assert payload["bodyText"] == "bold"


def test_read_email_text_passthrough() -> None:
    ctx, _ = inbox_ctx()
    message = {
        "id": "m1",
        "subject": "Plain",
        "body": {"contentType": "Text", "content": "just text"},
    }
    fake = FakeGraph().route("GET", "me/messages/m1", message)
    ctx = make_ctx(fake)
    payload = json.loads(read_email_impl(ctx, "m1"))
    assert payload["bodyText"] == "just text"


def test_send_email_body_shape() -> None:
    ctx, fake = inbox_ctx()
    fake.route("POST", "me/sendMail", {})
    result = send_email_impl(
        ctx,
        to="a@x.com, b@x.com",
        subject="Hi",
        body="Body here",
        cc="c@x.com",
        bcc="d@x.com",
        isHtml=False,
        importance="high",
        saveToSentItems=True,
    )
    assert "Email sent" in result
    body = fake.last_body
    assert body["saveToSentItems"] is True
    message = body["message"]
    assert message["toRecipients"] == [
        {"emailAddress": {"address": "a@x.com"}},
        {"emailAddress": {"address": "b@x.com"}},
    ]
    assert message["ccRecipients"] == [{"emailAddress": {"address": "c@x.com"}}]
    assert message["bccRecipients"] == [{"emailAddress": {"address": "d@x.com"}}]
    assert message["body"] == {"contentType": "Text", "content": "Body here"}
    assert message["importance"] == "high"


def test_send_email_defaults_omit_importance_and_bcc() -> None:
    ctx, fake = inbox_ctx()
    fake.route("POST", "me/sendMail", {})
    send_email_impl(ctx, to="a@x.com", subject="Hi", body="x")
    message = fake.last_body["message"]
    assert "importance" not in message
    assert "bccRecipients" not in message
    assert "ccRecipients" not in message
    assert fake.last_body["saveToSentItems"] is True


def test_send_email_validates_required_fields() -> None:
    ctx, _ = inbox_ctx()
    with pytest.raises(ValueError, match="to"):
        send_email_impl(ctx, to="  ", subject="Hi", body="x")
    with pytest.raises(ValueError, match="subject"):
        send_email_impl(ctx, to="a@x.com", subject="", body="x")


def test_draft_email_partial_fields() -> None:
    ctx, fake = inbox_ctx()
    fake.route("POST", "me/messages", {"id": "draft-1"})
    result = draft_email_impl(ctx, subject="Only subject")
    assert "draft-1" in result
    message = fake.last_body
    assert message == {"subject": "Only subject"}


def test_draft_email_full_fields() -> None:
    ctx, fake = inbox_ctx()
    fake.route("POST", "me/messages", {"id": "draft-2"})
    draft_email_impl(
        ctx,
        to="a@x.com",
        subject="S",
        body="B",
        importance="low",
    )
    message = fake.last_body
    assert message["toRecipients"] == [{"emailAddress": {"address": "a@x.com"}}]
    assert message["body"] == {"contentType": "Text", "content": "B"}
    assert message["importance"] == "low"


def test_draft_email_rejects_empty() -> None:
    ctx, _ = inbox_ctx()
    with pytest.raises(ValueError, match="Nothing to draft"):
        draft_email_impl(ctx)


def test_mark_as_read_and_unread() -> None:
    ctx, fake = inbox_ctx()
    fake.route("PATCH", "me/messages/m1", {"id": "m1", "isRead": True})
    assert "read." in mark_as_read_impl(ctx, "m1", True)
    assert fake.last_body == {"isRead": True}
    assert "unread." in mark_as_read_impl(ctx, "m1", False)
    assert fake.last_body == {"isRead": False}


def test_delete_email_soft() -> None:
    ctx, fake = inbox_ctx()
    fake.route("DELETE", "me/messages/m1", None)
    result = delete_email_impl(ctx, "m1")
    assert "Deleted Items" in result
    assert ("DELETE", "me/messages/m1") in fake.calls


def test_delete_email_permanent() -> None:
    ctx, fake = inbox_ctx()
    fake.route("POST", "me/messages/m1/permanentDelete", None)
    result = delete_email_impl(ctx, "m1", permanent=True)
    assert "permanently" in result
    assert ("POST", "me/messages/m1/permanentDelete") in fake.calls


def test_move_emails_multiple_with_folder_resolution() -> None:
    ctx, fake = inbox_ctx()
    fake.route("GET", "me/mailFolders/reports-id/childFolders", [])
    fake.route("POST", "me/mailFolders/inbox-id/messages/m1/move", {"id": "reports-id"})
    fake.route("POST", "me/mailFolders/inbox-id/messages/m2/move", {"id": "reports-id"})
    result = move_emails_impl(ctx, "m1, m2", "Reports")
    assert "Moved 2" in result
    assert ("POST", "me/mailFolders/inbox-id/messages/m1/move") in fake.calls
    assert fake.last_body == {"id": "reports-id"}


def test_move_emails_unknown_target_is_error() -> None:
    ctx, _ = inbox_ctx()
    with pytest.raises(ValueError, match=r"Mail folder not found: 'Nope'"):
        move_emails_impl(ctx, "m1", "Nope")


def test_move_emails_empty_ids_is_error() -> None:
    ctx, _ = inbox_ctx()
    with pytest.raises(ValueError, match="emailIds"):
        move_emails_impl(ctx, " , ", "Sent Items")
