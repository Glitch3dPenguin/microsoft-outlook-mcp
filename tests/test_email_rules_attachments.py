"""Tests for inbox rules and attachment tools."""

from __future__ import annotations

import base64
import json

import pytest

from conftest import FakeGraph, make_ctx
from microsoft_outlook_mcp.tools.email import (
    create_rule_impl,
    download_attachment_impl,
    edit_rule_sequence_impl,
    list_attachments_impl,
    list_rules_impl,
    read_attachment_impl,
)

RULES = [
    {
        "id": "rule-2",
        "displayName": "Later rule",
        "sequence": 200,
        "isEnabled": True,
        "conditions": {"senderContains": ["x@y.z"]},
        "actions": {"markAsRead": True},
    },
    {
        "id": "rule-1",
        "displayName": "First rule",
        "sequence": 100,
        "isEnabled": False,
        "conditions": {},
        "actions": {},
    },
]

TOP_FOLDERS = [
    {"id": "inbox-id", "displayName": "Inbox"},
    {"id": "archive-id", "displayName": "Archive"},
]


def test_list_rules_sorted_no_details_by_default() -> None:
    fake = FakeGraph().route("GET", "me/mailFolders/inbox/messageRules", RULES)
    ctx = make_ctx(fake)
    payload = json.loads(list_rules_impl(ctx, False))
    assert [row["displayName"] for row in payload["rules"]] == ["First rule", "Later rule"]
    assert "conditions" not in payload["rules"][0]
    assert payload["count"] == 2


def test_list_rules_with_details() -> None:
    fake = FakeGraph().route("GET", "me/mailFolders/inbox/messageRules", RULES)
    ctx = make_ctx(fake)
    payload = json.loads(list_rules_impl(ctx, True))
    first = payload["rules"][0]
    assert first["conditions"] == {}
    assert first["actions"] == {}
    second = payload["rules"][1]
    assert second["conditions"] == {"senderContains": ["x@y.z"]}
    assert second["actions"] == {"markAsRead": True}


def test_create_rule_full_body() -> None:
    created = {"id": "new-rule", "displayName": "From partner", "sequence": 5}
    fake = (
        FakeGraph()
        .route("GET", "me/mailFolders", TOP_FOLDERS)
        .route("POST", "me/mailFolders/inbox/messageRules", created)
    )
    ctx = make_ctx(fake)
    payload = json.loads(
        create_rule_impl(
            ctx,
            "From partner",
            fromAddresses="a@x.com, b@x.com",
            containsSubject="Invoice",
            hasAttachments=True,
            moveToFolder="Archive",
            markAsRead=True,
            isEnabled=True,
            sequence=5,
        )
    )
    assert payload["id"] == "new-rule"
    body = fake.last_body
    assert body["displayName"] == "From partner"
    assert body["sequence"] == 5
    assert body["isEnabled"] is True
    assert body["conditions"] == {
        "senderContains": ["a@x.com", "b@x.com"],
        "subjectContains": ["Invoice"],
        "hasAttachments": True,
    }
    assert body["actions"] == {"moveToFolder": "archive-id", "markAsRead": True}


def test_create_rule_minimal_omits_conditions() -> None:
    fake = FakeGraph().route("POST", "me/mailFolders/inbox/messageRules", {"id": "r"})
    ctx = make_ctx(fake)
    create_rule_impl(ctx, "Only name")
    body = fake.last_body
    assert "conditions" not in body
    assert body["actions"] == {}
    assert body["sequence"] == 100


def test_create_rule_unknown_move_folder_is_error() -> None:
    fake = FakeGraph().route("GET", "me/mailFolders", TOP_FOLDERS)
    ctx = make_ctx(fake)
    with pytest.raises(ValueError, match=r"Mail folder not found: 'Nowhere'"):
        create_rule_impl(ctx, "R", moveToFolder="Nowhere")


def test_create_rule_empty_name_rejected() -> None:
    fake = FakeGraph()
    ctx = make_ctx(fake)
    with pytest.raises(ValueError, match="name must not be empty"):
        create_rule_impl(ctx, "   ")


def test_edit_rule_sequence_patches_resolved_rule() -> None:
    fake = (
        FakeGraph()
        .route("GET", "me/mailFolders/inbox/messageRules", RULES)
        .route("PATCH", "me/mailFolders/inbox/messageRules/rule-2", {"id": "rule-2"})
    )
    ctx = make_ctx(fake)
    result = edit_rule_sequence_impl(ctx, "LATER RULE", 10)
    assert "sequence set to 10" in result
    assert ("PATCH", "me/mailFolders/inbox/messageRules/rule-2") in fake.calls
    assert fake.last_body == {"sequence": 10}


def test_edit_rule_sequence_unknown_names_existing_rules() -> None:
    fake = FakeGraph().route("GET", "me/mailFolders/inbox/messageRules", RULES)
    ctx = make_ctx(fake)
    with pytest.raises(ValueError, match=r"Rule not found: 'Nope'") as excinfo:
        edit_rule_sequence_impl(ctx, "Nope", 1)
    assert "First rule" in str(excinfo.value)


def test_list_attachments_maps_fields() -> None:
    page = {
        "value": [
            {"id": "att-1", "name": "notes.txt", "size": 12, "contentType": "text/plain"},
            {"id": "att-2", "name": "doc.pdf", "size": 99, "contentType": "application/pdf"},
        ]
    }
    fake = FakeGraph().route("GET", "me/messages/m1/attachments", page)
    ctx = make_ctx(fake)
    payload = json.loads(list_attachments_impl(ctx, "m1"))
    assert payload["messageId"] == "m1"
    assert payload["count"] == 2
    assert payload["attachments"][0] == {
        "id": "att-1",
        "name": "notes.txt",
        "size": 12,
        "contentType": "text/plain",
    }


def test_read_attachment_text() -> None:
    listing = {"value": [{"id": "att-1", "name": "notes.txt", "contentType": "text/plain"}]}
    fake = (
        FakeGraph()
        .route("GET", "me/messages/m1/attachments", listing)
        .route("GET", "me/messages/m1/attachments/att-1/$value", b"hello world")
    )
    ctx = make_ctx(fake)
    payload = json.loads(read_attachment_impl(ctx, "m1", "att-1"))
    assert payload["text"] == "hello world"
    assert payload["size"] == 11
    assert "base64" not in payload


def test_read_attachment_binary_is_base64() -> None:
    listing = {"value": [{"id": "att-2", "name": "doc.pdf", "contentType": "application/pdf"}]}
    raw = b"\x25\x50\x44\x46"
    fake = (
        FakeGraph()
        .route("GET", "me/messages/m1/attachments", listing)
        .route("GET", "me/messages/m1/attachments/att-2/$value", raw)
    )
    ctx = make_ctx(fake)
    payload = json.loads(read_attachment_impl(ctx, "m1", "att-2"))
    assert payload["base64"] == base64.b64encode(raw).decode("ascii")
    assert "text" not in payload


def test_download_attachment_writes_file(tmp_path) -> None:
    listing = {"value": [{"id": "att-2", "name": "doc.pdf", "contentType": "application/pdf"}]}
    raw = b"%PDF-1.4 fake"
    fake = (
        FakeGraph()
        .route("GET", "me/messages/m1/attachments", listing)
        .route("GET", "me/messages/m1/attachments/att-2/$value", raw)
    )
    ctx = make_ctx(fake)
    target = tmp_path / "downloads" / "doc.pdf"
    payload = json.loads(download_attachment_impl(ctx, "m1", "att-2", str(target)))
    assert payload["path"] == str(target)
    assert payload["size"] == len(raw)
    assert target.read_bytes() == raw
