"""Tests for mail folder resolution and folder tools."""

from __future__ import annotations

import json

import pytest

from conftest import FakeGraph, make_ctx
from microsoft_outlook_mcp.tools.email import (
    create_folder_impl,
    list_folders_impl,
    resolve_folder_id,
)


def top_folders() -> list[dict]:
    return [
        {"id": "inbox-id", "displayName": "Inbox"},
        {"id": "sent-id", "displayName": "Sent Items"},
        {"id": "junk-id", "displayName": "Junk Email"},
    ]


def test_resolve_top_level_case_insensitive() -> None:
    fake = FakeGraph().route("GET", "me/mailFolders", top_folders())
    assert resolve_folder_id(fake, "INBOX") == "inbox-id"
    assert resolve_folder_id(fake, "Junk Email") == "junk-id"


def test_resolve_empty_returns_default() -> None:
    fake = FakeGraph()
    assert resolve_folder_id(fake, "") == "inbox"
    assert resolve_folder_id(fake, "   ") == "inbox"


def test_resolve_nested_slash_path() -> None:
    fake = (
        FakeGraph()
        .route("GET", "me/mailFolders", top_folders())
        .route("GET", "me/mailFolders/inbox-id/childFolders", [{"id": "sub", "displayName": "Sub"}])
        .route("GET", "me/mailFolders/sub/childFolders", [{"id": "deep", "displayName": "Deep"}])
    )
    assert resolve_folder_id(fake, "Inbox/sub/DEEP") == "deep"


def test_resolve_unknown_top_level_names_folder() -> None:
    fake = FakeGraph().route("GET", "me/mailFolders", top_folders())
    with pytest.raises(ValueError, match=r"Mail folder not found: 'Nope'") as excinfo:
        resolve_folder_id(fake, "Nope")
    assert "Inbox" in str(excinfo.value)
    assert "Sent Items" in str(excinfo.value)


def test_resolve_unknown_nested_names_folder_and_parent() -> None:
    fake = (
        FakeGraph()
        .route("GET", "me/mailFolders", top_folders())
        .route("GET", "me/mailFolders/inbox-id/childFolders", [{"id": "sub", "displayName": "Sub"}])
        .route(
            "GET",
            "me/mailFolders/sub/childFolders",
            [{"id": "other", "displayName": "Other"}],
        )
    )
    message = r"Mail folder not found: 'Missing' \(parent: 'Inbox/Sub'\)"
    with pytest.raises(ValueError, match=message) as excinfo:
        resolve_folder_id(fake, "Inbox/Sub/Missing")
    assert "Other" in str(excinfo.value)


def test_list_folders_default_is_top_level() -> None:
    fake = FakeGraph().route("GET", "me/mailFolders", top_folders())
    ctx = make_ctx(fake)
    payload = json.loads(list_folders_impl(ctx, False, False))
    assert payload["count"] == 3
    names = [row["name"] for row in payload["folders"]]
    assert names == ["Inbox", "Sent Items", "Junk Email"]
    assert payload["folders"][0]["path"] == "Inbox"
    assert "totalItemCount" not in payload["folders"][0]


def test_list_folders_full_depth_with_counts() -> None:
    top = [
        {
            "id": "inbox-id",
            "displayName": "Inbox",
            "totalItemCount": 10,
            "unreadItemCount": 2,
            "childFolderCount": 1,
        },
    ]
    sub = [
        {
            "id": "sub",
            "displayName": "Sub",
            "totalItemCount": 1,
            "unreadItemCount": 0,
            "childFolderCount": 1,
        }
    ]
    deep = [
        {
            "id": "deep",
            "displayName": "Deep",
            "totalItemCount": 0,
            "unreadItemCount": 0,
            "childFolderCount": 0,
        }
    ]
    fake = (
        FakeGraph()
        .route("GET", "me/mailFolders", top)
        .route("GET", "me/mailFolders/inbox-id/childFolders", sub)
        .route("GET", "me/mailFolders/sub/childFolders", deep)
    )
    ctx = make_ctx(fake)
    payload = json.loads(list_folders_impl(ctx, True, True))
    by_path = {row["path"]: row for row in payload["folders"]}
    assert set(by_path) == {"Inbox", "Inbox/Sub", "Inbox/Sub/Deep"}
    assert by_path["Inbox"]["totalItemCount"] == 10
    assert by_path["Inbox/Sub"]["unreadItemCount"] == 0
    assert by_path["Inbox/Sub/Deep"]["childFolderCount"] == 0


def test_create_folder_top_level() -> None:
    created = {"id": "new-id", "displayName": "Reports"}
    fake = FakeGraph().route("POST", "me/mailFolders", created)
    ctx = make_ctx(fake)
    payload = json.loads(create_folder_impl(ctx, "Reports", None))
    assert payload == created
    assert ("POST", "me/mailFolders") in fake.calls


def test_create_folder_nested_under_resolved_parent() -> None:
    created = {"id": "nested-id", "displayName": "Quarterly"}
    fake = (
        FakeGraph()
        .route("GET", "me/mailFolders", top_folders())
        .route("GET", "me/mailFolders/inbox-id/childFolders", [{"id": "sub", "displayName": "Sub"}])
        .route("POST", "me/mailFolders/sub/childFolders", created)
    )
    ctx = make_ctx(fake)
    payload = json.loads(create_folder_impl(ctx, "Quarterly", "Inbox/Sub"))
    assert payload == created


def test_create_folder_empty_name_rejected() -> None:
    fake = FakeGraph()
    ctx = make_ctx(fake)
    with pytest.raises(ValueError, match="must not be empty"):
        create_folder_impl(ctx, "   ", None)
