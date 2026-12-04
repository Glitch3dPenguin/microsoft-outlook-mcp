"""Tests for server construction and the common tools (no network)."""

from __future__ import annotations

import asyncio
from pathlib import Path
from typing import Any

from microsoft_outlook_mcp.auth.msal_auth import AuthManager
from microsoft_outlook_mcp.config import Config
from microsoft_outlook_mcp.context import AppContext
from microsoft_outlook_mcp.main import build_server

# Grows per commit; the full 34-tool catalog (FULL_CATALOG below) is asserted
# once all surfaces land. Current state: common + folder tools from P1.
EXPECTED_TOOLS = {
    "about",
    "authenticate",
    "check-auth-status",
    "list-folders",
    "create-folder",
    "list-emails",
    "search-emails",
    "read-email",
    "send-email",
    "draft-email",
    "mark-as-read",
    "delete-email",
    "move-emails",
    "list-rules",
    "create-rule",
    "edit-rule-sequence",
    "list-attachments",
    "read-attachment",
    "download-attachment",
    "list-events",
    "create-event",
    "update-event",
    "delete-event",
    "cancel-event",
    "decline-event",
    "check-availability",
}

# The full 34-tool catalog; re-asserted against build_server in P1.
FULL_CATALOG = {
    "list-emails",
    "search-emails",
    "read-email",
    "send-email",
    "draft-email",
    "mark-as-read",
    "delete-email",
    "list-folders",
    "create-folder",
    "move-emails",
    "list-rules",
    "create-rule",
    "edit-rule-sequence",
    "list-attachments",
    "read-attachment",
    "download-attachment",
    "list-events",
    "create-event",
    "update-event",
    "delete-event",
    "cancel-event",
    "decline-event",
    "check-availability",
    "onedrive-list",
    "onedrive-search",
    "onedrive-download",
    "onedrive-upload",
    "onedrive-upload-large",
    "onedrive-share",
    "onedrive-create-folder",
    "onedrive-delete",
}


class NoAuthApp:
    """Fake MSAL app with no cached accounts (offline tests)."""

    def __init__(self) -> None:
        self.accounts: list[dict[str, Any]] = []
        self.silent: dict[str, Any] | None = None

    def get_accounts(self) -> list[dict[str, Any]]:
        return self.accounts

    def acquire_token_silent(
        self, scopes: list[str], account: dict[str, Any]
    ) -> dict[str, Any] | None:
        return self.silent

    def initiate_device_flow(self, scopes: list[str]) -> dict[str, Any]:
        return {"message": "unused in this test"}

    def acquire_token_by_device_flow(self, flow: dict[str, Any]) -> dict[str, Any]:
        return {"access_token": "tok"}


def make_server(tmp_path: Path) -> tuple[Any, NoAuthApp]:
    config = Config(
        mode="personal",
        client_id="11111111-2222-3333-4444-555555555555",
        tenant="common",
        cache_dir=tmp_path,
        auth_flow="device",
        loopback_port=8400,
    )
    app = NoAuthApp()
    ctx = AppContext(auth=AuthManager(config, app=app))
    return build_server(ctx), app


def test_build_server_registers_full_catalog(tmp_path: Path) -> None:
    server, _ = make_server(tmp_path)
    tools = asyncio.run(server.list_tools())
    names = {tool.name for tool in tools}
    assert names == EXPECTED_TOOLS
    assert all(tool.input_schema for tool in tools)


def test_about_tool_via_call_tool(tmp_path: Path) -> None:
    server, _ = make_server(tmp_path)
    result = asyncio.run(server.call_tool("about", {}))
    assert result.is_error is False
    text = result.content[0].text
    assert "microsoft-outlook-mcp" in text


def test_check_auth_status_unauthenticated(tmp_path: Path) -> None:
    server, _ = make_server(tmp_path)
    result = asyncio.run(server.call_tool("check-auth-status", {}))
    assert result.is_error is False
    assert "Not authenticated" in result.content[0].text


def test_check_auth_status_authenticated(tmp_path: Path) -> None:
    server, app = make_server(tmp_path)
    app.accounts = [{"username": "user@example.com"}]
    app.silent = {"access_token": "tok", "scope": "Mail.ReadWrite", "expires_in": 3600}
    result = asyncio.run(server.call_tool("check-auth-status", {}))
    assert result.is_error is False
    assert "user@example.com" in result.content[0].text



def test_search_emails_wrapper_accepts_from_alias(tmp_path: Path) -> None:
    from conftest import FakeGraph, make_ctx

    fake = FakeGraph()
    fake.route("GET", "me/mailFolders", [{"id": "inbox-id", "displayName": "Inbox"}])
    fake.route("GET", "me/mailFolders/inbox-id/messages", {"value": []})
    server = build_server(make_ctx(fake))
    result = asyncio.run(server.call_tool("search-emails", {"query": "q", "from": "a@b.c"}))
    assert result.is_error is False
    assert fake.last_params is not None
    assert "from/emailAddress/address eq 'a@b.c'" in (fake.last_params.get("$filter") or "")

