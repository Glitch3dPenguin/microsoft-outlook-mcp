"""Tests for the shared application context."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from microsoft_outlook_mcp.auth.msal_auth import AuthManager
from microsoft_outlook_mcp.config import Config
from microsoft_outlook_mcp.context import AppContext
from microsoft_outlook_mcp.graph.client import GraphClient


class TokenApp:
    """Minimal fake MSAL app that issues a token through the device flow."""

    def __init__(self) -> None:
        self.device_calls = 0

    def get_accounts(self) -> list[dict[str, Any]]:
        return []

    def acquire_token_silent(
        self, scopes: list[str], account: dict[str, Any]
    ) -> None:
        return None

    def initiate_device_flow(self, scopes: list[str]) -> dict[str, Any]:
        self.device_calls += 1
        return {"message": "unused in this test"}

    def acquire_token_by_device_flow(self, flow: dict[str, Any]) -> dict[str, Any]:
        return {"access_token": "tok-1"}


def make_ctx(tmp_path: Path) -> AppContext:
    config = Config(
        mode="personal",
        client_id="11111111-2222-3333-4444-555555555555",
        tenant="common",
        cache_dir=tmp_path,
        auth_flow="device",
        loopback_port=8400,
    )
    return AppContext(auth=AuthManager(config, app=TokenApp()))


def test_graph_client_is_lazy_and_shared(tmp_path: Path) -> None:
    ctx = make_ctx(tmp_path)
    assert ctx.graph is None
    client = ctx.client()
    assert isinstance(client, GraphClient)
    assert ctx.client() is client


def test_token_provider_uses_auth(tmp_path: Path) -> None:
    ctx = make_ctx(tmp_path)
    client = ctx.client()
    assert client._token_provider() == "tok-1"
