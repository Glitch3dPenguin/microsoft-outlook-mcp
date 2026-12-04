"""Tests for environment-driven configuration."""

import pytest

from microsoft_outlook_mcp.config import ConfigError, load_config

PERSONAL_ID = "11111111-2222-3333-4444-555555555555"
BUSINESS_ID = "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee"

ENV_VARS = (
    "OUTLOOK_MCP_MODE",
    "OUTLOOK_MCP_PERSONAL_CLIENT_ID",
    "OUTLOOK_MCP_BUSINESS_CLIENT_ID",
    "OUTLOOK_MCP_BUSINESS_TENANT",
    "OUTLOOK_MCP_CACHE_DIR",
    "OUTLOOK_MCP_AUTH_FLOW",
    "OUTLOOK_MCP_LOOPBACK_PORT",
)


@pytest.fixture(autouse=True)
def clean_env(monkeypatch: pytest.MonkeyPatch) -> None:
    for var in ENV_VARS:
        monkeypatch.delenv(var, raising=False)


def test_personal_defaults(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OUTLOOK_MCP_MODE", "personal")
    monkeypatch.setenv("OUTLOOK_MCP_PERSONAL_CLIENT_ID", PERSONAL_ID)
    config = load_config()
    assert config.mode == "personal"
    assert config.client_id == PERSONAL_ID
    assert config.authority == "https://login.microsoftonline.com/consumers"
    assert config.auth_flow == "device"
    assert config.tenant == "common"
    assert config.loopback_port == 8400


def test_business_tenant(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OUTLOOK_MCP_MODE", "business")
    monkeypatch.setenv("OUTLOOK_MCP_BUSINESS_CLIENT_ID", BUSINESS_ID)
    monkeypatch.setenv("OUTLOOK_MCP_BUSINESS_TENANT", "contoso.onmicrosoft.com")
    config = load_config()
    assert config.mode == "business"
    assert config.authority == "https://login.microsoftonline.com/contoso.onmicrosoft.com"


def test_missing_mode_raises() -> None:
    with pytest.raises(ConfigError, match="OUTLOOK_MCP_MODE"):
        load_config()


def test_missing_client_id_raises(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OUTLOOK_MCP_MODE", "business")
    with pytest.raises(ConfigError, match="OUTLOOK_MCP_BUSINESS_CLIENT_ID"):
        load_config()


def test_invalid_flow_raises(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OUTLOOK_MCP_MODE", "personal")
    monkeypatch.setenv("OUTLOOK_MCP_PERSONAL_CLIENT_ID", PERSONAL_ID)
    monkeypatch.setenv("OUTLOOK_MCP_AUTH_FLOW", "password")
    with pytest.raises(ConfigError, match="OUTLOOK_MCP_AUTH_FLOW"):
        load_config()


def test_bad_port_raises(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OUTLOOK_MCP_MODE", "personal")
    monkeypatch.setenv("OUTLOOK_MCP_PERSONAL_CLIENT_ID", PERSONAL_ID)
    monkeypatch.setenv("OUTLOOK_MCP_LOOPBACK_PORT", "not-a-port")
    with pytest.raises(ConfigError, match="OUTLOOK_MCP_LOOPBACK_PORT"):
        load_config()
