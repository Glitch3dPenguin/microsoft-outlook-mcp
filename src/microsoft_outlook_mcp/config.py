"""Environment-driven configuration for the Outlook MCP server."""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path


class ConfigError(Exception):
    """Raised when required configuration is missing or invalid."""


@dataclass(frozen=True)
class Config:
    """Runtime configuration sourced from environment variables."""

    PERSONAL = "personal"
    BUSINESS = "business"
    DEVICE = "device"
    LOOPBACK = "loopback"

    mode: str
    client_id: str
    tenant: str
    cache_dir: Path
    auth_flow: str
    loopback_port: int

    @property
    def authority(self) -> str:
        """MSAL authority URL for the configured mode."""
        if self.mode == Config.PERSONAL:
            return "https://login.microsoftonline.com/consumers"
        return f"https://login.microsoftonline.com/{self.tenant}"


def load_config() -> Config:
    """Build a Config from the environment, raising ConfigError on problems."""
    mode = os.environ.get("OUTLOOK_MCP_MODE", "").strip().lower()
    if mode not in (Config.PERSONAL, Config.BUSINESS):
        raise ConfigError("OUTLOOK_MCP_MODE must be set to personal or business")

    if mode == Config.PERSONAL:
        client_id_var = "OUTLOOK_MCP_PERSONAL_CLIENT_ID"
    else:
        client_id_var = "OUTLOOK_MCP_BUSINESS_CLIENT_ID"
    client_id = os.environ.get(client_id_var, "").strip()
    if not client_id:
        raise ConfigError(f"{client_id_var} must be set when OUTLOOK_MCP_MODE is {mode}")

    tenant = os.environ.get("OUTLOOK_MCP_BUSINESS_TENANT", "common").strip() or "common"

    cache_dir = Path(
        os.environ.get("OUTLOOK_MCP_CACHE_DIR", str(Path.home() / ".microsoft-outlook-mcp"))
    ).expanduser()

    auth_flow = os.environ.get("OUTLOOK_MCP_AUTH_FLOW", Config.DEVICE).strip().lower()
    if auth_flow not in (Config.DEVICE, Config.LOOPBACK):
        raise ConfigError("OUTLOOK_MCP_AUTH_FLOW must be device or loopback")

    raw_port = os.environ.get("OUTLOOK_MCP_LOOPBACK_PORT", "8400")
    try:
        loopback_port = int(raw_port)
    except ValueError as exc:
        raise ConfigError("OUTLOOK_MCP_LOOPBACK_PORT must be an integer") from exc
    if not 1 <= loopback_port <= 65535:
        raise ConfigError("OUTLOOK_MCP_LOOPBACK_PORT must be between 1 and 65535")

    return Config(
        mode=mode,
        client_id=client_id,
        tenant=tenant,
        cache_dir=cache_dir,
        auth_flow=auth_flow,
        loopback_port=loopback_port,
    )
