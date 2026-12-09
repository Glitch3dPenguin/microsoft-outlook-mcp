"""Server construction and the entry point (stdio, SSE, or streamable HTTP)."""

from __future__ import annotations

import argparse
import os
import sys
from collections.abc import Mapping

from mcp.server import MCPServer

from microsoft_outlook_mcp import __version__
from microsoft_outlook_mcp.auth.msal_auth import AuthManager
from microsoft_outlook_mcp.config import ConfigError, load_config
from microsoft_outlook_mcp.context import AppContext
from microsoft_outlook_mcp.tools import calendar, common, email, onedrive

_VALID_TRANSPORTS = ("stdio", "http", "sse")


def build_server(ctx: AppContext | None = None) -> MCPServer:
    """Create the MCP server with every surface registered."""
    if ctx is None:
        config = load_config()
        ctx = AppContext(auth=AuthManager(config))
    server = MCPServer(
        "outlook",
        version=__version__,
        instructions="Microsoft 365 surfaces: Outlook email, calendar, and OneDrive.",
    )
    common.register_common_tools(server, ctx)
    email.register_email_tools(server, ctx)
    calendar.register_calendar_tools(server, ctx)
    onedrive.register_onedrive_tools(server, ctx)
    return server


def resolve_run_options(
    transport: str | None,
    host: str | None,
    port: int | None,
    environ: Mapping[str, str],
) -> tuple[str, str, int]:
    """Resolve transport/host/port: CLI flag, then env, then default.

    Env vars: MCP_TRANSPORT (stdio | http | streamable-http | sse),
    MCP_HOST, MCP_PORT. ``http`` means streamable HTTP served at /mcp.
    ``streamable-http`` is normalized to ``http``.
    """
    raw = (transport or environ.get("MCP_TRANSPORT") or "stdio").strip().lower()
    if raw == "streamable-http":
        raw = "http"
    if raw not in _VALID_TRANSPORTS:
        valid = ", ".join(_VALID_TRANSPORTS)
        raise ConfigError(f"unknown transport {raw!r} (expected one of: {valid})")
    resolved_host = host or environ.get("MCP_HOST") or "0.0.0.0"
    if port is not None:
        resolved_port = port
    else:
        try:
            resolved_port = int(environ.get("MCP_PORT", "8080"))
        except ValueError as exc:
            bad = environ.get("MCP_PORT")
            raise ConfigError(f"MCP_PORT must be an integer, got {bad!r}") from exc
    return raw, resolved_host, resolved_port


def main() -> None:
    """Run the MCP server over stdio (default), SSE, or streamable HTTP."""
    parser = argparse.ArgumentParser(description="Microsoft Outlook MCP server")
    parser.add_argument(
        "--transport",
        choices=_VALID_TRANSPORTS,
        default=None,
        help="transport to run (default: $MCP_TRANSPORT or stdio; "
        "http = streamable HTTP at /mcp, sse at /sse)",
    )
    parser.add_argument(
        "--host", default=None, help="HTTP bind host (default: $MCP_HOST or 0.0.0.0)"
    )
    parser.add_argument(
        "--port", type=int, default=None, help="HTTP port (default: $MCP_PORT or 8080)"
    )
    args = parser.parse_args()
    try:
        transport, host, port = resolve_run_options(
            args.transport, args.host, args.port, os.environ
        )
        server = build_server()
    except ConfigError as exc:
        print(f"Configuration error: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc
    if transport == "http":
        server.run(
            transport="streamable-http",
            host=host,
            port=port,
            streamable_http_path="/mcp",
            stateless_http=True,
        )
    elif transport == "sse":
        server.run(transport="sse", host=host, port=port, sse_path="/sse")
    else:
        server.run(transport="stdio")


if __name__ == "__main__":
    main()
