"""Server construction and the entry point (stdio or streamable HTTP)."""

from __future__ import annotations

import argparse
import sys

from mcp.server import MCPServer

from microsoft_outlook_mcp import __version__
from microsoft_outlook_mcp.auth.msal_auth import AuthManager
from microsoft_outlook_mcp.config import ConfigError, load_config
from microsoft_outlook_mcp.context import AppContext
from microsoft_outlook_mcp.tools import calendar, common, email, onedrive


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


def main() -> None:
    """Run the MCP server over stdio (default) or streamable HTTP."""
    parser = argparse.ArgumentParser(description="Microsoft Outlook MCP server")
    parser.add_argument("--transport", choices=("stdio", "http"), default="stdio")
    parser.add_argument("--host", default="0.0.0.0")
    parser.add_argument("--port", type=int, default=8080)
    args = parser.parse_args()
    try:
        server = build_server()
    except ConfigError as exc:
        print(f"Configuration error: {exc}", file=sys.stderr)
        raise SystemExit(1) from exc
    if args.transport == "http":
        server.run(
            transport="streamable-http",
            host=args.host,
            port=args.port,
            streamable_http_path="/mcp",
            stateless_http=True,
        )
    else:
        server.run(transport="stdio")


if __name__ == "__main__":
    main()
