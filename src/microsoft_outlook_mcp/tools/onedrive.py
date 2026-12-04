"""OneDrive tools (implemented in P3)."""

from __future__ import annotations

from mcp.server import MCPServer

from microsoft_outlook_mcp.context import AppContext


def register_onedrive_tools(server: MCPServer, ctx: AppContext) -> None:
    """Register OneDrive tools on the MCP server (no-op until P3)."""
    del server, ctx
