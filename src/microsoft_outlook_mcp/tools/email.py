"""Email tools (implemented in P1)."""

from __future__ import annotations

from mcp.server import MCPServer

from microsoft_outlook_mcp.context import AppContext


def register_email_tools(server: MCPServer, ctx: AppContext) -> None:
    """Register email tools on the MCP server (no-op until P1)."""
    del server, ctx
