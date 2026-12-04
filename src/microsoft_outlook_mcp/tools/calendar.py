"""Calendar tools (implemented in P2)."""

from __future__ import annotations

from mcp.server import MCPServer

from microsoft_outlook_mcp.context import AppContext


def register_calendar_tools(server: MCPServer, ctx: AppContext) -> None:
    """Register calendar tools on the MCP server (no-op until P2)."""
    del server, ctx
