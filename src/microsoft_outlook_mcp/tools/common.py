"""Tools shared across surfaces: about, authenticate, check-auth-status."""

from __future__ import annotations

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations

from microsoft_outlook_mcp import __version__
from microsoft_outlook_mcp.auth.msal_auth import BASE_SCOPES, ELEVATED_SCOPES, AuthError
from microsoft_outlook_mcp.context import AppContext


def about_impl() -> str:
    """Returns information about this M365 Assistant server."""
    return "\n".join(
        [
            f"microsoft-outlook-mcp {__version__}",
            "MCP server for Microsoft 365: Outlook email, calendar, and OneDrive.",
            "Auth modes: personal (consumer) and business (365 work/school).",
            "Scopes: " + ", ".join(BASE_SCOPES)
            + " (elevated, opt-in: "
            + ", ".join(ELEVATED_SCOPES)
            + ")",
        ]
    )


def authenticate_impl(ctx: AppContext, force: bool) -> str:
    """Authenticate with Microsoft Graph API to access Outlook data."""
    if force:
        ctx.auth.force_logout()
    ctx.auth.ensure_token(BASE_SCOPES)
    return "Authenticated with Microsoft Graph."


def check_auth_status_impl(ctx: AppContext) -> str:
    """Check the current authentication status with Microsoft Graph API."""
    status = ctx.auth.status()
    if status.authenticated:
        who = status.account or "unknown"
        if status.elevated:
            return (
                f"Authenticated as {who} with the elevated SharePoint scopes "
                f"({', '.join(ELEVATED_SCOPES)})."
            )
        return (
            f"Authenticated as {who} (base scopes: mail, calendar, personal "
            "drive). SharePoint elevated scopes not active; use "
            "connect-sharepoint-start to add them."
        )
    return "Not authenticated. Call the authenticate tool to sign in."


def connect_sharepoint_start_impl(ctx: AppContext) -> str:
    """Start the elevated SharePoint sign-in; returns the device code message."""
    return ctx.auth.start_elevated_flow()


def connect_sharepoint_complete_impl(ctx: AppContext) -> str:
    """Wait for the elevated sign-in and report the active scope set."""
    ctx.auth.complete_elevated_flow()
    status = ctx.auth.status()
    return (
        "SharePoint elevated scopes active. Token scopes: "
        + ", ".join(status.scopes)
    )


def register_common_tools(server: MCPServer, ctx: AppContext) -> None:
    """Register the shared tools on the MCP server."""

    @server.tool(
        name="about",
        title="About",
        description="Returns information about this M365 Assistant server.",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def about() -> str:
        """Returns information about this M365 Assistant server."""
        return about_impl()

    @server.tool(
        name="authenticate",
        title="Authenticate",
        description="Authenticate with Microsoft Graph API to access Outlook data.",
        annotations=ToolAnnotations(read_only_hint=False, open_world_hint=True),
    )
    def authenticate(force: bool = False) -> str:
        """Authenticate with Microsoft Graph API to access Outlook data.

        Re-runs the device code flow; pass force=True to drop the cached
        session and start over.
        """
        try:
            return authenticate_impl(ctx, force)
        except AuthError as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="check-auth-status",
        title="Check auth status",
        description="Check the current authentication status with Microsoft Graph API.",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def check_auth_status() -> str:
        """Check the current authentication status with Microsoft Graph API."""
        return check_auth_status_impl(ctx)

    @server.tool(
        name="connect-sharepoint-start",
        title="Connect SharePoint (start)",
        description=(
            "Start the elevated SharePoint sign-in. Returns a one-time "
            "device code and URL for the user to approve in a browser."
        ),
        annotations=ToolAnnotations(read_only_hint=False, open_world_hint=True),
    )
    def connect_sharepoint_start() -> str:
        """Start the elevated SharePoint sign-in (device code)."""
        try:
            return connect_sharepoint_start_impl(ctx)
        except AuthError as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="connect-sharepoint-complete",
        title="Connect SharePoint (complete)",
        description=(
            "Wait for the elevated SharePoint sign-in to finish and activate "
            "the Sites scopes on the cached token."
        ),
        annotations=ToolAnnotations(read_only_hint=False, open_world_hint=True),
    )
    def connect_sharepoint_complete() -> str:
        """Wait for the elevated SharePoint sign-in to finish."""
        try:
            return connect_sharepoint_complete_impl(ctx)
        except AuthError as exc:
            raise ToolError(str(exc)) from exc
