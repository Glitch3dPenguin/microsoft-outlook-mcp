"""Email tools: folder resolution first (the foundation for every other tool).

Folder semantics (hard requirements):
- Nested folders resolve by slash path, e.g. ``Inbox/Sub/Deep``: top-level
  ``mailFolders`` first, then ``childFolders`` per segment, with
  case-insensitive ``displayName`` matching.
- An unknown folder name is an explicit error naming the missing folder.
  Never silently fall back to inbox.
"""

from __future__ import annotations

from typing import Any

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations

from microsoft_outlook_mcp.auth.msal_auth import AuthError
from microsoft_outlook_mcp.context import AppContext
from microsoft_outlook_mcp.graph.client import GraphError
from microsoft_outlook_mcp.tools.util import dumps

DEFAULT_FOLDER = "inbox"


def resolve_folder_id(graph: Any, name: str) -> str:
    """Resolve a slash-separated folder path to a mailFolder id.

    Raises ValueError naming the missing folder (and its parent, if nested)
    when any segment does not match a folder's display name.
    """
    segments = [seg for seg in name.strip().split("/") if seg.strip()]
    if not segments:
        return DEFAULT_FOLDER
    current_id = ""
    path_so_far: list[str] = []
    for index, raw_segment in enumerate(segments):
        segment = raw_segment.strip()
        if index == 0:
            folders = graph.fetch_all("me/mailFolders")
        else:
            folders = graph.fetch_all(f"me/mailFolders/{current_id}/childFolders")
        mapping = _folder_map(folders)
        key = segment.casefold()
        if key not in mapping:
            available = ", ".join(sorted(display for _, display in mapping.values())) or "(none)"
            if path_so_far:
                parent = "/".join(path_so_far)
                raise ValueError(
                    f"Mail folder not found: '{segment}' (parent: '{parent}'). "
                    f"Available under '{parent}': {available}"
                )
            raise ValueError(
                f"Mail folder not found: '{segment}'. Available top-level folders: {available}"
            )
        current_id, display = mapping[key]
        path_so_far.append(display)
    return current_id


def _folder_map(folders: list[dict[str, Any]]) -> dict[str, tuple[str, str]]:
    """Map casefolded display name to (folder id, display name)."""
    mapping: dict[str, tuple[str, str]] = {}
    for folder in folders:
        display = folder.get("displayName")
        folder_id = folder.get("id")
        if isinstance(display, str) and display.strip() and isinstance(folder_id, str):
            mapping[display.strip().casefold()] = (folder_id, display.strip())
    return mapping


def list_folders_impl(ctx: AppContext, include_item_counts: bool, include_children: bool) -> str:
    """Lists mail folders in your Outlook account.

    With include_children, the whole tree is returned at FULL depth with a
    slash-joined path per folder.
    """
    graph = ctx.client()
    select: dict[str, str] | None = None
    if include_item_counts:
        select = {"$select": "id,displayName,totalItemCount,unreadItemCount,childFolderCount"}
    elif include_children:
        select = {"$select": "id,displayName,childFolderCount"}
    rows: list[dict[str, Any]] = []

    def walk(folder_id: str | None, prefix: str) -> None:
        params = dict(select) if select else None
        if folder_id is None:
            folders = graph.fetch_all("me/mailFolders", params)
        else:
            folders = graph.fetch_all(f"me/mailFolders/{folder_id}/childFolders", params)
        for folder in folders:
            display = str(folder.get("displayName", ""))
            row: dict[str, Any] = {
                "id": folder.get("id"),
                "name": display,
                "path": f"{prefix}{display}" if prefix else display,
            }
            if include_item_counts:
                row["totalItemCount"] = folder.get("totalItemCount")
                row["unreadItemCount"] = folder.get("unreadItemCount")
            if include_children:
                row["childFolderCount"] = folder.get("childFolderCount")
            rows.append(row)
            if include_children:
                child_id = folder.get("id")
                child_count = folder.get("childFolderCount")
                if isinstance(child_id, str) and isinstance(child_count, int) and child_count > 0:
                    walk(child_id, f"{row['path']}/")

    walk(None, "")
    return dumps({"count": len(rows), "folders": rows})


def create_folder_impl(ctx: AppContext, name: str, parent_folder: str | None) -> str:
    """Creates a new mail folder, optionally nested under an existing folder."""
    graph = ctx.client()
    display = name.strip()
    if not display:
        raise ValueError("Folder name must not be empty")
    parent = (parent_folder or "").strip()
    if parent:
        parent_id = resolve_folder_id(graph, parent)
        path = f"me/mailFolders/{parent_id}/childFolders"
    else:
        path = "me/mailFolders"
    created = graph.post(path, {"displayName": display})
    return dumps(created)


def register_email_tools(server: MCPServer, ctx: AppContext) -> None:
    """Register email tools on the MCP server."""

    @server.tool(
        name="list-folders",
        title="List folders",
        description="Lists mail folders in your Outlook account",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def list_folders(
        includeItemCounts: bool = False,
        includeChildren: bool = False,
    ) -> str:
        """Lists mail folders in your Outlook account.

        Set includeChildren to walk the whole tree at full depth; set
        includeItemCounts to add total/unread item counts.
        """
        try:
            return list_folders_impl(ctx, includeItemCounts, includeChildren)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="create-folder",
        title="Create folder",
        description="Creates a new mail folder",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def create_folder(name: str, parentFolder: str | None = None) -> str:
        """Creates a new mail folder, optionally under an existing folder path."""
        try:
            return create_folder_impl(ctx, name, parentFolder)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc
