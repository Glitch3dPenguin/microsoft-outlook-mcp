"""OneDrive tools: list, search, download, upload, upload-large, share,
create-folder, delete."""

from __future__ import annotations

from typing import Annotated, Any, Literal

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations
from pydantic import Field

from microsoft_outlook_mcp.auth.msal_auth import AuthError
from microsoft_outlook_mcp.context import AppContext
from microsoft_outlook_mcp.graph.client import GraphClient, GraphError
from microsoft_outlook_mcp.tools.util import dumps

# 5 MiB chunk; must be a multiple of 327680 (320 KiB) and under 60 MiB.
CHUNK_SIZE = 5 * 1024 * 1024

CONFLICT_BEHAVIORS = ("rename", "replace", "fail")
LINK_TYPES = ("view", "edit", "embed")
LINK_SCOPES = ("anonymous", "organization")


def _validate_count(count: int) -> None:
    if not 1 <= count <= 50:
        raise ValueError("count must be between 1 and 50")


def _item_base(path: str | None) -> str:
    """Build the drive item-address for a path relative to the drive root.

    '/' or '' -> 'me/drive/root'; '/Documents' -> 'me/drive/root:/Documents'.
    """
    p = (path or "").strip().strip("/")
    if not p:
        return "me/drive/root"
    return f"me/drive/root:/{p}"


def _require_target(item_id: str | None, path: str | None) -> None:
    if not item_id and not path:
        raise ValueError("Either itemId or path must be provided")


def _resolve_item(graph: GraphClient, item_id: str | None, path: str | None) -> dict[str, Any]:
    """Fetch a DriveItem by id or by root-relative path."""
    item: Any = (
        graph.get(f"me/drive/items/{item_id}") if item_id else graph.get(_item_base(path))
    )
    if not isinstance(item, dict) or not item.get("id"):
        label = item_id or f"'{path}'"
        raise GraphError(404, "itemNotFound", f"Drive item not found: {label}")
    return item


def onedrive_list_impl(ctx: AppContext, path: str = "/", count: int = 25) -> str:
    """Lists the children of a folder at a root-relative path."""
    _validate_count(count)
    graph = ctx.client()
    page = graph.get(f"{_item_base(path)}/children", {"$top": str(count)})
    value = page.get("value", []) if isinstance(page, dict) else []
    rows = [
        {
            "id": item.get("id"),
            "name": item.get("name"),
            "folder": "folder" in item if isinstance(item, dict) else False,
            "file": "file" in item if isinstance(item, dict) else False,
            "size": item.get("size") if isinstance(item, dict) else None,
        }
        for item in value
        if isinstance(item, dict)
    ]
    return dumps({"path": path or "/", "count": len(rows), "items": rows})


def onedrive_search_impl(ctx: AppContext, query: str, count: int = 25) -> str:
    """Searches the drive root by query."""
    _validate_count(count)
    query = query.strip()
    if not query:
        raise ValueError("query must not be empty")
    graph = ctx.client()
    page = graph.get("me/drive/root/search", {"q": query, "$top": str(count)})
    value = page.get("value", []) if isinstance(page, dict) else []
    rows = [
        {
            "id": item.get("id"),
            "name": item.get("name"),
            "size": item.get("size"),
            "lastModifiedDateTime": item.get("lastModifiedDateTime"),
        }
        for item in value
        if isinstance(item, dict)
    ]
    return dumps({"query": query, "count": len(rows), "items": rows})


def onedrive_download_impl(ctx: AppContext, item_id: str | None, path: str | None) -> str:
    """Returns a download URL for a file (by id or path)."""
    _require_target(item_id, path)
    graph = ctx.client()
    item = _resolve_item(graph, item_id, path)
    url = item.get("@microsoft.graph.downloadUrl")
    if not isinstance(url, str) or not url:
        raise GraphError(409, "notAFile", "Item is not a downloadable file (it is a folder)")
    return dumps(
        {
            "id": item.get("id"),
            "name": item.get("name"),
            "size": item.get("size"),
            "downloadUrl": url,
        }
    )


def _split_path(path: str) -> tuple[str, str]:
    """Split a destination path into (parent_path, filename)."""
    p = (path or "").strip().strip("/")
    if not p:
        raise ValueError("path must include a filename")
    parent, _, filename = p.rpartition("/")
    if not filename:
        raise ValueError("path must include a filename")
    return parent, filename


def onedrive_upload_impl(
    ctx: AppContext,
    path: str,
    content: str,
    conflictBehavior: str = "rename",
) -> str:
    """Uploads a small file via a single content PUT."""
    if conflictBehavior not in CONFLICT_BEHAVIORS:
        raise ValueError("conflictBehavior must be one of rename, replace, fail")
    graph = ctx.client()
    _parent, filename = _split_path(path)
    body = content.encode("utf-8")
    headers = {"@microsoft.graph.conflictBehavior": conflictBehavior}
    item = graph.put(f"{_item_base(path)}:/content", body, headers=headers)
    item_id = item.get("id") if isinstance(item, dict) else None
    return f"Uploaded {filename} (id: {item_id})."


def _resolve_parent_id(graph: GraphClient, parent_path: str) -> str:
    """Resolve a parent folder path to its DriveItem id."""
    item = graph.get(_item_base(parent_path))
    item_id = item.get("id") if isinstance(item, dict) else None
    if not isinstance(item_id, str):
        label = parent_path or "root"
        raise GraphError(404, "itemNotFound", f"Parent folder not found: {label}")
    return item_id


def _chunked_put(graph: GraphClient, upload_url: str, data: bytes) -> dict[str, Any]:
    """PUT bytes to a presigned upload URL in chunks until completion."""
    total = len(data)
    if total == 0:
        resp = graph.put_raw(upload_url, b"", headers={"Content-Range": "bytes 0-0/0"}, auth=False)
        return _upload_item(resp)
    start = 0
    while True:
        end = min(start + CHUNK_SIZE, total) - 1
        content_range = f"bytes {start}-{end}/{total}"
        resp = graph.put_raw(
            upload_url, data[start : end + 1], headers={"Content-Range": content_range}, auth=False
        )
        if resp.status_code in (200, 201):
            return _upload_item(resp)
        # 202 Accepted -> continue with the next chunk.
        start = end + 1


def _upload_item(resp: Any) -> dict[str, Any]:
    try:
        payload = resp.json()
    except ValueError:
        return {"id": None}
    return payload if isinstance(payload, dict) else {"id": None}


def onedrive_upload_large_impl(
    ctx: AppContext,
    path: str,
    content: str,
    conflictBehavior: str = "rename",
) -> str:
    """Uploads a large file via a chunked upload session."""
    if conflictBehavior not in CONFLICT_BEHAVIORS:
        raise ValueError("conflictBehavior must be one of rename, replace, fail")
    graph = ctx.client()
    parent_path, filename = _split_path(path)
    parent_id = _resolve_parent_id(graph, parent_path)
    session = graph.post(
        f"me/drive/items/{parent_id}:/{filename}:/createUploadSession",
        {"item": {"@microsoft.graph.conflictBehavior": conflictBehavior, "name": filename}},
    )
    upload_url = session.get("uploadUrl") if isinstance(session, dict) else None
    if not isinstance(upload_url, str) or not upload_url:
        raise GraphError(500, "unexpected_response", "upload session did not return an uploadUrl")
    data = content.encode("utf-8")
    item = _chunked_put(graph, upload_url, data)
    item_id = item.get("id")
    return f"Uploaded {filename} (id: {item_id})."


def onedrive_share_impl(
    ctx: AppContext,
    item_id: str | None,
    path: str | None,
    link_type: str = "view",
    scope: str = "anonymous",
) -> str:
    """Creates a sharing link for a file or folder."""
    _require_target(item_id, path)
    if link_type not in LINK_TYPES:
        raise ValueError("type must be one of view, edit, embed")
    if scope not in LINK_SCOPES:
        raise ValueError("scope must be one of anonymous, organization")
    graph = ctx.client()
    target = item_id or _resolve_item(graph, item_id, path)["id"]
    link = graph.post(
        f"me/drive/items/{target}/createLink",
        {"type": link_type, "scope": scope},
    )
    if not isinstance(link, dict):
        raise GraphError(500, "unexpected_response", "createLink response was not an object")
    web_url = link.get("webUrl")
    if not isinstance(web_url, str) or not web_url:
        raise GraphError(500, "unexpected_response", "createLink did not return a webUrl")
    return dumps(
        {
            "id": target,
            "type": link.get("type"),
            "scope": link.get("scope"),
            "role": link.get("role"),
            "webUrl": web_url,
        }
    )


def onedrive_create_folder_impl(ctx: AppContext, name: str, path: str = "/") -> str:
    """Creates a folder under a root-relative parent path."""
    name = name.strip()
    if not name:
        raise ValueError("name must not be empty")
    graph = ctx.client()
    body = {"name": name, "folder": {}, "@microsoft.graph.conflictBehavior": "rename"}
    item = graph.post(f"{_item_base(path)}/children", body)
    item_id = item.get("id") if isinstance(item, dict) else None
    return f"Folder '{name}' created (id: {item_id})."


def onedrive_delete_impl(ctx: AppContext, item_id: str | None, path: str | None) -> str:
    """Deletes a file or folder by id or path."""
    _require_target(item_id, path)
    graph = ctx.client()
    target = item_id or _resolve_item(graph, item_id, path)["id"]
    label = target
    graph.delete(f"me/drive/items/{target}")
    return f"Deleted {label}."


def register_onedrive_tools(server: MCPServer, ctx: AppContext) -> None:
    """Register OneDrive tools on the MCP server."""

    @server.tool(
        name="onedrive-list",
        title="OneDrive list",
        description="List files and folders in OneDrive at a specific path",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def onedrive_list(
        path: Annotated[str, Field(description="Path to list, e.g. /Documents")] = "/",
        count: Annotated[int, Field(description="Items to retrieve, 1-50", ge=1, le=50)] = 25,
    ) -> str:
        """List files and folders in OneDrive at a specific path."""
        try:
            return onedrive_list_impl(ctx, path, count)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="onedrive-search",
        title="OneDrive search",
        description="Search for files in OneDrive by name or content",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def onedrive_search(
        query: Annotated[str, Field(description="Search query to find files")],
        count: Annotated[int, Field(description="Results to return, 1-50", ge=1, le=50)] = 25,
    ) -> str:
        """Search for files in OneDrive by name or content."""
        try:
            return onedrive_search_impl(ctx, query, count)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="onedrive-download",
        title="OneDrive download",
        description="Get a download URL for a file. Provide itemId or path.",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def onedrive_download(
        itemId: Annotated[str | None, Field(description="ID of the item to download")] = None,
        path: Annotated[str | None, Field(description="Path to the file")] = None,
    ) -> str:
        """Get a download URL for a file in OneDrive."""
        try:
            return onedrive_download_impl(ctx, itemId, path)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="onedrive-upload",
        title="OneDrive upload",
        description="Upload a small file (< 4MB) to OneDrive",
        annotations=ToolAnnotations(read_only_hint=False, open_world_hint=True),
    )
    def onedrive_upload(
        path: Annotated[str, Field(description="Destination path including filename")],
        content: Annotated[str, Field(description="File content to upload")],
        conflictBehavior: Annotated[
            Literal["rename", "replace", "fail"], Field(description="Conflict behavior")
        ] = "rename",
    ) -> str:
        """Upload a small file (< 4MB) to OneDrive."""
        try:
            return onedrive_upload_impl(ctx, path, content, conflictBehavior)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="onedrive-upload-large",
        title="OneDrive upload large",
        description="Upload a large file (> 4MB) to OneDrive using chunked upload",
        annotations=ToolAnnotations(read_only_hint=False, open_world_hint=True),
    )
    def onedrive_upload_large(
        path: Annotated[str, Field(description="Destination path including filename")],
        content: Annotated[str, Field(description="File content to upload")],
        conflictBehavior: Annotated[
            Literal["rename", "replace", "fail"], Field(description="Conflict behavior")
        ] = "rename",
    ) -> str:
        """Upload a large file (> 4MB) to OneDrive using chunked upload."""
        try:
            return onedrive_upload_large_impl(ctx, path, content, conflictBehavior)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="onedrive-share",
        title="OneDrive share",
        description="Create a sharing link for a file or folder. Provide itemId or path.",
        annotations=ToolAnnotations(read_only_hint=False, open_world_hint=True),
    )
    def onedrive_share(
        itemId: Annotated[str | None, Field(description="ID of the item to share")] = None,
        path: Annotated[str | None, Field(description="Path to the item")] = None,
        type: Annotated[
            Literal["view", "edit", "embed"], Field(description="Link type")
        ] = "view",
        scope: Annotated[
            Literal["anonymous", "organization"], Field(description="Link scope")
        ] = "anonymous",
    ) -> str:
        """Create a sharing link for a file or folder in OneDrive."""
        try:
            return onedrive_share_impl(ctx, itemId, path, type, scope)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="onedrive-create-folder",
        title="OneDrive create folder",
        description="Create a new folder in OneDrive",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def onedrive_create_folder(
        name: Annotated[str, Field(description="Name of the new folder")],
        path: Annotated[str, Field(description="Parent folder path")] = "/",
    ) -> str:
        """Create a new folder in OneDrive."""
        try:
            return onedrive_create_folder_impl(ctx, name, path)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="onedrive-delete",
        title="OneDrive delete",
        description="Delete a file or folder from OneDrive. Provide itemId or path.",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def onedrive_delete(
        itemId: Annotated[str | None, Field(description="ID of the item to delete")] = None,
        path: Annotated[str | None, Field(description="Path to the item")] = None,
    ) -> str:
        """Delete a file or folder from OneDrive."""
        try:
            return onedrive_delete_impl(ctx, itemId, path)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc
