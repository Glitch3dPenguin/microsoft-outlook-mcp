"""Email tools: folder resolution first (the foundation for every other tool).

Folder semantics (hard requirements):
- Nested folders resolve by slash path, e.g. ``Inbox/Sub/Deep``: top-level
  ``mailFolders`` first, then ``childFolders`` per segment, with
  case-insensitive ``displayName`` matching.
- An unknown folder name is an explicit error naming the missing folder.
  Never silently fall back to inbox.
"""

from __future__ import annotations

import base64
import html as html_lib
import re
from pathlib import Path
from typing import Annotated, Any, Literal

from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import ToolAnnotations
from pydantic import Field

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


def _validate_count(count: int) -> None:
    if not 1 <= count <= 50:
        raise ValueError("count must be between 1 and 50")


def _quote(value: str) -> str:
    """Escape a string for use inside a single-quoted KQL expression."""
    return value.replace("'", "''")


def _quote_search(value: str) -> str:
    """Escape a string for use inside a double-quoted OData $search phrase."""
    backslash = chr(92)
    quote = chr(34)
    return value.replace(backslash, backslash * 2).replace(quote, backslash + quote)


def _split_addresses(value: str | None) -> list[str]:
    if not value:
        return []
    addresses = [part.strip() for part in value.split(",") if part.strip()]
    if not addresses:
        raise ValueError(f"address list is empty: {value!r}")
    return addresses


def _email_recipients(value: str | None) -> list[dict[str, dict[str, str]]]:
    return [{"emailAddress": {"address": address}} for address in _split_addresses(value)]


def _address(value: Any) -> str | None:
    if isinstance(value, dict):
        inner = value.get("emailAddress")
        if isinstance(inner, dict):
            address = inner.get("address")
            if isinstance(address, str):
                return address
    return None


def _addresses(values: Any) -> list[str]:
    result: list[str] = []
    if isinstance(values, list):
        for value in values:
            address = _address(value)
            if address:
                result.append(address)
    return result


def _html_to_text(document: str) -> str:
    """Reduce an HTML body to visible text (drops script/style and markup)."""
    text = re.sub(r"(?is)<(script|style)\b.*?</\1>", " ", document)
    text = re.sub(r"(?i)<br\s*/?>", "\n", text)
    text = re.sub(r"(?i)</(p|div|tr|li|h[1-6])>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = html_lib.unescape(text)
    lines = [line.strip() for line in text.splitlines()]
    return "\n".join(line for line in lines if line)


MESSAGE_SELECT = (
    "id,subject,from,toRecipients,receivedDateTime,isRead,importance,hasAttachments,bodyPreview"
)


def list_emails_impl(ctx: AppContext, folder: str = "inbox", count: int = 10) -> str:
    """Lists recent emails from a folder, newest first (max 50)."""
    _validate_count(count)
    graph = ctx.client()
    folder_id = resolve_folder_id(graph, folder)
    params = {
        "$top": str(count),
        "$orderby": "receivedDateTime desc",
        "$select": MESSAGE_SELECT,
    }
    page = graph.get(f"me/mailFolders/{folder_id}/messages", params)
    value = page.get("value", []) if isinstance(page, dict) else []
    return dumps({"folder": folder, "count": len(value), "messages": value})


def search_emails_impl(
    ctx: AppContext,
    query: str,
    folder: str = "inbox",
    from_: str | None = None,
    to: str | None = None,
    subject: str | None = None,
    hasAttachments: bool | None = None,
    unreadOnly: bool | None = None,
    count: int = 10,
) -> str:
    """Searches a folder with a KQL query plus optional from/to/subject filters."""
    _validate_count(count)
    query = query.strip()
    if not query:
        raise ValueError("query must not be empty")
    graph = ctx.client()
    folder_id = resolve_folder_id(graph, folder)
    filters: list[str] = []
    if from_:
        filters.append(f"from/emailAddress/address eq '{_quote(from_.strip())}'")
    if to:
        filters.append(f"toRecipients/0/emailAddress/address eq '{_quote(to.strip())}'")
    if subject:
        filters.append(f"subject eq '{_quote(subject.strip())}'")
    if hasAttachments is not None:
        filters.append(f"hasAttachments eq {'true' if hasAttachments else 'false'}")
    if unreadOnly:
        filters.append("isRead eq false")
    params: dict[str, str] = {
        "$top": str(count),
        "$select": MESSAGE_SELECT,
        "$search": f'"{_quote_search(query)}"',
    }
    if filters:
        params["$filter"] = " and ".join(filters)
    page = graph.get(f"me/mailFolders/{folder_id}/messages", params)
    value = page.get("value", []) if isinstance(page, dict) else []
    return dumps({"folder": folder, "query": query, "count": len(value), "messages": value})


def read_email_impl(ctx: AppContext, id: str, includeRawHtml: bool = False) -> str:
    """Reads a message; HTML bodies are reduced to visible text by default."""
    graph = ctx.client()
    message = graph.get(f"me/messages/{id}")
    if not isinstance(message, dict):
        raise GraphError(500, "unexpected_response", "message payload was not an object")
    body = message.get("body") or {}
    content = str(body.get("content") or "")
    content_type = str(body.get("contentType") or "Text")
    is_html = content_type.lower() == "html"
    result: dict[str, Any] = {
        "id": message.get("id"),
        "subject": message.get("subject"),
        "from": _address(message.get("from")),
        "to": _addresses(message.get("toRecipients")),
        "receivedDateTime": message.get("receivedDateTime"),
        "isRead": message.get("isRead"),
        "importance": message.get("importance"),
        "hasAttachments": message.get("hasAttachments"),
        "bodyText": _html_to_text(content) if is_html else content,
    }
    if includeRawHtml and is_html:
        result["rawHtml"] = content
    return dumps(result)


def send_email_impl(
    ctx: AppContext,
    to: str,
    subject: str,
    body: str,
    cc: str | None = None,
    bcc: str | None = None,
    isHtml: bool = False,
    importance: str = "normal",
    saveToSentItems: bool = True,
) -> str:
    """Sends a message via /me/sendMail."""
    if not to.strip():
        raise ValueError("to must not be empty")
    if not subject.strip():
        raise ValueError("subject must not be empty")
    if importance not in ("normal", "high", "low"):
        raise ValueError("importance must be one of normal, high, low")
    graph = ctx.client()
    message: dict[str, Any] = {
        "subject": subject,
        "body": {"contentType": "HTML" if isHtml else "Text", "content": body or ""},
        "toRecipients": _email_recipients(to),
    }
    cc_recipients = _email_recipients(cc)
    if cc_recipients:
        message["ccRecipients"] = cc_recipients
    bcc_recipients = _email_recipients(bcc)
    if bcc_recipients:
        message["bccRecipients"] = bcc_recipients
    if importance != "normal":
        message["importance"] = importance
    graph.post("me/sendMail", {"message": message, "saveToSentItems": saveToSentItems})
    return f"Email sent to {', '.join(_split_addresses(to))}."


def draft_email_impl(
    ctx: AppContext,
    to: str | None = None,
    cc: str | None = None,
    bcc: str | None = None,
    subject: str | None = None,
    body: str | None = None,
    importance: str | None = None,
) -> str:
    """Saves a draft via POST /me/messages; all fields optional."""
    if not any(part for part in (to, cc, bcc, subject, body)):
        raise ValueError("Nothing to draft: provide at least one of to, cc, bcc, subject, or body")
    if importance is not None and importance not in ("normal", "high", "low"):
        raise ValueError("importance must be one of normal, high, low")
    graph = ctx.client()
    message: dict[str, Any] = {"subject": subject or ""}
    if body is not None:
        message["body"] = {"contentType": "Text", "content": body}
    to_recipients = _email_recipients(to)
    if to_recipients:
        message["toRecipients"] = to_recipients
    cc_recipients = _email_recipients(cc)
    if cc_recipients:
        message["ccRecipients"] = cc_recipients
    bcc_recipients = _email_recipients(bcc)
    if bcc_recipients:
        message["bccRecipients"] = bcc_recipients
    if importance is not None and importance != "normal":
        message["importance"] = importance
    created = graph.post("me/messages", message)
    created_id = created.get("id") if isinstance(created, dict) else None
    return f"Draft created (id: {created_id})."


def mark_as_read_impl(ctx: AppContext, id: str, isRead: bool = True) -> str:
    """Marks a message as read (or unread when isRead is false)."""
    graph = ctx.client()
    graph.patch(f"me/messages/{id}", {"isRead": isRead})
    return "Email marked as read." if isRead else "Email marked as unread."


def delete_email_impl(ctx: AppContext, id: str, permanent: bool = False) -> str:
    """Deletes a message: soft delete by default, hard delete with permanent."""
    graph = ctx.client()
    if permanent:
        graph.post(f"me/messages/{id}/permanentDelete")
        return "Email permanently deleted."
    graph.delete(f"me/messages/{id}")
    return "Email moved to Deleted Items."


def move_emails_impl(
    ctx: AppContext,
    emailIds: str,
    targetFolder: str,
    sourceFolder: str = "inbox",
) -> str:
    """Moves a comma-separated list of messages to a target folder."""
    ids = [part.strip() for part in emailIds.split(",") if part.strip()]
    if not ids:
        raise ValueError("emailIds must not be empty")
    graph = ctx.client()
    source_id = resolve_folder_id(graph, sourceFolder)
    target_id = resolve_folder_id(graph, targetFolder)
    for message_id in ids:
        graph.post(f"me/mailFolders/{source_id}/messages/{message_id}/move", {"id": target_id})
    return f"Moved {len(ids)} message(s) from {sourceFolder} to {targetFolder}."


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

    @server.tool(
        name="list-emails",
        title="List emails",
        description="Lists recent emails from your inbox",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def list_emails(
        folder: Annotated[
            str, Field(description="Mail folder (slash path), default inbox")
        ] = "inbox",
        count: Annotated[int, Field(description="Max results, 1-50", ge=1, le=50)] = 10,
    ) -> str:
        """Lists recent emails from your inbox.

        folder is a slash path (e.g. Inbox/Sub); an unknown folder is an error.
        """
        try:
            return list_emails_impl(ctx, folder, count)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="search-emails",
        title="Search emails",
        description="Search for emails using various criteria",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def search_emails(
        query: Annotated[str, Field(description="KQL search query")],
        folder: Annotated[str, Field(description="Mail folder (slash path)")] = "inbox",
        from_: Annotated[
            str | None, Field(alias="from", description="Sender address filter")
        ] = None,
        to: Annotated[str | None, Field(description="Recipient address filter")] = None,
        subject: Annotated[str | None, Field(description="Subject text filter")] = None,
        hasAttachments: Annotated[
            bool | None, Field(description="Only messages with attachments")
        ] = None,
        unreadOnly: Annotated[bool | None, Field(description="Only unread messages")] = None,
        count: Annotated[int, Field(description="Max results, 1-50", ge=1, le=50)] = 10,
    ) -> str:
        """Search for emails using various criteria."""
        raise NotImplementedError  # replaced by the alias shim below

    def _search_shim(**kwargs: Any) -> str:
        kwargs["from_"] = kwargs.pop("from", None)
        try:
            return search_emails_impl(ctx, **kwargs)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    server._tool_manager._tools["search-emails"].fn = _search_shim

    @server.tool(
        name="read-email",
        title="Read email",
        description=(
            "Reads the content of a specific email. HTML bodies are sanitized to "
            "visible text unless includeRawHtml is true."
        ),
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def read_email(
        id: Annotated[str, Field(description="Message id")],
        includeRawHtml: Annotated[bool, Field(description="Also return the raw HTML body")] = False,
    ) -> str:
        """Reads the content of a specific email."""
        try:
            return read_email_impl(ctx, id, includeRawHtml)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="send-email",
        title="Send email",
        description="Composes and sends a new email. Supports plain text and HTML.",
        annotations=ToolAnnotations(read_only_hint=False, open_world_hint=True),
    )
    def send_email(
        to: Annotated[str, Field(description="Comma-separated recipient addresses")],
        subject: Annotated[str, Field(description="Subject line")],
        body: Annotated[str, Field(description="Message body")],
        cc: Annotated[str | None, Field(description="Comma-separated cc addresses")] = None,
        bcc: Annotated[str | None, Field(description="Comma-separated bcc addresses")] = None,
        isHtml: Annotated[bool, Field(description="Body is HTML")] = False,
        importance: Literal["normal", "high", "low"] = "normal",
        saveToSentItems: Annotated[bool, Field(description="Copy to Sent Items")] = True,
    ) -> str:
        """Composes and sends a new email. Supports both plain text and HTML content."""
        try:
            return send_email_impl(
                ctx, to, subject, body, cc, bcc, isHtml, importance, saveToSentItems
            )
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="draft-email",
        title="Draft email",
        description="Creates and saves an email draft in Outlook",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def draft_email(
        to: Annotated[str | None, Field(description="Comma-separated recipients")] = None,
        cc: Annotated[str | None, Field(description="Comma-separated cc addresses")] = None,
        bcc: Annotated[str | None, Field(description="Comma-separated bcc addresses")] = None,
        subject: Annotated[str | None, Field(description="Subject line")] = None,
        body: Annotated[str | None, Field(description="Message body (plain text)")] = None,
        importance: Annotated[
            Literal["normal", "high", "low"] | None, Field(description="Importance")
        ] = None,
    ) -> str:
        """Creates and saves an email draft in Outlook."""
        try:
            return draft_email_impl(ctx, to, cc, bcc, subject, body, importance)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="mark-as-read",
        title="Mark as read",
        description="Marks an email as read or unread",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def mark_as_read(
        id: Annotated[str, Field(description="Message id")],
        isRead: Annotated[bool, Field(description="True for read, false for unread")] = True,
    ) -> str:
        """Marks an email as read or unread."""
        try:
            return mark_as_read_impl(ctx, id, isRead)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="delete-email",
        title="Delete email",
        description=(
            "Deletes an email by moving it to Deleted Items (trash). "
            "Use permanent=true to hard delete."
        ),
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def delete_email(
        id: Annotated[str, Field(description="Message id")],
        permanent: Annotated[
            bool, Field(description="Permanently delete instead of trashing")
        ] = False,
    ) -> str:
        """Deletes an email; permanent=true hard deletes it."""
        try:
            return delete_email_impl(ctx, id, permanent)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="move-emails",
        title="Move emails",
        description="Moves emails from one folder to another",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def move_emails(
        emailIds: Annotated[str, Field(description="Comma-separated message ids")],
        targetFolder: Annotated[str, Field(description="Destination folder (slash path)")],
        sourceFolder: Annotated[str, Field(description="Source folder (slash path)")] = "inbox",
    ) -> str:
        """Moves emails from one folder to another."""
        try:
            return move_emails_impl(ctx, emailIds, targetFolder, sourceFolder)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="list-rules",
        title="List rules",
        description="Lists inbox rules in your Outlook account",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def list_rules(
        includeDetails: Annotated[
            bool, Field(description="Include conditions, actions, and exceptions")
        ] = False,
    ) -> str:
        """Lists inbox rules in your Outlook account."""
        try:
            return list_rules_impl(ctx, includeDetails)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="create-rule",
        title="Create rule",
        description="Creates a new inbox rule",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def create_rule(
        name: Annotated[str, Field(description="Rule display name")],
        fromAddresses: Annotated[
            str | None, Field(description="Comma-separated sender addresses to match")
        ] = None,
        containsSubject: Annotated[
            str | None, Field(description="Subject text to match")
        ] = None,
        hasAttachments: Annotated[
            bool | None, Field(description="Match messages with attachments")
        ] = None,
        moveToFolder: Annotated[
            str | None, Field(description="Folder to move matching messages into")
        ] = None,
        markAsRead: Annotated[
            bool | None, Field(description="Mark matching messages as read")
        ] = None,
        isEnabled: Annotated[bool, Field(description="Enable the rule immediately")] = True,
        sequence: Annotated[int, Field(description="Execution order among rules")] = 100,
    ) -> str:
        """Creates a new inbox rule."""
        try:
            return create_rule_impl(
                ctx, name, fromAddresses, containsSubject, hasAttachments,
                moveToFolder, markAsRead, isEnabled, sequence,
            )
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="edit-rule-sequence",
        title="Edit rule sequence",
        description="Changes the execution order of an existing inbox rule",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def edit_rule_sequence(
        ruleName: Annotated[str, Field(description="Rule display name")],
        sequence: Annotated[int, Field(description="New execution order")],
    ) -> str:
        """Changes the execution order of an existing inbox rule."""
        try:
            return edit_rule_sequence_impl(ctx, ruleName, sequence)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="list-attachments",
        title="List attachments",
        description="Lists the attachments of a specific email",
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def list_attachments(id: Annotated[str, Field(description="Message id")]) -> str:
        """Lists the attachments of a specific email."""
        try:
            return list_attachments_impl(ctx, id)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="read-attachment",
        title="Read attachment",
        description=(
            "Reads an attachment from an email. Text content is returned as text; "
            "binary content is returned base64-encoded."
        ),
        annotations=ToolAnnotations(read_only_hint=True),
    )
    def read_attachment(
        id: Annotated[str, Field(description="Message id")],
        attachmentId: Annotated[str, Field(description="Attachment id")],
    ) -> str:
        """Reads an attachment from an email (text or base64)."""
        try:
            return read_attachment_impl(ctx, id, attachmentId)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc

    @server.tool(
        name="download-attachment",
        title="Download attachment",
        description="Downloads an email attachment to a local file",
        annotations=ToolAnnotations(read_only_hint=False),
    )
    def download_attachment(
        id: Annotated[str, Field(description="Message id")],
        attachmentId: Annotated[str, Field(description="Attachment id")],
        outPath: Annotated[str, Field(description="Local file path to write to")],
    ) -> str:
        """Downloads an email attachment to a local file."""
        try:
            return download_attachment_impl(ctx, id, attachmentId, outPath)
        except (GraphError, AuthError, ValueError) as exc:
            raise ToolError(str(exc)) from exc


def list_rules_impl(ctx: AppContext, includeDetails: bool = False) -> str:
    """Lists inbox rules, sorted by execution sequence."""
    graph = ctx.client()
    rules = graph.fetch_all("me/mailFolders/inbox/messageRules")
    rows: list[dict[str, Any]] = []
    for rule in rules:
        row: dict[str, Any] = {
            "id": rule.get("id"),
            "displayName": rule.get("displayName"),
            "sequence": rule.get("sequence"),
            "isEnabled": rule.get("isEnabled"),
        }
        if includeDetails:
            row["conditions"] = rule.get("conditions")
            row["actions"] = rule.get("actions")
            row["exceptions"] = rule.get("exceptions")
        rows.append(row)
    rows.sort(key=lambda r: (r.get("sequence") is None, r.get("sequence") or 0))
    return dumps({"count": len(rows), "rules": rows})


def create_rule_impl(
    ctx: AppContext,
    name: str,
    fromAddresses: str | None = None,
    containsSubject: str | None = None,
    hasAttachments: bool | None = None,
    moveToFolder: str | None = None,
    markAsRead: bool | None = None,
    isEnabled: bool = True,
    sequence: int = 100,
) -> str:
    """Creates an inbox rule from conditions and actions."""
    if not name.strip():
        raise ValueError("name must not be empty")
    graph = ctx.client()
    conditions: dict[str, Any] = {}
    actions: dict[str, Any] = {}
    if fromAddresses:
        conditions["senderContains"] = _split_addresses(fromAddresses)
    if containsSubject:
        conditions["subjectContains"] = [containsSubject.strip()]
    if hasAttachments:
        conditions["hasAttachments"] = True
    if moveToFolder:
        actions["moveToFolder"] = resolve_folder_id(graph, moveToFolder)
    if markAsRead:
        actions["markAsRead"] = True
    body: dict[str, Any] = {
        "displayName": name.strip(),
        "sequence": sequence,
        "isEnabled": isEnabled,
        "actions": actions,
    }
    if conditions:
        body["conditions"] = conditions
    created = graph.post("me/mailFolders/inbox/messageRules", body)
    return dumps(created)


def edit_rule_sequence_impl(ctx: AppContext, ruleName: str, sequence: int) -> str:
    """Sets a rule's execution order, looking the rule up by display name."""
    if not ruleName.strip():
        raise ValueError("ruleName must not be empty")
    graph = ctx.client()
    rules = graph.fetch_all("me/mailFolders/inbox/messageRules")
    key = ruleName.strip().casefold()
    matches = [r for r in rules if str(r.get("displayName", "")).strip().casefold() == key]
    if not matches:
        names = ", ".join(str(r.get("displayName")) for r in rules) or "(none)"
        raise ValueError(f"Rule not found: '{ruleName}'. Existing rules: {names}")
    if len(matches) > 1:
        raise ValueError(f"Ambiguous rule name: '{ruleName}' matches {len(matches)} rules")
    rule = matches[0]
    graph.patch(f"me/mailFolders/inbox/messageRules/{rule.get('id')}", {"sequence": sequence})
    return f"Rule '{rule.get('displayName')}' sequence set to {sequence}."


def list_attachments_impl(ctx: AppContext, id: str) -> str:
    """Lists the attachments of a message."""
    graph = ctx.client()
    page = graph.get(f"me/messages/{id}/attachments")
    value = page.get("value", []) if isinstance(page, dict) else []
    rows = [
        {
            "id": att.get("id"),
            "name": att.get("name"),
            "size": att.get("size"),
            "contentType": att.get("contentType"),
        }
        for att in value
        if isinstance(att, dict)
    ]
    return dumps({"messageId": id, "count": len(rows), "attachments": rows})


def _fetch_attachment_content(graph: Any, id: str, attachmentId: str) -> tuple[bytes, str, str]:
    """Return (bytes, content type, name) for an attachment."""
    page = graph.get(f"me/messages/{id}/attachments")
    content_type = "application/octet-stream"
    name = attachmentId
    value = page.get("value", []) if isinstance(page, dict) else []
    for att in value:
        if isinstance(att, dict) and att.get("id") == attachmentId:
            content_type = str(att.get("contentType") or "application/octet-stream")
            name = str(att.get("name") or attachmentId)
            break
    content = graph.get(f"me/messages/{id}/attachments/{attachmentId}/$value")
    if not isinstance(content, (bytes, bytearray)):
        raise GraphError(500, "unexpected_response", "attachment content was not binary")
    return bytes(content), content_type, name


def read_attachment_impl(ctx: AppContext, id: str, attachmentId: str) -> str:
    """Returns an attachment as text (text/*) or base64 (binary)."""
    graph = ctx.client()
    data, content_type, name = _fetch_attachment_content(graph, id, attachmentId)
    payload: dict[str, Any] = {
        "name": name,
        "contentType": content_type,
        "size": len(data),
    }
    if content_type.startswith("text/"):
        payload["text"] = data.decode("utf-8", errors="replace")
    else:
        payload["base64"] = base64.b64encode(data).decode("ascii")
    return dumps(payload)


def download_attachment_impl(ctx: AppContext, id: str, attachmentId: str, outPath: str) -> str:
    """Writes an attachment to a local file and reports the path and size."""
    graph = ctx.client()
    data, _content_type, _name = _fetch_attachment_content(graph, id, attachmentId)
    target = Path(outPath).expanduser()
    if str(target.parent) and not target.parent.exists():
        target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(data)
    return dumps({"path": str(target), "size": len(data)})

