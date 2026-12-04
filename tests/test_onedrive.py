"""Tests for the OneDrive tools."""

from __future__ import annotations

import json

import pytest

from conftest import FakeGraph, _FakeResponse, make_ctx
from microsoft_outlook_mcp.tools.onedrive import (
    CHUNK_SIZE,
    onedrive_create_folder_impl,
    onedrive_delete_impl,
    onedrive_download_impl,
    onedrive_list_impl,
    onedrive_search_impl,
    onedrive_share_impl,
    onedrive_upload_impl,
    onedrive_upload_large_impl,
)

MI = 1024 * 1024


def test_list_root() -> None:
    value = [
        {"id": "1", "name": "a.txt", "file": {"size": 10}, "size": 10},
        {"id": "2", "name": "Sub", "folder": {}},
    ]
    fake = FakeGraph().route("GET", "me/drive/root/children", {"value": value})
    ctx = make_ctx(fake)
    payload = json.loads(onedrive_list_impl(ctx, "/", 25))
    assert payload["path"] == "/"
    assert payload["count"] == 2
    assert payload["items"][0]["file"] is True
    assert payload["items"][1]["folder"] is True
    assert fake.last_params == {"$top": "25"}


def test_list_subpath_uses_path_address() -> None:
    fake = FakeGraph().route("GET", "me/drive/root:/Documents/children", {"value": []})
    ctx = make_ctx(fake)
    payload = json.loads(onedrive_list_impl(ctx, "/Documents", 10))
    assert payload["count"] == 0
    assert ("GET", "me/drive/root:/Documents/children") in fake.calls
    assert fake.last_params == {"$top": "10"}


def test_list_count_bounds() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="count"):
        onedrive_list_impl(ctx, "/", 51)


def test_search_sends_query_and_top() -> None:
    fake = FakeGraph().route("GET", "me/drive/root/search", {"value": [{"id": "1", "name": "x"}]})
    ctx = make_ctx(fake)
    payload = json.loads(onedrive_search_impl(ctx, "report", 15))
    assert payload["query"] == "report"
    assert payload["count"] == 1
    assert fake.last_params == {"q": "report", "$top": "15"}


def test_search_rejects_empty() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="query"):
        onedrive_search_impl(ctx, "   ")


def test_download_by_path_returns_url() -> None:
    item = {"id": "1", "name": "a.txt", "size": 5, "@microsoft.graph.downloadUrl": "https://dl/a"}
    fake = FakeGraph().route("GET", "me/drive/root:/Docs/a.txt", item)
    ctx = make_ctx(fake)
    payload = json.loads(onedrive_download_impl(ctx, None, "/Docs/a.txt"))
    assert payload["downloadUrl"] == "https://dl/a"
    assert payload["id"] == "1"


def test_download_by_id() -> None:
    item = {"id": "9", "name": "b.bin", "@microsoft.graph.downloadUrl": "https://dl/b"}
    fake = FakeGraph().route("GET", "me/drive/items/9", item)
    ctx = make_ctx(fake)
    payload = json.loads(onedrive_download_impl(ctx, "9", None))
    assert payload["downloadUrl"] == "https://dl/b"


def test_download_requires_target() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="Either itemId or path"):
        onedrive_download_impl(ctx, None, None)


def test_download_folder_has_no_url() -> None:
    item = {"id": "2", "name": "Sub", "folder": {}}
    fake = FakeGraph().route("GET", "me/drive/root:/Sub", item)
    ctx = make_ctx(fake)
    with pytest.raises(Exception, match="not a downloadable file"):
        onedrive_download_impl(ctx, None, "/Sub")


def test_upload_small_puts_content() -> None:
    fake = FakeGraph().route("PUT", "me/drive/root:/Documents/myfile.txt:/content", {"id": "n1"})
    ctx = make_ctx(fake)
    result = onedrive_upload_impl(ctx, "/Documents/myfile.txt", "hello", "replace")
    assert "myfile.txt" in result
    assert fake.last_body == b"hello"
    assert fake.last_params == {"@microsoft.graph.conflictBehavior": "replace"}


def test_upload_small_default_root() -> None:
    fake = FakeGraph().route("PUT", "me/drive/root:/top.txt:/content", {"id": "n2"})
    ctx = make_ctx(fake)
    onedrive_upload_impl(ctx, "/top.txt", "x")
    assert ("PUT", "me/drive/root:/top.txt:/content") in fake.calls
    assert fake.last_params == {"@microsoft.graph.conflictBehavior": "rename"}


def test_upload_rejects_bad_conflict() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="conflictBehavior"):
        onedrive_upload_impl(ctx, "/a.txt", "x", "overwrite")


def test_upload_requires_filename() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="filename"):
        onedrive_upload_impl(ctx, "/", "x")


def _large_setup() -> FakeGraph:
    return (
        FakeGraph()
        .route("GET", "me/drive/root:/Big", {"id": "big-id"})
        .route(
            "POST",
            "me/drive/items/big-id:/huge.bin:/createUploadSession",
            {"uploadUrl": "https://up.example/session"},
        )
    )


def test_upload_large_chunks_until_done() -> None:
    fake = _large_setup()
    url = "https://up.example/session"
    # 6 MiB of content -> 2 chunks (5 MiB + 1 MiB).
    fake.route("PUT_RAW", url, [_FakeResponse(202), _FakeResponse(201, {"id": "up1"})])
    ctx = make_ctx(fake)
    content = "a" * (6 * MI)
    result = onedrive_upload_large_impl(ctx, "/Big/huge.bin", content, "fail")
    assert "huge.bin" in result
    # Parent resolved and session created.
    assert ("POST", "me/drive/items/big-id:/huge.bin:/createUploadSession") in fake.calls
    assert fake.last_post_body == {
        "item": {"@microsoft.graph.conflictBehavior": "fail", "name": "huge.bin"}
    }
    # Two chunked PUTs to the presigned URL, without an auth header.
    put_calls = [c for c in fake.calls if c == ("PUT_RAW", url)]
    assert len(put_calls) == 2
    assert fake.last_auth is False
    total = 6 * MI
    assert fake.last_params == {"Content-Range": f"bytes {5 * MI}-{total - 1}/{total}"}


def test_upload_large_single_chunk_small() -> None:
    fake = _large_setup()
    url = "https://up.example/session"
    fake.route(
        "POST",
        "me/drive/items/big-id:/small.bin:/createUploadSession",
        {"uploadUrl": url},
    )
    fake.route("PUT_RAW", url, _FakeResponse(201, {"id": "up2"}))
    ctx = make_ctx(fake)
    result = onedrive_upload_large_impl(ctx, "/Big/small.bin", "tiny", "rename")
    assert "small.bin" in result
    assert fake.last_params == {"Content-Range": "bytes 0-3/4"}


def test_upload_large_missing_parent() -> None:
    fake = FakeGraph().route("GET", "me/drive/root:/Nope", {"name": "x"})
    ctx = make_ctx(fake)
    with pytest.raises(Exception, match="Parent folder not found"):
        onedrive_upload_large_impl(ctx, "/Nope/f.bin", "x")


def test_share_by_path() -> None:
    fake = (
        FakeGraph()
        .route("GET", "me/drive/root:/Docs/a.txt", {"id": "1", "name": "a.txt"})
        .route(
            "POST",
            "me/drive/items/1/createLink",
            {"webUrl": "https://sh/1", "role": "reader", "type": "view", "scope": "anonymous"},
        )
    )
    ctx = make_ctx(fake)
    payload = json.loads(onedrive_share_impl(ctx, None, "/Docs/a.txt", "view", "organization"))
    assert payload["webUrl"] == "https://sh/1"
    assert fake.last_body == {"type": "view", "scope": "organization"}


def test_share_by_id() -> None:
    fake = FakeGraph().route(
        "POST", "me/drive/items/9/createLink", {"webUrl": "https://sh/9", "role": "editor"}
    )
    ctx = make_ctx(fake)
    payload = json.loads(onedrive_share_impl(ctx, "9", None, "edit", "anonymous"))
    assert payload["webUrl"] == "https://sh/9"
    assert fake.last_body == {"type": "edit", "scope": "anonymous"}


def test_share_requires_target_and_valid_enums() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="Either itemId or path"):
        onedrive_share_impl(ctx, None, None)
    with pytest.raises(ValueError, match="type"):
        onedrive_share_impl(ctx, "9", None, "copy")
    with pytest.raises(ValueError, match="scope"):
        onedrive_share_impl(ctx, "9", None, "view", "public")


def test_create_folder_at_root() -> None:
    fake = FakeGraph().route("POST", "me/drive/root/children", {"id": "f1"})
    ctx = make_ctx(fake)
    result = onedrive_create_folder_impl(ctx, "Reports")
    assert "Reports" in result
    assert fake.last_body == {
        "name": "Reports",
        "folder": {},
        "@microsoft.graph.conflictBehavior": "rename",
    }


def test_create_folder_nested() -> None:
    fake = FakeGraph().route("POST", "me/drive/root:/Docs/children", {"id": "f2"})
    ctx = make_ctx(fake)
    onedrive_create_folder_impl(ctx, "Archive", "/Docs")
    assert ("POST", "me/drive/root:/Docs/children") in fake.calls


def test_create_folder_rejects_empty() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="name"):
        onedrive_create_folder_impl(ctx, "  ")


def test_delete_by_path() -> None:
    fake = (
        FakeGraph()
        .route("GET", "me/drive/root:/Docs/a.txt", {"id": "1", "name": "a.txt"})
        .route("DELETE", "me/drive/items/1", None)
    )
    ctx = make_ctx(fake)
    result = onedrive_delete_impl(ctx, None, "/Docs/a.txt")
    assert "Deleted" in result
    assert ("DELETE", "me/drive/items/1") in fake.calls


def test_delete_by_id() -> None:
    fake = FakeGraph().route("DELETE", "me/drive/items/9", None)
    ctx = make_ctx(fake)
    onedrive_delete_impl(ctx, "9", None)
    assert ("DELETE", "me/drive/items/9") in fake.calls


def test_delete_requires_target() -> None:
    ctx = make_ctx(FakeGraph())
    with pytest.raises(ValueError, match="Either itemId or path"):
        onedrive_delete_impl(ctx, None, None)


def test_chunk_size_is_multiple_of_minimum() -> None:
    assert CHUNK_SIZE % 327680 == 0
    assert CHUNK_SIZE < 60 * 1024 * 1024
