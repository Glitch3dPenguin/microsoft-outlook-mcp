"""Tests for the Graph HTTP client (stubbed transport, no network)."""

from __future__ import annotations

import json
from typing import Any

import httpx
import pytest

from microsoft_outlook_mcp.graph.client import GraphClient, GraphError


def make_client(handler: Any) -> GraphClient:
    transport = httpx.MockTransport(handler)
    return GraphClient(lambda: "tok", client=httpx.Client(transport=transport))


def test_get_decodes_json_and_sends_bearer() -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        assert request.url.path == "/v1.0/me"
        assert request.headers["Authorization"] == "Bearer tok"
        return httpx.Response(200, json={"displayName": "Max"})

    assert make_client(handler).get("me") == {"displayName": "Max"}


def test_get_accepts_leading_slash() -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(200, json={"ok": True})

    assert make_client(handler).get("/me") == {"ok": True}


def test_get_content_returns_bytes() -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        headers = {"Content-Type": "application/octet-stream"}
        return httpx.Response(200, content=b"\x00\x01binary", headers=headers)

    assert make_client(handler).get("me/drive/items/1/content") == b"\x00\x01binary"


def test_error_exposes_code_and_message() -> None:
    body = {
        "error": {
            "code": "itemNotFound",
            "message": "The requested resource was not found.",
        }
    }

    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(404, json=body)

    with pytest.raises(GraphError) as excinfo:
        make_client(handler).get("me/messages/nope")
    assert excinfo.value.status_code == 404
    assert excinfo.value.code == "itemNotFound"
    assert "was not found" in excinfo.value.message


def test_error_without_json_body() -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(502, text="bad gateway")

    with pytest.raises(GraphError) as excinfo:
        make_client(handler).get("me")
    assert excinfo.value.status_code == 502


def test_post_sends_json_body() -> None:
    captured: dict[str, Any] = {}

    def handler(request: httpx.Request) -> httpx.Response:
        captured["body"] = json.loads(request.content)
        captured["content_type"] = request.headers.get("Content-Type")
        return httpx.Response(201, json={"id": "new"})

    result = make_client(handler).post("me/messages", json_body={"subject": "hi"})
    assert result == {"id": "new"}
    assert captured["body"] == {"subject": "hi"}
    assert captured["content_type"] == "application/json"


def test_put_sends_bytes_and_headers() -> None:
    captured: dict[str, Any] = {}

    def handler(request: httpx.Request) -> httpx.Response:
        captured["content"] = request.content
        captured["conflict"] = request.headers.get("@microsoft.graph.conflictBehavior")
        return httpx.Response(201, json={"id": "item1"})

    conflict = {"@microsoft.graph.conflictBehavior": "rename"}
    result = make_client(handler).put("me/drive/root:/a.txt:/content", b"hello", headers=conflict)
    assert result == {"id": "item1"}
    assert captured["content"] == b"hello"
    assert captured["conflict"] == "rename"


def test_fetch_all_follows_next_link() -> None:
    state = {"count": 0}

    def handler(request: httpx.Request) -> httpx.Response:
        state["count"] += 1
        if state["count"] == 1:
            return httpx.Response(
                200,
                json={
                    "value": [{"id": "a"}, {"id": "b"}],
                    "@odata.nextLink": "https://graph.microsoft.com/v1.0/me/messages?$skip=2",
                },
            )
        assert request.url.path == "/v1.0/me/messages"
        assert request.headers["Authorization"] == "Bearer tok"
        return httpx.Response(200, json={"value": [{"id": "c"}]})

    items = make_client(handler).fetch_all("me/messages")
    assert [item["id"] for item in items] == ["a", "b", "c"]


def test_fetch_all_single_page() -> None:
    def handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(200, json={"value": [{"id": "only"}]})

    assert make_client(handler).fetch_all("me/mailFolders") == [{"id": "only"}]
