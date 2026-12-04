"""Thin typed HTTP client for Microsoft Graph v1.0.

Paths are relative to ``https://graph.microsoft.com/v1.0/``; a leading slash
is accepted and stripped. Non-2xx responses raise :class:`GraphError` with the
status code, Graph error code, and Graph's own message so callers can surface
them instead of faking success.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

import httpx


class GraphError(Exception):
    """A non-2xx response from Microsoft Graph."""

    def __init__(self, status_code: int, code: str, message: str, body: str = "") -> None:
        self.status_code = status_code
        self.code = code
        self.message = message
        self.body = body
        super().__init__(f"Graph request failed ({status_code} {code}): {message}")


class GraphClient:
    """HTTP client for Microsoft Graph v1.0 with a pluggable token provider."""

    def __init__(
        self,
        token_provider: Callable[[], str],
        base_url: str = "https://graph.microsoft.com/v1.0/",
        client: httpx.Client | None = None,
    ) -> None:
        self._token_provider = token_provider
        self._base_url = base_url
        self._owns_client = client is None
        self._client = client if client is not None else httpx.Client(timeout=60.0)

    def close(self) -> None:
        """Close the underlying HTTP client if this instance owns it."""
        if self._owns_client:
            self._client.close()

    def _request(
        self,
        method: str,
        path_or_url: str,
        params: dict[str, str] | None = None,
        json_body: dict[str, Any] | list[Any] | None = None,
        headers: dict[str, str] | None = None,
        content: bytes | None = None,
        auth: bool = True,
    ) -> httpx.Response:
        if path_or_url.startswith("http"):
            url = path_or_url
        else:
            url = self._base_url + path_or_url.lstrip("/")
        request_headers: dict[str, str] = dict(headers or {})
        if auth:
            request_headers["Authorization"] = f"Bearer {self._token_provider()}"
        if json_body is not None and "Content-Type" not in request_headers:
            request_headers["Content-Type"] = "application/json"
        response = self._client.request(
            method,
            url,
            params=params,
            json=json_body,
            content=content,
            headers=request_headers,
        )
        if response.status_code >= 400:
            raise self._error(response)
        return response

    @staticmethod
    def _error(response: httpx.Response) -> GraphError:
        try:
            payload: Any = response.json()
        except ValueError:
            payload = None
        if isinstance(payload, dict) and isinstance(payload.get("error"), dict):
            error = payload["error"]
            code = str(error.get("code", "unknown"))
            message = str(error.get("message", "") or response.reason_phrase or "request failed")
        else:
            code = "unknown"
            message = response.reason_phrase or f"HTTP {response.status_code}"
        return GraphError(response.status_code, code, message, response.text)

    @staticmethod
    def _decode(response: httpx.Response) -> Any:
        """Decode a 2xx response as JSON when possible, else raw bytes."""
        content_type = response.headers.get("Content-Type", "")
        if response.content and "application/json" in content_type:
            return response.json()
        return response.content

    def get(self, path: str, params: dict[str, str] | None = None) -> Any:
        """GET a path; JSON payloads decode to objects, content endpoints to bytes."""
        response = self._request("GET", path, params=params)
        return self._decode(response)

    def post(
        self,
        path: str,
        json_body: dict[str, Any] | list[Any] | None = None,
        params: dict[str, str] | None = None,
        headers: dict[str, str] | None = None,
    ) -> Any:
        """POST a JSON body (or none) to a path."""
        response = self._request("POST", path, params=params, json_body=json_body, headers=headers)
        return self._decode(response)

    def patch(
        self,
        path: str,
        json_body: dict[str, Any] | None = None,
        params: dict[str, str] | None = None,
    ) -> Any:
        """PATCH a JSON body to a path."""
        response = self._request("PATCH", path, params=params, json_body=json_body)
        return self._decode(response)

    def delete(self, path: str) -> httpx.Response:
        """DELETE a path; returns the raw response (usually empty on success)."""
        return self._request("DELETE", path)

    def put(self, path: str, content: bytes, headers: dict[str, str] | None = None) -> Any:
        """PUT raw bytes (drive content upload); decodes the response."""
        response = self._request("PUT", path, headers=headers, content=content)
        return self._decode(response)

    def put_raw(
        self,
        path: str,
        content: bytes,
        headers: dict[str, str] | None = None,
        auth: bool = True,
    ) -> httpx.Response:
        """PUT raw bytes and return the raw response (upload session chunks)."""
        return self._request("PUT", path, headers=headers, content=content, auth=auth)

    def fetch_all(self, path: str, params: dict[str, str] | None = None) -> list[dict[str, Any]]:
        """GET a collection, following ``@odata.nextLink`` until exhausted."""
        items: list[dict[str, Any]] = []
        current: str | None = path
        current_params = params
        while current is not None:
            if current.startswith("http"):
                response = self._request("GET", current)
            else:
                response = self._request("GET", current, params=current_params)
            payload = self._decode(response)
            if not isinstance(payload, dict):
                raise GraphError(500, "unexpected_response", "expected a Graph collection payload")
            value = payload.get("value")
            if isinstance(value, list):
                items.extend(item for item in value if isinstance(item, dict))
            next_link = payload.get("@odata.nextLink")
            if isinstance(next_link, str):
                current = next_link
                current_params = None
            else:
                current = None
        return items
