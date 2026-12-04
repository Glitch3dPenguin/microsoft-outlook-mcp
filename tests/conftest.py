"""Shared test fixtures: an in-memory fake Graph client (no network)."""

from __future__ import annotations

from typing import Any

from microsoft_outlook_mcp.context import AppContext


class _FakeResponse:
    """Minimal stand-in for httpx.Response (status_code + json())."""

    def __init__(self, status_code: int, payload: Any = None) -> None:
        self.status_code = status_code
        self._payload = payload

    def json(self) -> Any:
        return self._payload


class FakeGraph:
    """Stands in for the real Graph client in tool tests."""

    def __init__(self) -> None:
        self.routes: dict[tuple[str, str], Any] = {}
        self.calls: list[tuple[str, str]] = []
        self.last_params: dict[str, str] | None = None
        self.last_body: Any = None
        self.last_auth: bool = True
        self.last_post_body: Any = None
        self._seq: dict[str, int] = {}

    def route(self, method: str, path: str, body: Any) -> FakeGraph:
        """Register a response for (METHOD, path); chainable."""
        self.routes[(method.upper(), path)] = body
        return self

    def _find(self, method: str, path: str) -> Any:
        key = (method.upper(), path)
        if key in self.routes:
            return self.routes[key]
        raise AssertionError(f"unexpected Graph call: {method} {path}")

    def get(self, path: str, params: dict[str, str] | None = None) -> Any:
        self.calls.append(("GET", path))
        self.last_params = params
        self.last_body = None
        return self._find("GET", path)

    def post(
        self,
        path: str,
        json_body: dict[str, Any] | list[Any] | None = None,
        params: dict[str, str] | None = None,
        headers: dict[str, str] | None = None,
    ) -> Any:
        self.calls.append(("POST", path))
        self.last_params = params
        self.last_body = json_body
        self.last_post_body = json_body
        return self._find("POST", path)

    def patch(
        self,
        path: str,
        json_body: dict[str, Any] | None = None,
        params: dict[str, str] | None = None,
    ) -> Any:
        self.calls.append(("PATCH", path))
        self.last_params = params
        self.last_body = json_body
        return self._find("PATCH", path)

    def delete(self, path: str) -> Any:
        self.calls.append(("DELETE", path))
        self.last_params = None
        self.last_body = None
        return self._find("DELETE", path)

    def put(
        self,
        path: str,
        content: bytes,
        headers: dict[str, str] | None = None,
    ) -> Any:
        self.calls.append(("PUT", path))
        self.last_params = headers
        self.last_body = content
        return self._find("PUT", path)

    def put_raw(
        self,
        path: str,
        content: bytes,
        headers: dict[str, str] | None = None,
        auth: bool = True,
    ) -> _FakeResponse:
        self.calls.append(("PUT_RAW", path))
        self.last_params = headers
        self.last_body = content
        self.last_auth = auth
        key = ("PUT_RAW", path)
        if key not in self.routes:
            raise AssertionError(f"unexpected Graph call: PUT_RAW {path}")
        value = self.routes[key]
        if isinstance(value, list):
            idx = min(self._seq.get(path, 0), len(value) - 1)
            self._seq[path] = self._seq.get(path, 0) + 1
            return value[idx]
        return value

    def fetch_all(self, path: str, params: dict[str, str] | None = None) -> list[Any]:
        self.calls.append(("GET", path))
        self.last_params = params
        self.last_body = None
        return list(self._find("GET", path))


class _NoAuth:
    """Minimal auth stand-in for tool tests (the fake graph needs no token)."""

    def ensure_token(self, scopes: list[str]) -> str:
        return "tok"

    def status(self) -> Any:
        raise NotImplementedError

    def force_logout(self) -> None:
        return None


def make_ctx(graph: FakeGraph) -> AppContext:
    """Build an AppContext wired to the fake graph (no credentials)."""
    return AppContext(auth=_NoAuth(), graph=graph)

