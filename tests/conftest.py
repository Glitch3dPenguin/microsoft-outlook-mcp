"""Shared test fixtures: an in-memory fake Graph client (no network)."""

from __future__ import annotations

from typing import Any


class FakeGraph:
    """Stands in for the real Graph client in tool tests."""

    def __init__(self) -> None:
        self.routes: dict[tuple[str, str], Any] = {}
        self.calls: list[tuple[str, str]] = []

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
        return self._find("GET", path)

    def post(
        self,
        path: str,
        json_body: dict[str, Any] | list[Any] | None = None,
        params: dict[str, str] | None = None,
        headers: dict[str, str] | None = None,
    ) -> Any:
        self.calls.append(("POST", path))
        return self._find("POST", path)

    def patch(
        self,
        path: str,
        json_body: dict[str, Any] | None = None,
        params: dict[str, str] | None = None,
    ) -> Any:
        self.calls.append(("PATCH", path))
        return self._find("PATCH", path)

    def delete(self, path: str) -> Any:
        self.calls.append(("DELETE", path))
        return self._find("DELETE", path)

    def put(
        self,
        path: str,
        content: bytes,
        headers: dict[str, str] | None = None,
    ) -> Any:
        self.calls.append(("PUT", path))
        return self._find("PUT", path)

    def fetch_all(self, path: str, params: dict[str, str] | None = None) -> list[Any]:
        self.calls.append(("GET", path))
        return list(self._find("GET", path))
