"""Shared application context passed to all tool implementations."""

from __future__ import annotations

from dataclasses import dataclass, field

from microsoft_outlook_mcp.auth.msal_auth import BASE_SCOPES, AuthManager
from microsoft_outlook_mcp.graph.client import GraphClient


@dataclass
class AppContext:
    """Holds the auth manager and a lazily-created Graph client."""

    auth: AuthManager
    graph: GraphClient | None = field(default=None)

    def client(self) -> GraphClient:
        """Return the shared Graph client, building it on first use."""
        if self.graph is None:
            self.graph = GraphClient(lambda: self.auth.ensure_token(BASE_SCOPES))
        return self.graph
