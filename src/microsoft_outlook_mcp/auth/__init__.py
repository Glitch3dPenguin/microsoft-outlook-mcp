"""MSAL authentication for personal and business accounts."""

from microsoft_outlook_mcp.auth.msal_auth import (
    BASE_SCOPES,
    ELEVATED_SCOPES,
    FULL_SCOPES,
    SCOPES,
    AuthError,
    AuthManager,
    AuthStatus,
)

__all__ = [
    "BASE_SCOPES",
    "ELEVATED_SCOPES",
    "FULL_SCOPES",
    "SCOPES",
    "AuthError",
    "AuthManager",
    "AuthStatus",
]
