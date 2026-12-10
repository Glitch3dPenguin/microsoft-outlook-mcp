"""MSAL public-client authentication: device code primary, loopback optional.

All diagnostics go to stderr only; the MCP wire is stdout.
"""

from __future__ import annotations

import os
import stat
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import msal

from microsoft_outlook_mcp.config import Config

BASE_SCOPES = [
    "Mail.ReadWrite",
    "Calendars.ReadWrite",
    "Files.ReadWrite",
]

ELEVATED_SCOPES = [
    "Sites.Read.All",
    "Sites.Manage.All",
]

FULL_SCOPES = BASE_SCOPES + ELEVATED_SCOPES

# Back-compat alias: the full scope set the server can hold.
SCOPES = FULL_SCOPES


class AuthError(Exception):
    """Raised when an authentication flow fails."""


@dataclass(frozen=True)
class AuthStatus:
    """Snapshot of the current authentication state."""

    authenticated: bool
    account: str | None
    scopes: list[str] = field(default_factory=list)
    expires_in: int | None = None
    elevated: bool = False


def _log(message: str) -> None:
    """Write one diagnostic line to stderr (the MCP wire is stdout)."""
    print(message, file=sys.stderr, flush=True)


def ensure_private_dir(directory: Path) -> None:
    """Create directory (and parents) and tighten it to 0700."""
    directory.mkdir(parents=True, exist_ok=True)
    os.chmod(directory, 0o700)


def write_private(path: Path, data: str) -> None:
    """Write data to path with 0600 permissions, in a 0700 directory."""
    ensure_private_dir(path.parent)
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8") as handle:
        handle.write(data)
    os.chmod(path, 0o600)
    verify_private(path)


def verify_private(path: Path) -> None:
    """Raise if path is readable/writable by anyone other than the owner."""
    if not path.exists():
        return
    mode = stat.S_IMODE(path.stat().st_mode)
    if mode & 0o077:
        raise PermissionError(f"Token cache {path} is too permissive (mode {oct(mode)})")


class AuthManager:
    """Owns the MSAL public client application and the on-disk token cache."""

    def __init__(self, config: Config, app: Any | None = None) -> None:
        self._config = config
        self._cache = msal.SerializableTokenCache()
        self._cache_path = config.cache_dir / f"{config.mode}-{config.client_id}.cache.json"
        self._app = app if app is not None else self._build_app()
        self._elevated_flow: dict[str, Any] | None = None
        self._load_cache()

    def _build_app(self) -> Any:
        return msal.PublicClientApplication(
            self._config.client_id,
            authority=self._config.authority,
            token_cache=self._cache,
        )

    def _tighten_cache_permissions(self) -> None:
        """Re-tighten an existing cache file and its directory to owner-only."""
        if self._cache_path.parent.exists():
            os.chmod(self._cache_path.parent, 0o700)
        if self._cache_path.exists():
            os.chmod(self._cache_path, 0o600)

    def _load_cache(self) -> None:
        self._tighten_cache_permissions()
        if not self._cache_path.exists():
            return
        try:
            raw = self._cache_path.read_text(encoding="utf-8")
        except OSError as exc:
            _log(f"Token cache unreadable at {self._cache_path}: {exc}")
            return
        try:
            self._cache.deserialize(raw)
            _log(f"Loaded token cache from {self._cache_path}")
        except ValueError as exc:
            _log(f"Token cache corrupt at {self._cache_path}: {exc}; starting fresh")

    def _save_cache(self) -> None:
        state = self._cache.serialize()
        if state and state != "{}":
            write_private(self._cache_path, state)

    @property
    def cache_path(self) -> Path:
        """Path of the on-disk token cache file."""
        return self._cache_path

    def force_logout(self) -> None:
        """Delete the cache and rebuild the app so the next flow re-signs-in."""
        if self._cache_path.exists():
            self._cache_path.unlink()
            _log(f"Removed token cache {self._cache_path}")
        self._cache = msal.SerializableTokenCache()
        self._app = self._build_app()
        self._elevated_flow = None

    def ensure_token(self, scopes: list[str]) -> str:
        """Return a valid access token, running the interactive flow if needed."""
        account = self._pick_account()
        if account is not None:
            result = self._app.acquire_token_silent(scopes, account=account)
            if self._has_token(result):
                self._save_cache()
                return self._token(result)
            _log("Silent token acquisition failed; starting interactive flow.")
        token = self._run_flow(scopes)
        self._save_cache()
        return token

    def start_elevated_flow(self) -> str:
        """Start the elevated (SharePoint) device code flow.

        Returns the user-facing sign-in message (device code + URL) without
        blocking, so it can be relayed out-of-band. If the cached account
        already holds a FULL-scoped token, no flow is started.
        """
        account = self._pick_account()
        if account is not None and self._has_token(
            self._app.acquire_token_silent(FULL_SCOPES, account=account)
        ):
            self._save_cache()
            return (
                "Elevated SharePoint scopes are already active for the cached "
                "account; no device code needed."
            )
        # ponytail: elevated connect is device-flow only (headless sidecars);
        # a local loopback dev who needs it can run OUTLOOK_MCP_AUTH_FLOW=device.
        if self._config.auth_flow != Config.DEVICE:
            raise AuthError(
                "The elevated connect uses the device code flow only; set "
                "OUTLOOK_MCP_AUTH_FLOW=device (headless sidecars)."
            )
        flow = self._app.initiate_device_flow(scopes=FULL_SCOPES)
        error = self._flow_error(flow, "Could not start elevated device code flow")
        if error is not None:
            raise error
        self._elevated_flow = flow
        message = str(flow.get("message", "Complete the device code sign-in."))
        _log(message)
        return message

    def complete_elevated_flow(self) -> str:
        """Wait for the elevated flow from start_elevated_flow to finish.

        Resumable across calls: the in-flight flow state stays on this
        manager, so a timed-out waiter can simply call again.
        """
        flow = self._elevated_flow
        if flow is None:
            raise AuthError(
                "No elevated flow in progress; call start first (or the "
                "elevated scopes are already active)."
            )
        result = self._app.acquire_token_by_device_flow(flow)
        self._elevated_flow = None
        token = self._token(result)
        self._save_cache()
        return token

    def status(self) -> AuthStatus:
        """Report whether a cached silent token is currently valid.

        The base check uses BASE_SCOPES (the general Work-or-School set the
        card connection always holds); ``elevated`` reports whether the token
        also carries the SharePoint scopes (ELEVATED_SCOPES).
        """
        accounts = self._app.get_accounts()
        if not accounts:
            return AuthStatus(authenticated=False, account=None)
        account = accounts[0]
        username = str(account.get("username") or "") or None
        result = self._app.acquire_token_silent(BASE_SCOPES, account=account)
        if not self._has_token(result):
            return AuthStatus(authenticated=False, account=username)
        raw_scope = result.get("scope", "")
        elevated = self._has_token(
            self._app.acquire_token_silent(FULL_SCOPES, account=account)
        )
        return AuthStatus(
            authenticated=True,
            account=username,
            scopes=str(raw_scope).split(),
            expires_in=int(result.get("expires_in") or 0) or None,
            elevated=elevated,
        )

    def _pick_account(self) -> dict[str, Any] | None:
        accounts = self._app.get_accounts()
        return accounts[0] if accounts else None

    def _run_flow(self, scopes: list[str]) -> str:
        if self._config.auth_flow == Config.LOOPBACK:
            return self._run_loopback(scopes)
        return self._run_device_code(scopes)

    def _run_device_code(self, scopes: list[str]) -> str:
        flow = self._app.initiate_device_flow(scopes=scopes)
        error = self._flow_error(flow, "Could not start device code flow")
        if error is not None:
            raise error
        _log(str(flow.get("message", "Complete the device code sign-in.")))
        result = self._app.acquire_token_by_device_flow(flow)
        return self._token(result)

    def _run_loopback(self, scopes: list[str]) -> str:
        redirect_uri = f"http://localhost:{self._config.loopback_port}"
        flow = self._app.initiate_auth_code_flow(scopes=scopes, redirect_uri=redirect_uri)
        error = self._flow_error(flow, "Could not start loopback flow")
        if error is not None:
            raise error
        _log(f"Open this URL in a browser to sign in: {flow.get('auth_uri')}")
        result = self._app.acquire_token_by_auth_code_flow(flow)
        return self._token(result)

    @staticmethod
    def _flow_error(flow: Any, prefix: str) -> AuthError | None:
        if not isinstance(flow, dict) or not flow.get("error"):
            return None
        detail = flow.get("error_description", flow.get("error", "unknown error"))
        return AuthError(f"{prefix}: {detail}")

    @staticmethod
    def _has_token(result: Any) -> bool:
        return isinstance(result, dict) and bool(result.get("access_token"))

    @staticmethod
    def _token(result: Any) -> str:
        if isinstance(result, dict):
            token = result.get("access_token")
            if isinstance(token, str):
                return token
            detail = result.get("error_description", result.get("error", "unknown error"))
        else:
            detail = "no token result"
        _log(f"Authentication failed: {detail}")
        raise AuthError(f"Authentication failed: {detail}")
