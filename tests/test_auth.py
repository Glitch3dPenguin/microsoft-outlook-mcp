"""Tests for the MSAL auth manager (no live credentials)."""

import os
import stat
from dataclasses import replace
from pathlib import Path
from typing import Any

import pytest

from microsoft_outlook_mcp.auth.msal_auth import (
    BASE_SCOPES,
    FULL_SCOPES,
    SCOPES,
    AuthError,
    AuthManager,
    _log,
    ensure_private_dir,
    verify_private,
    write_private,
)
from microsoft_outlook_mcp.config import Config

CLIENT_ID = "11111111-2222-3333-4444-555555555555"


def make_config(tmp_path: Path, mode: str = "personal") -> Config:
    return Config(
        mode=mode,
        client_id=CLIENT_ID,
        tenant="common",
        cache_dir=tmp_path,
        auth_flow="device",
        loopback_port=8400,
    )


class FakeApp:
    """Stands in for msal.PublicClientApplication in tests."""

    def __init__(self, accounts: list[dict[str, Any]] | None = None) -> None:
        self.accounts = accounts or []
        self.silent_result: dict[str, Any] | None = None
        self.device_flow: dict[str, Any] = {
            "device_code": "dc",
            "user_code": "UCODE",
            "verification_uri": "https://microsoft.com/devicelogin",
            "message": (
                "To sign in, use a web browser to open "
                "https://microsoft.com/devicelogin and enter the code UCODE."
            ),
            "expires_in": 900,
            "interval": 1,
        }
        self.device_result: dict[str, Any] = {
            "token_type": "Bearer",
            "access_token": "tok-device",
            "scope": " ".join(SCOPES),
            "expires_in": 3600,
        }
        self.loopback_error: str | None = None
        self.calls: list[str] = []
        self.device_scopes: list[str] = []

    def get_accounts(self) -> list[dict[str, Any]]:
        return self.accounts

    def acquire_token_silent(
        self, scopes: list[str], account: dict[str, Any]
    ) -> dict[str, Any] | None:
        self.calls.append("silent")
        if self.silent_result is None:
            return None
        held = set(str(self.silent_result.get("scope", "")).split())
        return self.silent_result if set(scopes) <= held else None

    def initiate_device_flow(self, scopes: list[str]) -> dict[str, Any]:
        self.calls.append("device-init")
        self.device_scopes = list(scopes)
        return self.device_flow

    def acquire_token_by_device_flow(self, flow: dict[str, Any]) -> dict[str, Any]:
        self.calls.append("device-acquire")
        if "access_token" in self.device_result and not self.accounts:
            self.accounts.append({"username": "user@example.com"})
        return self.device_result

    def initiate_auth_code_flow(
        self, scopes: list[str], redirect_uri: str | None = None
    ) -> dict[str, Any]:
        self.calls.append("loopback-init")
        if self.loopback_error:
            return {"error": "invalid_request", "error_description": self.loopback_error}
        return {"auth_uri": "https://login.example/auth", "scope": " ".join(scopes)}

    def acquire_token_by_auth_code_flow(self, flow: dict[str, Any]) -> dict[str, Any]:
        self.calls.append("loopback-acquire")
        return self.device_result


def test_log_goes_to_stderr_only(capfd: pytest.CaptureFixture[str]) -> None:
    _log("diagnostic")
    captured = capfd.readouterr()
    assert "diagnostic" in captured.err
    assert captured.out == ""


def test_write_private_sets_0600(tmp_path: Path) -> None:
    target = tmp_path / "nested" / "cache.json"
    write_private(target, '{"a": 1}')
    assert target.read_text(encoding="utf-8") == '{"a": 1}'
    assert stat.S_IMODE(target.stat().st_mode) == 0o600


def test_status_without_accounts(tmp_path: Path) -> None:
    manager = AuthManager(make_config(tmp_path), app=FakeApp())
    status = manager.status()
    assert status.authenticated is False
    assert status.account is None


def test_status_with_silent_token(tmp_path: Path) -> None:
    fake = FakeApp(accounts=[{"username": "user@example.com"}])
    fake.silent_result = {
        "access_token": "tok",
        "scope": " ".join(BASE_SCOPES),
        "expires_in": 3600,
    }
    manager = AuthManager(make_config(tmp_path), app=fake)
    status = manager.status()
    assert status.authenticated is True
    assert status.account == "user@example.com"
    assert "Mail.ReadWrite" in status.scopes
    assert status.expires_in == 3600
    assert status.elevated is False


def test_ensure_token_runs_device_flow(tmp_path: Path, capfd: pytest.CaptureFixture[str]) -> None:
    fake = FakeApp()
    manager = AuthManager(make_config(tmp_path), app=fake)
    token = manager.ensure_token(SCOPES)
    assert token == "tok-device"
    assert "device-init" in fake.calls
    assert "device-acquire" in fake.calls
    err = capfd.readouterr().err
    assert "UCODE" in err


def test_ensure_token_prefers_silent(tmp_path: Path) -> None:
    fake = FakeApp(accounts=[{"username": "u@example.com"}])
    fake.silent_result = {
        "access_token": "tok-silent",
        "scope": " ".join(FULL_SCOPES),
        "expires_in": 100,
    }
    manager = AuthManager(make_config(tmp_path), app=fake)
    assert manager.ensure_token(SCOPES) == "tok-silent"
    assert "device-init" not in fake.calls


def test_device_flow_start_error_raises(tmp_path: Path) -> None:
    fake = FakeApp()
    fake.device_flow = {"error": "interaction_required", "error_description": "no device"}
    manager = AuthManager(make_config(tmp_path), app=fake)
    with pytest.raises(AuthError, match="device code flow"):
        manager.ensure_token(SCOPES)


def test_device_acquire_failure_raises(tmp_path: Path) -> None:
    fake = FakeApp()
    fake.device_result = {"error": "AccessDenied", "error_description": "user declined"}
    manager = AuthManager(make_config(tmp_path), app=fake)
    with pytest.raises(AuthError, match="user declined"):
        manager.ensure_token(SCOPES)


def test_loopback_flow(tmp_path: Path) -> None:
    fake = FakeApp()
    config = replace(make_config(tmp_path), auth_flow="loopback")
    manager = AuthManager(config, app=fake)
    assert manager.ensure_token(SCOPES) == "tok-device"
    assert "loopback-init" in fake.calls
    assert "loopback-acquire" in fake.calls


def test_loopback_start_error_raises(tmp_path: Path) -> None:
    fake = FakeApp()
    fake.loopback_error = "port in use"
    config = replace(make_config(tmp_path), auth_flow="loopback")
    manager = AuthManager(config, app=fake)
    with pytest.raises(AuthError, match="port in use"):
        manager.ensure_token(SCOPES)


def test_save_cache_writes_0600_file(tmp_path: Path) -> None:
    manager = AuthManager(make_config(tmp_path), app=FakeApp())
    manager._cache.deserialize('{"AccessToken": {"entry": "value"}}')
    manager._save_cache()
    assert manager.cache_path.exists()
    assert stat.S_IMODE(manager.cache_path.stat().st_mode) == 0o600
    assert "value" in manager.cache_path.read_text(encoding="utf-8")


def test_force_logout_removes_cache(tmp_path: Path) -> None:
    manager = AuthManager(make_config(tmp_path), app=FakeApp())
    manager._cache.deserialize('{"AccessToken": {"entry": "value"}}')
    manager._save_cache()
    assert manager.cache_path.exists()
    manager.force_logout()
    assert not manager.cache_path.exists()


def test_cache_roundtrip_across_managers(tmp_path: Path) -> None:
    first = AuthManager(make_config(tmp_path), app=FakeApp())
    first._cache.deserialize('{"RefreshToken": {"entry": "value"}}')
    first._save_cache()
    second = AuthManager(make_config(tmp_path), app=FakeApp())
    assert "RefreshToken" in second._cache.serialize()



def test_write_private_tightens_parent_dir_to_0700(tmp_path: Path) -> None:
    target = tmp_path / "cache" / "token.json"
    write_private(target, "{}")
    assert stat.S_IMODE(target.stat().st_mode) == 0o600
    assert stat.S_IMODE(target.parent.stat().st_mode) == 0o700


def test_verify_private_accepts_owner_only(tmp_path: Path) -> None:
    target = tmp_path / "ok.json"
    write_private(target, "x")
    verify_private(target)  # must not raise


def test_verify_private_rejects_world_readable(tmp_path: Path) -> None:
    target = tmp_path / "loose.json"
    target.write_text("x", encoding="utf-8")
    os.chmod(target, 0o644)
    with pytest.raises(PermissionError, match="too permissive"):
        verify_private(target)


def test_ensure_private_dir_creates_0700(tmp_path: Path) -> None:
    directory = tmp_path / "a" / "b"
    ensure_private_dir(directory)
    assert directory.exists()
    assert stat.S_IMODE(directory.stat().st_mode) == 0o700


def test_load_cache_retightens_existing_loose_file(tmp_path: Path) -> None:
    cache_file = tmp_path / f"{Config.PERSONAL}-{CLIENT_ID}.cache.json"
    cache_file.write_text('{"AccessToken": {"entry": 1}}', encoding="utf-8")
    os.chmod(cache_file, 0o644)
    AuthManager(make_config(tmp_path), app=FakeApp())
    assert stat.S_IMODE(cache_file.stat().st_mode) == 0o600


def test_status_reports_elevated_when_full_scopes_held(tmp_path: Path) -> None:
    fake = FakeApp(accounts=[{"username": "u@example.com"}])
    fake.silent_result = {
        "access_token": "tok",
        "scope": " ".join(FULL_SCOPES),
        "expires_in": 3600,
    }
    manager = AuthManager(make_config(tmp_path), app=fake)
    status = manager.status()
    assert status.authenticated is True
    assert status.elevated is True


def test_start_elevated_flow_returns_device_code_message(
    tmp_path: Path, capfd: pytest.CaptureFixture[str]
) -> None:
    fake = FakeApp()
    manager = AuthManager(make_config(tmp_path), app=fake)
    message = manager.start_elevated_flow()
    assert "UCODE" in message
    assert fake.device_scopes == FULL_SCOPES
    assert "device-init" in fake.calls
    assert "device-acquire" not in fake.calls
    assert manager._elevated_flow is not None


def test_complete_elevated_flow_waits_and_clears(tmp_path: Path) -> None:
    fake = FakeApp()
    manager = AuthManager(make_config(tmp_path), app=fake)
    manager.start_elevated_flow()
    token = manager.complete_elevated_flow()
    assert token == "tok-device"
    assert "device-acquire" in fake.calls
    assert manager._elevated_flow is None


def test_complete_elevated_flow_without_start_raises(tmp_path: Path) -> None:
    manager = AuthManager(make_config(tmp_path), app=FakeApp())
    with pytest.raises(AuthError, match="No elevated flow"):
        manager.complete_elevated_flow()


def test_start_elevated_flow_silent_shortcut(tmp_path: Path) -> None:
    fake = FakeApp(accounts=[{"username": "u@example.com"}])
    fake.silent_result = {
        "access_token": "tok-full",
        "scope": " ".join(FULL_SCOPES),
        "expires_in": 100,
    }
    manager = AuthManager(make_config(tmp_path), app=fake)
    message = manager.start_elevated_flow()
    assert "already active" in message
    assert "device-init" not in fake.calls


def test_ensure_token_base_flow_passes_base_scopes(tmp_path: Path) -> None:
    fake = FakeApp()
    manager = AuthManager(make_config(tmp_path), app=fake)
    manager.ensure_token(BASE_SCOPES)
    assert fake.device_scopes == BASE_SCOPES

