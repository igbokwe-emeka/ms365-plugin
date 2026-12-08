"""Regression tests for the 2026-12-07 code-review fixes (ACL, retention, JWKS rotation, OTel status)."""

from __future__ import annotations

import base64
import json
import time
import uuid
from datetime import datetime, timedelta, timezone
from typing import Any

import pytest
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding, rsa
from fastapi.testclient import TestClient

from app import db as db_mod
from app import main as main_mod
from app import security as sec_mod
from app import telemetry as tel_mod

client = TestClient(main_mod.app)


def _b64url(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def _as(user: str) -> dict[str, str]:
    return {"X-GeminiAgent-User": user}


@pytest.fixture
def trusted_headers(monkeypatch: pytest.MonkeyPatch) -> None:
    for var in ("GEMINI_AGENT_ENTRA_TENANT_ID", "GEMINI_AGENT_ENTRA_CLIENT_ID", "GEMINI_AGENT_API_TOKENS"):
        monkeypatch.delenv(var, raising=False)
    monkeypatch.setenv("GEMINI_AGENT_TRUST_USER_HEADER", "1")
    monkeypatch.setenv("GEMINI_AGENT_ADMIN_USERS", "boss@firm.com")


def test_collaborator_cannot_clear_shared_session_history(trusted_headers: None) -> None:
    sid = client.post("/api/sessions", json={"title": "Shared"}, headers=_as("owner@firm.com")).json()["id"]
    db_mod.update_session_sharing(sid, "owner@firm.com", "team_acl", ["peer@firm.com"])

    assert client.get(f"/api/sessions/{sid}", headers=_as("peer@firm.com")).status_code == 200
    denied = client.delete(f"/api/sessions/{sid}/messages", headers=_as("peer@firm.com"))
    assert denied.status_code == 403

    assert client.delete(f"/api/sessions/{sid}/messages", headers=_as("owner@firm.com")).status_code == 200
    assert client.delete(f"/api/sessions/{sid}/messages", headers=_as("boss@firm.com")).status_code == 200


def test_admin_audit_stream_is_not_claimable_or_visible_to_users(trusted_headers: None) -> None:
    put = client.put("/api/admin/policy", json=db_mod.get_admin_policy(), headers=_as("boss@firm.com"))
    assert put.status_code == 200

    sid = db_mod.ADMIN_AUDIT_SESSION
    assert client.get(f"/api/sessions/{sid}", headers=_as("mallory@firm.com")).status_code == 403
    assert client.delete(f"/api/sessions/{sid}/messages", headers=_as("mallory@firm.com")).status_code == 403

    user_events = client.get("/api/audit-log?limit=500", headers=_as("mallory@firm.com")).json()
    assert all(ev["event_type"] != "admin_policy_updated" for ev in user_events)
    admin_events = client.get("/api/audit-log?limit=500", headers=_as("boss@firm.com")).json()
    assert any(ev["event_type"] == "admin_policy_updated" and ev["session_id"] == sid for ev in admin_events)


def test_purge_covers_all_content_tables_and_keeps_recent_audit() -> None:
    old = (datetime.now(timezone.utc) - timedelta(days=90)).isoformat(timespec="seconds")
    tag = uuid.uuid4().hex[:8]
    sid = f"purge-{tag}"
    db_mod.ensure_session(sid)
    with db_mod.get_conn() as conn:
        conn.execute(
            "INSERT INTO context_snapshots (session_id, host_app, updated_at) VALUES (?, 'excel', ?)", (sid, old)
        )
        conn.execute(
            "INSERT INTO workbook_contexts (session_id, workbook_id, updated_at) VALUES (?, 'wb', ?)", (sid, old)
        )
        conn.execute(
            "INSERT INTO model_memory (id, workbook_fingerprint, summary, created_at) VALUES (?, 'fp', 's', ?)",
            (f"mm-{tag}", old),
        )
        conn.execute(
            "INSERT INTO audit_log (id, session_id, host_app, event_type, summary, created_at) "
            "VALUES (?, ?, 'excel', 'x', 'old-but-within-audit-retention', ?)",
            (f"aud-{tag}", sid, old),
        )

    stats = db_mod.purge_expired_records(retention_days=30, audit_retention_days=365)
    assert stats["context_snapshots_deleted"] >= 1
    assert stats["workbook_contexts_deleted"] >= 1
    assert stats["model_memory_deleted"] >= 1
    with db_mod.get_conn() as conn:
        assert conn.execute("SELECT 1 FROM context_snapshots WHERE session_id = ?", (sid,)).fetchone() is None
        assert conn.execute("SELECT 1 FROM workbook_contexts WHERE session_id = ?", (sid,)).fetchone() is None
        assert conn.execute("SELECT 1 FROM model_memory WHERE id = ?", (f"mm-{tag}",)).fetchone() is None
        # 90-day-old audit evidence survives a 30-day content purge.
        assert conn.execute("SELECT 1 FROM audit_log WHERE id = ?", (f"aud-{tag}",)).fetchone() is not None


def test_clear_unknown_session_does_not_create_it(trusted_headers: None) -> None:
    sid = f"ghost-{uuid.uuid4().hex[:8]}"
    assert client.delete(f"/api/sessions/{sid}/messages", headers=_as("owner@firm.com")).status_code == 404
    assert db_mod.get_session_meta(sid) is None


def test_startup_schedules_retention_purge() -> None:
    with TestClient(main_mod.app):
        task = main_mod._retention_task
        assert task is not None and not task.done()


def _rsa_jwk(kid: str) -> tuple[Any, dict[str, Any]]:
    priv = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    nums = priv.public_key().public_numbers()
    n = nums.n.to_bytes((nums.n.bit_length() + 7) // 8, "big")
    e = nums.e.to_bytes((nums.e.bit_length() + 7) // 8, "big")
    return priv, {"kid": kid, "kty": "RSA", "n": _b64url(n), "e": _b64url(e)}


def _jwt(priv: Any, kid: str) -> str:
    header = _b64url(json.dumps({"alg": "RS256", "kid": kid}).encode())
    claims = _b64url(
        json.dumps(
            {
                "aud": "client-456",
                "iss": "https://login.microsoftonline.com/tenant-rot/v2.0",
                "exp": time.time() + 600,
                "preferred_username": "alice@contoso.com",
            }
        ).encode()
    )
    sig = priv.sign(f"{header}.{claims}".encode(), padding.PKCS1v15(), hashes.SHA256())
    return f"{header}.{claims}.{_b64url(sig)}"


def test_unknown_kid_triggers_one_rate_limited_jwks_refetch(monkeypatch: pytest.MonkeyPatch) -> None:
    _, old_jwk = _rsa_jwk("old")
    new_priv, new_jwk = _rsa_jwk("new")
    served = [{"keys": [old_jwk]}, {"keys": [old_jwk, new_jwk]}]
    calls: list[str] = []

    class _Resp:
        def __init__(self, data: dict[str, Any]) -> None:
            self._data = data

        def raise_for_status(self) -> None:
            return None

        def json(self) -> dict[str, Any]:
            return self._data

    import httpx

    def fake_get(url: str, timeout: float) -> _Resp:
        calls.append(url)
        return _Resp(served[min(len(calls), len(served)) - 1])

    monkeypatch.setattr(httpx, "get", fake_get)
    monkeypatch.setattr(sec_mod, "_JWKS_CACHE", {})
    monkeypatch.setattr(sec_mod, "_JWKS_FORCED_REFRESH_MIN_SECONDS", 0)

    sec_mod._fetch_jwks("tenant-rot")  # warm cache with the pre-rotation key set
    principal = sec_mod._verify_entra_jwt(_jwt(new_priv, "new"), "tenant-rot", "client-456")
    assert principal.user_id == "alice@contoso.com"
    assert len(calls) == 2

    # A bogus kid inside the rate-limit window must not refetch.
    monkeypatch.setattr(sec_mod, "_JWKS_FORCED_REFRESH_MIN_SECONDS", 3600)
    with pytest.raises(Exception):
        sec_mod._verify_entra_jwt(_jwt(new_priv, "bogus"), "tenant-rot", "client-456")
    assert len(calls) == 2


def test_otel_enabled_reflects_successful_init_not_env(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OTEL_EXPORTER_OTLP_ENDPOINT", "http://127.0.0.1:4318")
    monkeypatch.setattr(tel_mod, "_OTEL_ENABLED", False)
    monkeypatch.setattr(tel_mod, "_TRACER", None)
    assert tel_mod.otel_enabled() is False
    tel_mod.record_otel_event("noop", {"k": "v"})  # must not raise when disabled


def test_entra_jwt_accepts_list_aud_and_rejects_mismatched_list(monkeypatch: pytest.MonkeyPatch) -> None:
    priv, jwk = _rsa_jwk("k-list")
    monkeypatch.setattr(sec_mod, "_JWKS_CACHE", {"t-list": (time.time(), {"keys": [jwk]})})

    def _sign(aud_val: Any) -> str:
        header = _b64url(json.dumps({"alg": "RS256", "kid": "k-list"}).encode())
        claims = _b64url(
            json.dumps(
                {
                    "aud": aud_val,
                    "iss": "https://login.microsoftonline.com/t-list/v2.0",
                    "exp": time.time() + 600,
                    "preferred_username": "alice@contoso.com",
                }
            ).encode()
        )
        sig = priv.sign(f"{header}.{claims}".encode(), padding.PKCS1v15(), hashes.SHA256())
        return f"{header}.{claims}.{_b64url(sig)}"

    p = sec_mod._verify_entra_jwt(_sign(["other-aud", "api://client-456"]), "t-list", "client-456")
    assert p.user_id == "alice@contoso.com"

    with pytest.raises(Exception):
        sec_mod._verify_entra_jwt(_sign(["wrong-1", "wrong-2"]), "t-list", "client-456")


def test_reserved_session_websocket_does_not_create_db_row() -> None:
    from starlette.websockets import WebSocketDisconnect

    with pytest.raises(WebSocketDisconnect):
        with client.websocket_connect("/ws/session/__admin_audit__"):
            pass
    assert db_mod.get_session_meta("__admin_audit__") is None


def test_put_and_delete_skill_honor_allow_skill_authoring_policy() -> None:
    orig = client.get("/api/admin/policy").json()
    try:
        # Create custom skill while allowed
        r = client.post(
            "/api/skills",
            json={
                "name": "temp-review-skill",
                "title": "Temp",
                "category": "Test",
                "apps": ["excel"],
                "description": "d",
                "instructions": "i",
            },
        )
        assert r.status_code == 200
        # Disable skill authoring and verify both PUT and DELETE are blocked
        client.put("/api/admin/policy", json={**orig, "allow_skill_authoring": False})
        assert (
            client.put(
                "/api/skills/temp-review-skill",
                json={
                    "name": "temp-review-skill",
                    "title": "Updated",
                    "category": "Test",
                    "apps": ["excel"],
                    "description": "d",
                    "instructions": "i2",
                },
            ).status_code
            == 403
        )
        assert client.delete("/api/skills/temp-review-skill").status_code == 403
    finally:
        client.put("/api/admin/policy", json=orig)
        client.delete("/api/skills/temp-review-skill")


@pytest.mark.anyio
async def test_allow_cross_app_false_blocks_cross_host_tools_and_system_instructions_complete() -> None:
    from app.gemini_agent_engine import SYSTEM_INSTRUCTIONS
    from app.models import OfficeContextSnapshot
    from app.office_tools import ToolExecutionRecorder

    for act in (
        "excel_create_chart",
        "excel_create_pivot",
        "excel_format_range",
        "excel_manage_sheets",
        "word_insert_table",
        "powerpoint_insert_table",
        "powerpoint_manage_slides",
        "powerpoint_set_notes",
    ):
        assert act in SYSTEM_INSTRUCTIONS

    rec = ToolExecutionRecorder(
        session_id="s-iso",
        live_caller=None,
        active_context=OfficeContextSnapshot(host_app="excel", file_name="M.xlsx"),
        all_snapshots={},
        allowed_hosts={"excel"},
    )
    blocked = await rec.execute("read_slide", {"slide_index": 1})
    assert blocked["ok"] is False
    assert "allow_cross_app=false" in blocked["error"]
