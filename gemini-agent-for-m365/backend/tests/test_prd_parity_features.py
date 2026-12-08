from __future__ import annotations

import base64
import json
import time
from typing import Any

import pytest
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding, rsa
from fastapi.testclient import TestClient

from app import main as main_mod
from app import security as sec_mod
from app.office_tools import OFFICE_TOOL_SPECS, TOOL_HOSTS

client = TestClient(main_mod.app)


def _b64url(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def _make_signed_entra_jwt(
    private_key: Any,
    kid: str,
    claims: dict[str, Any],
) -> str:
    header = {"alg": "RS256", "typ": "JWT", "kid": kid}
    h_b64 = _b64url(json.dumps(header).encode("utf-8"))
    c_b64 = _b64url(json.dumps(claims).encode("utf-8"))
    signing_input = f"{h_b64}.{c_b64}".encode("ascii")
    sig = private_key.sign(signing_input, padding.PKCS1v15(), hashes.SHA256())
    return f"{h_b64}.{c_b64}.{_b64url(sig)}"


def test_sse_chat_stream_and_clear_messages() -> None:
    sid = client.post("/api/sessions", json={"title": "Stream Session"}).json()["id"]
    with client.stream(
        "POST",
        f"/api/sessions/{sid}/chat/stream",
        json={"prompt": "Audit formulas", "host_app": "excel"},
    ) as resp:
        assert resp.status_code == 200
        assert "text/event-stream" in resp.headers.get("content-type", "")
        raw = "".join(resp.iter_text())
    assert "event: status" in raw
    assert "event: delta" in raw
    assert "event: done" in raw

    # Verify messages persisted, then clear them (FR-CORE-5)
    msgs = client.get(f"/api/sessions/{sid}").json()["messages"]
    assert len(msgs) >= 2
    clr = client.delete(f"/api/sessions/{sid}/messages")
    assert clr.status_code == 200
    assert clr.json()["deleted"] >= 2
    assert client.get(f"/api/sessions/{sid}").json()["messages"] == []


def test_admin_policy_enforces_uploads_feedback_skills_and_auto_mode() -> None:
    orig = client.get("/api/admin/policy").json()
    try:
        r = client.put(
            "/api/admin/policy",
            json={
                "allow_uploads": False,
                "allow_automatic_mode": False,
                "allow_skill_authoring": False,
                "allow_cross_app": True,
                "allow_feedback": False,
                "retention_days": 30,
                "disabled_features": ["web_search"],
            },
        )
        assert r.status_code == 200
        sid = client.post("/api/sessions", json={"title": "Policy Test"}).json()["id"]

        # Uploads blocked
        up = client.post(
            f"/api/sessions/{sid}/upload",
            data={"host_app": "excel"},
            files={"file": ("a.txt", b"hello", "text/plain")},
        )
        assert up.status_code == 403

        # Feedback blocked
        fb = client.post(
            f"/api/sessions/{sid}/feedback",
            json={"message_id": "m1", "rating": "up"},
        )
        assert fb.status_code == 403

        # Skill authoring blocked
        sk = client.post(
            "/api/skills",
            json={
                "name": "blocked-skill",
                "title": "Blocked",
                "category": "Test",
                "apps": ["excel"],
                "description": "d",
                "instructions": "i",
            },
        )
        assert sk.status_code == 403

        # Automatic mode downgraded to step_by_step
        ch = client.post(
            f"/api/sessions/{sid}/chat",
            json={"prompt": "stress test +25 bps", "host_app": "excel", "execution_mode": "automatic"},
        )
        assert ch.status_code == 200
        assert ch.json()["user_message"]["execution_mode"] == "step_by_step"
    finally:
        client.put("/api/admin/policy", json=orig)


def test_retention_purge_and_usage_analytics() -> None:
    purge = client.post("/api/admin/retention/purge")
    assert purge.status_code == 200
    assert purge.json()["ok"] is True
    assert "messages_deleted" in purge.json()

    analytics = client.get("/api/admin/analytics?days=30")
    assert analytics.status_code == 200
    body = analytics.json()
    assert "by_day_app" in body and "by_user" in body and "by_event_type" in body


def test_entra_id_rs256_jwt_verification(monkeypatch: pytest.MonkeyPatch) -> None:
    priv = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    pub_nums = priv.public_key().public_numbers()
    n_bytes = pub_nums.n.to_bytes((pub_nums.n.bit_length() + 7) // 8, "big")
    e_bytes = pub_nums.e.to_bytes((pub_nums.e.bit_length() + 7) // 8, "big")
    jwks = {"keys": [{"kid": "k1", "kty": "RSA", "n": _b64url(n_bytes), "e": _b64url(e_bytes)}]}

    monkeypatch.setenv("GEMINI_AGENT_ENTRA_TENANT_ID", "tenant-123")
    monkeypatch.setenv("GEMINI_AGENT_ENTRA_CLIENT_ID", "client-456")
    monkeypatch.setattr(sec_mod, "_fetch_jwks", lambda _tid: jwks)

    valid_token = _make_signed_entra_jwt(
        priv,
        "k1",
        {
            "aud": "api://client-456",
            "iss": "https://login.microsoftonline.com/tenant-123/v2.0",
            "exp": time.time() + 600,
            "preferred_username": "alice@contoso.com",
            "roles": ["Admin"],
        },
    )
    p = sec_mod.resolve_principal(f"Bearer {valid_token}", "spoofed@evil.com")
    assert p.user_id == "alice@contoso.com"
    assert p.is_admin is True

    expired_token = _make_signed_entra_jwt(
        priv,
        "k1",
        {
            "aud": "client-456",
            "iss": "https://login.microsoftonline.com/tenant-123/v2.0",
            "exp": time.time() - 10,
            "preferred_username": "alice@contoso.com",
        },
    )
    with pytest.raises(Exception):
        sec_mod.resolve_principal(f"Bearer {expired_token}", None)


def test_all_new_excel_and_outlook_tools_registered_and_routed() -> None:
    names = {s["name"] for s in OFFICE_TOOL_SPECS}
    for expected_excel in ("search_workbook", "list_named_ranges_and_tables", "trace_precedents"):
        assert expected_excel in names
        assert TOOL_HOSTS[expected_excel] == "excel"
    for expected_outlook in ("search_mailbox", "read_mail_thread", "find_meeting_times", "read_mail_attachments"):
        assert expected_outlook in names
        assert TOOL_HOSTS[expected_outlook] == "outlook"
