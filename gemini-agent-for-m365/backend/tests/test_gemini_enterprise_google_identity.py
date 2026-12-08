"""Gemini Enterprise StreamAssist provider + Google Identity sign-in (offline, mocked Google endpoints)."""

from __future__ import annotations

import asyncio
import base64
import json
import time
import urllib.parse
from typing import Any

import httpx
import pytest
from cryptography.fernet import Fernet
from fastapi.testclient import TestClient

import app.gemini_enterprise as ge
import app.google_identity as gi
import app.main as main_mod
from app.db import get_assist_session, get_settings, save_settings, set_assist_session
from app.models import OfficeContextSnapshot

CLIENT_ID = "test-client.apps.googleusercontent.com"
ENGINE = "enterprise-app_123"
PROJECT = "test-gcp-project"


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------
def _assist_chunks(session: str = "") -> list[dict[str, Any]]:
    chunks: list[dict[str, Any]] = [
        {"answer": {"state": "IN_PROGRESS", "replies": [{"groundedContent": {"content": {"text": "planning", "thought": True}}}]}},
        {"answer": {"state": "IN_PROGRESS", "replies": [{"groundedContent": {"content": {"text": "Exit cap is "}}}]}},
        {
            "answer": {
                "state": "IN_PROGRESS",
                "replies": [
                    {
                        "groundedContent": {
                            "content": {"text": "**6.25%** at 'Assumptions_Scenarios'!E19."},
                            "textGroundingMetadata": {
                                "references": [
                                    {"content": "Exit cap 6.25%", "documentMetadata": {"uri": "https://drive/doc1", "title": "IC memo"}},
                                    {"content": "dup", "documentMetadata": {"uri": "https://drive/doc1", "title": "IC memo"}},
                                ]
                            },
                        }
                    }
                ],
            }
        },
    ]
    final: dict[str, Any] = {"answer": {"state": "SUCCEEDED"}}
    if session:
        final["sessionInfo"] = {"session": session}
    chunks.append(final)
    return chunks


def _streamed_array(chunks: list[dict[str, Any]], piece: int = 7) -> list[bytes]:
    """Serialise like Google does ('[{..}\\n,{..}]') and cut it into small, JSON-breaking pieces."""
    raw = "[" + "\n,".join(json.dumps(c) for c in chunks) + "]"
    return [raw[i : i + piece].encode() for i in range(0, len(raw), piece)]


class AssistRecorder:
    """MockTransport handler for streamAssist that records each request."""

    def __init__(self, chunks_per_call: list[list[dict[str, Any]]] | None = None, status: int = 200, error_body: Any = None):
        self.calls: list[dict[str, Any]] = []
        self.chunks_per_call = chunks_per_call or []
        self.status = status
        self.error_body = error_body

    def __call__(self, request: httpx.Request) -> httpx.Response:
        self.calls.append(
            {"url": str(request.url), "headers": dict(request.headers), "body": json.loads(request.content or b"{}")}
        )
        if self.status != 200:
            return httpx.Response(self.status, json=self.error_body or {"error": {"message": "nope"}})
        chunks = self.chunks_per_call[min(len(self.calls), len(self.chunks_per_call)) - 1]

        async def body():
            for part in _streamed_array(chunks):
                yield part

        return httpx.Response(200, content=body(), headers={"content-type": "application/json"})


def _enterprise_settings(agent: str = "enterprise_agent") -> dict[str, Any]:
    return {
        **get_settings(),
        "provider": "gemini_enterprise",
        "gcp_project": PROJECT,
        "discovery_engine_id": ENGINE,
        "discovery_location": "global",
        "gemini_enterprise_agent_id": agent,
    }


def _fake_id_token(email: str, aud: str = CLIENT_ID, hd: str = "firm.com", verified: bool = True) -> str:
    def b64(d: dict[str, Any]) -> str:
        return base64.urlsafe_b64encode(json.dumps(d).encode()).rstrip(b"=").decode()

    claims = {"iss": "https://accounts.google.com", "aud": aud, "exp": time.time() + 3600, "email": email,
              "email_verified": verified, "hd": hd}
    return f"{b64({'alg': 'RS256'})}.{b64(claims)}.sig"


@pytest.fixture()
def google_env(monkeypatch: pytest.MonkeyPatch):
    monkeypatch.setenv("GEMINI_AGENT_GOOGLE_CLIENT_ID", CLIENT_ID)
    monkeypatch.setenv("GEMINI_AGENT_GOOGLE_CLIENT_SECRET", "test-secret")
    monkeypatch.setenv("GEMINI_AGENT_PUBLIC_BASE_URL", "https://localhost:3000")
    monkeypatch.setenv("GEMINI_AGENT_TOKEN_ENC_KEY", Fernet.generate_key().decode())
    monkeypatch.setenv("GEMINI_AGENT_ADMIN_USERS", "boss@firm.com")
    monkeypatch.delenv("GEMINI_AGENT_GOOGLE_ALLOWED_DOMAINS", raising=False)
    gi.init_google_identity_tables()
    yield
    gi.HTTP_TRANSPORT = None
    ge.HTTP_TRANSPORT = None


def _token_endpoint(email: str = "alice@firm.com", scope: str | None = None, refresh_calls: list | None = None):
    def handler(request: httpx.Request) -> httpx.Response:
        assert str(request.url) == gi.GOOGLE_TOKEN_URL
        form = dict(urllib.parse.parse_qsl(request.content.decode()))
        if form["grant_type"] == "authorization_code":
            assert form["code_verifier"] and form["client_secret"] == "test-secret"
            return httpx.Response(200, json={
                "access_token": "user-access-1", "refresh_token": "user-refresh-1", "expires_in": 3600,
                "scope": scope if scope is not None else f"openid email {gi.ASSIST_SCOPE}",
                "id_token": _fake_id_token(email),
            })
        if refresh_calls is not None:
            refresh_calls.append(form)
        return httpx.Response(200, json={"access_token": "user-access-2", "expires_in": 3600})

    def router(request: httpx.Request) -> httpx.Response:
        if str(request.url) == gi.GOOGLE_REVOKE_URL:
            REVOKED.append(dict(urllib.parse.parse_qsl(request.content.decode()))["token"])
            return httpx.Response(200)
        return handler(request)

    return router


REVOKED: list[str] = []


def _sign_in(client: TestClient, email: str = "alice@firm.com") -> str:
    gi.HTTP_TRANSPORT = httpx.MockTransport(_token_endpoint(email))
    start = client.get("/api/auth/google/start", follow_redirects=False)
    assert start.status_code == 302
    state = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(start.headers["location"]).query))["state"]
    cb = client.get(f"/api/auth/google/callback?code=abc&state={state}")
    assert cb.status_code == 200, cb.text
    payload = json.loads(cb.text.split("var result = ", 1)[1].split(";\n", 1)[0])
    assert payload["authenticated"] is True and payload["email"] == email
    return payload["sessionToken"]


# ---------------------------------------------------------------------------
# StreamAssist parsing
# ---------------------------------------------------------------------------
def test_json_array_stream_handles_arbitrary_split_points():
    chunks = _assist_chunks("projects/p/sessions/1")
    for piece in (1, 3, 7, 64, 10_000):
        parser = ge.JsonArrayStream()
        got: list[Any] = []
        raw = "[" + "\n,".join(json.dumps(c) for c in chunks) + "]"
        for i in range(0, len(raw), piece):
            got.extend(parser.feed(raw[i : i + piece]))
        assert got == chunks
        assert parser.pending == ""


def test_accumulator_streams_answer_text_skips_thoughts_and_dedups_citations():
    events: list[dict[str, Any]] = []
    acc = ge.AssistAccumulator(events.append)
    for c in _assist_chunks("projects/p/sessions/9"):
        acc.add(c)
    assert acc.text == "Exit cap is **6.25%** at 'Assumptions_Scenarios'!E19."
    assert "planning" not in acc.text
    assert [e["text"] for e in events if e["stage"] == "delta"] == ["Exit cap is ", "**6.25%** at 'Assumptions_Scenarios'!E19."]
    assert any(e["stage"] == "status" for e in events)
    assert len(acc.citations) == 1 and acc.citations[0]["ref"] == "https://drive/doc1"
    assert acc.session == "projects/p/sessions/9" and acc.state == "SUCCEEDED"


def test_query_includes_bounded_selection_and_is_capped(monkeypatch: pytest.MonkeyPatch):
    ctx = OfficeContextSnapshot(
        host_app="excel", file_name="Model.xlsm", active_view="Assumptions_Scenarios", selection="Assumptions_Scenarios!E19:E20",
        summary="Workbook: Model.xlsm", data={"sheetNames": ["A", "B"], "selectionGrid": {
            "address": "Assumptions_Scenarios!E19:E20", "rowCount": 2, "columnCount": 1,
            "values": [[0.0625], [0.07]], "formulas": [["0.0625"], ["=E19+0.0075"]]}},
    )
    q = ge.build_assist_query("What is the exit cap?", "excel", ctx)
    assert "What is the exit cap?" in q and "0.0625" in q and "=E19+0.0075" in q
    monkeypatch.setattr(ge, "MAX_QUERY_CHARS", 200)
    assert len(ge.build_assist_query("x" * 1000, "excel", ctx)) <= 200


def test_markdown_table_becomes_reviewable_insert_at_selection():
    ctx = OfficeContextSnapshot(host_app="excel", file_name="f", active_view="QA_Scratch", selection="QA_Scratch!B3", summary="")
    text = "Here you go:\n\n| Tenant | RSF | Rent |\n|---|---:|---|\n| Acme | 15,000 | $45.00 |\n| Beta | 8000 | 6.5% |\n\nDone."
    action = ge.table_insert_action(text, ctx)
    assert action and action["action_type"] == "excel_update_cells"
    edits = {e["addr"]: e for e in action["payload"]["edits"]}
    assert edits["B3"]["rawValue"] == "Tenant" and edits["C4"]["rawValue"] == 15000
    assert edits["D4"]["rawValue"] == 45.0 and edits["D5"]["rawValue"] == pytest.approx(0.065)
    assert action["title"].endswith("QA_Scratch!B3:D5")
    assert ge.table_insert_action("no table here", ctx) is None


def test_formula_text_in_table_is_written_as_literal_text():
    ctx = OfficeContextSnapshot(host_app="excel", file_name="f", active_view="S", selection="A1", summary="")
    action = ge.table_insert_action("| Metric | Value |\n|---|---|\n| Total | =SUM(A1:A9) |", ctx)
    assert action["payload"]["edits"][3]["rawValue"] == "'=SUM(A1:A9)"


# ---------------------------------------------------------------------------
# StreamAssist call (mocked Discovery Engine)
# ---------------------------------------------------------------------------
def test_stream_assist_request_shape_user_token_and_session_reuse():
    sid = "ge-session-shape"
    recorder = AssistRecorder([_assist_chunks(f"projects/{PROJECT}/locations/global/collections/default_collection/engines/{ENGINE}/sessions/777")])

    async def token() -> str:
        return "user-access-xyz"

    async def run():
        return await ge.call_stream_assist(
            settings=_enterprise_settings(), session_id=sid, user_id="alice@firm.com", query_text="hello",
            get_access_token=token, time_zone="America/Chicago", transport=httpx.MockTransport(recorder),
        )

    result, label = asyncio.run(run())
    assert result and result["content"].startswith("Exit cap is")
    assert label == f"gemini_enterprise:{ENGINE}/enterprise_agent"
    call = recorder.calls[0]
    assert call["url"] == (
        f"https://discoveryengine.googleapis.com/v1/projects/{PROJECT}/locations/global/collections/"
        f"default_collection/engines/{ENGINE}/assistants/default_assistant:streamAssist"
    )
    assert call["headers"]["authorization"] == "Bearer user-access-xyz"
    assert call["headers"]["x-goog-user-project"] == PROJECT
    assert call["body"]["agentsSpec"] == {"agentSpecs": [{"agentId": "enterprise_agent"}]}
    assert call["body"]["session"].endswith(f"engines/{ENGINE}/sessions/-")
    assert call["body"]["userMetadata"] == {"timeZone": "America/Chicago"}
    # second turn continues the agent's session; another user gets their own
    assert get_assist_session(sid, "alice@firm.com").endswith("/sessions/777")
    assert get_assist_session(sid, "bob@firm.com") == ""

    asyncio.run(run())
    assert recorder.calls[1]["body"]["session"].endswith("/sessions/777")


def test_stream_assist_ignores_foreign_session_name_and_regional_host():
    sid = "ge-session-region"
    set_assist_session(sid, "alice@firm.com", "projects/other/locations/global/collections/default_collection/engines/x/sessions/1")
    recorder = AssistRecorder([_assist_chunks()])
    settings = {**_enterprise_settings(agent=""), "discovery_location": "eu"}

    async def token() -> str:
        return "t"

    result, _ = asyncio.run(ge.call_stream_assist(
        settings=settings, session_id=sid, user_id="alice@firm.com", query_text="q",
        get_access_token=token, transport=httpx.MockTransport(recorder)))
    call = recorder.calls[0]
    assert call["url"].startswith("https://eu-discoveryengine.googleapis.com/v1/projects/")
    assert "agentsSpec" not in call["body"]
    assert call["body"]["session"].endswith(f"engines/{ENGINE}/sessions/-")


@pytest.mark.parametrize(
    "status,needle",
    [(401, "sign in again"), (403, "Discovery Engine User role"), (404, "not found"), (500, "HTTP 500")],
)
def test_stream_assist_errors_are_explained(status: int, needle: str):
    recorder = AssistRecorder(status=status, error_body=[{"error": {"message": "detail-from-google"}}])

    async def token() -> str:
        return "t"

    result, note = asyncio.run(ge.call_stream_assist(
        settings=_enterprise_settings(), session_id="ge-err", user_id="u", query_text="q",
        get_access_token=token, transport=httpx.MockTransport(recorder)))
    assert result is None and needle in note
    if status != 401:
        assert "detail-from-google" in note


def test_missing_engine_config_is_reported():
    async def token() -> str:
        return "t"

    result, note = asyncio.run(ge.call_stream_assist(
        settings={**_enterprise_settings(), "discovery_engine_id": ""}, session_id="s", user_id="u",
        query_text="q", get_access_token=token))
    assert result is None and "engine" in note.lower()


# ---------------------------------------------------------------------------
# Google Identity
# ---------------------------------------------------------------------------
def test_authorize_url_uses_pkce_offline_access_and_assist_scope(google_env):
    url = gi.build_authorize_url(gi.google_oauth_config())
    q = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(url).query))
    assert url.startswith(gi.GOOGLE_AUTH_URL)
    assert q["code_challenge_method"] == "S256" and len(q["code_challenge"]) == 43
    assert q["access_type"] == "offline" and q["redirect_uri"] == "https://localhost:3000/api/auth/google/callback"
    assert gi.ASSIST_SCOPE in q["scope"].split() and "openid" in q["scope"].split()


def test_sign_in_flow_issues_opaque_session_and_encrypts_tokens(google_env):
    client = TestClient(main_mod.app)
    assert client.get("/api/auth/config").json() == {"auth_mode": "google_oauth", "google_sign_in": True}
    assert client.get("/api/sessions").status_code == 401
    assert client.get("/api/sessions", headers={"X-GeminiAgent-User": "boss@firm.com"}).status_code == 401

    token = _sign_in(client, "alice@firm.com")
    me = client.get("/api/auth/me", headers={"Authorization": f"Bearer {token}"}).json()
    assert me == {"user_id": "alice@firm.com", "is_admin": False, "auth_mode": "google_oauth"}

    from app.db import get_conn

    with get_conn() as conn:
        row = conn.execute("SELECT * FROM google_sessions WHERE user_email = 'alice@firm.com'").fetchone()
    assert row["token_hash"] != token and "user-refresh-1" not in row["refresh_token_enc"]
    assert "user-access-1" not in row["access_token_enc"]

    # state is single-use
    gi.HTTP_TRANSPORT = httpx.MockTransport(_token_endpoint())
    start = client.get("/api/auth/google/start", follow_redirects=False)
    state = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(start.headers["location"]).query))["state"]
    assert client.get(f"/api/auth/google/callback?code=c&state={state}").status_code == 200
    replay = client.get(f"/api/auth/google/callback?code=c&state={state}")
    assert replay.status_code == 400 and "expired or was already used" in replay.text

    gi.HTTP_TRANSPORT = httpx.MockTransport(_token_endpoint())
    REVOKED.clear()
    assert client.post("/api/auth/logout", headers={"Authorization": f"Bearer {token}"}).json() == {"ok": True}
    assert REVOKED == ["user-refresh-1"]  # refresh token revoked at Google
    assert client.get("/api/auth/me", headers={"Authorization": f"Bearer {token}"}).status_code == 401


def test_sign_in_rejected_without_assist_scope_or_wrong_domain(google_env, monkeypatch: pytest.MonkeyPatch):
    client = TestClient(main_mod.app)
    gi.HTTP_TRANSPORT = httpx.MockTransport(_token_endpoint(scope="openid email"))
    start = client.get("/api/auth/google/start", follow_redirects=False)
    state = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(start.headers["location"]).query))["state"]
    res = client.get(f"/api/auth/google/callback?code=c&state={state}")
    assert res.status_code == 400 and "Gemini Enterprise access was not granted" in res.text

    monkeypatch.setenv("GEMINI_AGENT_GOOGLE_ALLOWED_DOMAINS", "other.com")
    gi.HTTP_TRANSPORT = httpx.MockTransport(_token_endpoint())
    start = client.get("/api/auth/google/start", follow_redirects=False)
    q = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(start.headers["location"]).query))
    assert q["hd"] == "other.com"
    res = client.get(f"/api/auth/google/callback?code=c&state={q['state']}")
    assert res.status_code == 400 and "domain is not allowed" in res.text


def test_admin_by_google_email_and_access_token_refresh(google_env):
    client = TestClient(main_mod.app)
    token = _sign_in(client, "boss@firm.com")
    assert client.get("/api/auth/me", headers={"Authorization": f"Bearer {token}"}).json()["is_admin"] is True

    found = gi.lookup_session(token)
    assert found is not None
    token_hash = found[0]
    assert asyncio.run(gi.get_user_access_token(token_hash)) == "user-access-1"

    from app.db import get_conn

    with get_conn() as conn:
        conn.execute("UPDATE google_sessions SET access_expires_at = 0 WHERE token_hash = ?", (token_hash,))
    refreshes: list[dict] = []
    gi.HTTP_TRANSPORT = httpx.MockTransport(_token_endpoint(refresh_calls=refreshes))
    assert asyncio.run(gi.get_user_access_token(token_hash)) == "user-access-2"
    assert refreshes and refreshes[0]["refresh_token"] == "user-refresh-1"


def test_failed_refresh_ends_the_session(google_env):
    client = TestClient(main_mod.app)
    token = _sign_in(client)
    token_hash = gi.lookup_session(token)[0]
    from app.db import get_conn

    with get_conn() as conn:
        conn.execute("UPDATE google_sessions SET access_expires_at = 0 WHERE token_hash = ?", (token_hash,))
    gi.HTTP_TRANSPORT = httpx.MockTransport(lambda r: httpx.Response(400, json={"error": "invalid_grant"}))
    with pytest.raises(gi.GoogleAuthError):
        asyncio.run(gi.get_user_access_token(token_hash))
    assert gi.lookup_session(token) is None


# ---------------------------------------------------------------------------
# End to end: task pane stream → backend → StreamAssist as the signed-in user
# ---------------------------------------------------------------------------
def _parse_sse(text: str) -> list[tuple[str, dict[str, Any]]]:
    out = []
    for block in text.split("\n\n"):
        ev, data = "message", ""
        for ln in block.splitlines():
            if ln.startswith("event:"):
                ev = ln[6:].strip()
            elif ln.startswith("data:"):
                data += ln[5:].strip()
        if data:
            out.append((ev, json.loads(data)))
    return out


def test_chat_stream_calls_gemini_enterprise_as_signed_in_user(google_env):
    client = TestClient(main_mod.app)
    token = _sign_in(client, "alice@firm.com")
    save_settings(_enterprise_settings())
    recorder = AssistRecorder([_assist_chunks(f"projects/{PROJECT}/locations/global/collections/default_collection/engines/{ENGINE}/sessions/42")])
    ge.HTTP_TRANSPORT = httpx.MockTransport(recorder)

    sid = "ge-e2e-session"
    ctx = {"host_app": "excel", "file_name": "Model.xlsm", "active_view": "Assumptions_Scenarios",
           "selection": "Assumptions_Scenarios!E19", "summary": "Workbook: Model.xlsm",
           "data": {"selectionGrid": {"address": "Assumptions_Scenarios!E19", "rowCount": 1, "columnCount": 1,
                                      "values": [[0.0625]], "formulas": [["0.0625"]]}}}
    res = client.post(
        f"/api/sessions/{sid}/chat/stream",
        headers={"Authorization": f"Bearer {token}"},
        json={"prompt": "What is the base case exit cap?", "host_app": "excel", "context": ctx,
              "time_zone": "America/Chicago"},
    )
    assert res.status_code == 200
    events = _parse_sse(res.text)
    kinds = [e for e, _ in events]
    deltas = [d["text"] for e, d in events if e == "delta"]
    assert deltas == ["Exit cap is ", "**6.25%** at 'Assumptions_Scenarios'!E19."]  # streamed live, not re-chunked
    assert kinds.index("delta") < kinds.index("done")
    done = dict(events)["done"]["assistant_message"]
    assert done["provider_used"] == f"gemini_enterprise:{ENGINE}/enterprise_agent"
    assert done["content"] == "Exit cap is **6.25%** at 'Assumptions_Scenarios'!E19."
    assert done["citations"][0]["ref"] == "https://drive/doc1"

    call = recorder.calls[0]
    assert call["headers"]["authorization"] == "Bearer user-access-1"  # the user's own Google token
    assert "What is the base case exit cap?" in call["body"]["query"]["text"]
    assert "0.0625" in call["body"]["query"]["text"]
    assert call["body"]["userMetadata"] == {"timeZone": "America/Chicago"}
    assert get_assist_session(sid, "alice@firm.com").endswith("/sessions/42")

    # Another signed-in user cannot read or post to alice's private session.
    bob = _sign_in(client, "bob@firm.com")
    assert client.get(f"/api/sessions/{sid}", headers={"Authorization": f"Bearer {bob}"}).status_code == 403


def test_table_answer_yields_pending_insert_that_never_auto_applies(google_env):
    client = TestClient(main_mod.app)
    token = _sign_in(client)
    save_settings(_enterprise_settings())
    table = "| A | B |\n|---|---|\n| 1 | 2 |"
    ge.HTTP_TRANSPORT = httpx.MockTransport(AssistRecorder([[{"answer": {"state": "SUCCEEDED", "replies": [
        {"groundedContent": {"content": {"text": table}}}]}}]]))
    ctx = {"host_app": "excel", "file_name": "f", "active_view": "S", "selection": "S!C5", "summary": ""}
    res = client.post(
        "/api/sessions/ge-table/chat",
        headers={"Authorization": f"Bearer {token}"},
        json={"prompt": "make a table", "host_app": "excel", "context": ctx, "execution_mode": "automatic"},
    )
    assert res.status_code == 200, res.text
    actions = res.json()["assistant_message"]["actions"]
    assert len(actions) == 1 and actions[0]["status"] == "pending" and actions[0]["auto_applicable"] is False
    assert {e["addr"] for e in actions[0]["payload"]["edits"]} == {"C5", "D5", "C6", "D6"}


def test_google_mode_never_falls_back_to_server_identity(google_env):
    from app.gemini_agent_engine import _call_gemini_enterprise

    result, note = asyncio.run(_call_gemini_enterprise(
        _enterprise_settings(), session_id="s", user_id="u", prompt="p", host_app="excel",
        context=None, skill=None, docs=[], get_access_token=None))
    assert result is None and "Sign in with Google" in note


def test_spec_auth_start_and_direct_api_chat_sse_flow(google_env):
    """Verify /auth/start -> /auth/callback and POST /api/chat SSE ({ query, session, excelContext })."""
    client = TestClient(main_mod.app)
    gi.HTTP_TRANSPORT = httpx.MockTransport(_token_endpoint("analyst@firm.com"))
    start = client.get("/auth/start", follow_redirects=False)
    assert start.status_code == 302
    q = dict(urllib.parse.parse_qsl(urllib.parse.urlparse(start.headers["location"]).query))
    assert q["redirect_uri"] == "https://localhost:3000/auth/callback"
    cb = client.get(f"/auth/callback?code=spec-code&state={q['state']}")
    assert cb.status_code == 200
    payload = json.loads(cb.text.split("var result = ", 1)[1].split(";\n", 1)[0])
    assert payload["authenticated"] is True
    token = payload["sessionToken"]

    save_settings({**_enterprise_settings(), "gcp_project_number": "555666777888"})
    formula_reply = "Use this XLOOKUP formula:\n\n```excel\n=XLOOKUP(B4, RentRoll!A:A, RentRoll!F:F, 0)\n```"
    recorder = AssistRecorder(
        [
            [
                {
                    "answer": {
                        "state": "SUCCEEDED",
                        "replies": [{"groundedContent": {"content": {"text": formula_reply}}}],
                    },
                    "sessionInfo": {
                        "session": f"projects/{PROJECT}/locations/global/collections/default_collection/engines/{ENGINE}/sessions/spec-88"
                    },
                }
            ]
        ]
    )
    ge.HTTP_TRANSPORT = httpx.MockTransport(recorder)

    res = client.post(
        "/api/chat",
        headers={"Authorization": f"Bearer {token}"},
        json={
            "query": "Write an XLOOKUP formula for the selected cell",
            "session": f"projects/{PROJECT}/locations/global/collections/default_collection/engines/{ENGINE}/sessions/-",
            "excelContext": {
                "sheet": "Underwriting",
                "address": "Underwriting!D10",
                "values": [[""]],
                "formulas": [[""]],
            },
            "time_zone": "America/Los_Angeles",
        },
    )
    assert res.status_code == 200
    events = _parse_sse(res.text)
    done_msg = dict(events)["done"]["assistant_message"]
    assert "XLOOKUP" in done_msg["content"]
    assert len(done_msg["actions"]) == 1
    act = done_msg["actions"][0]
    assert act["action_type"] == "excel_write_formulas"
    assert act["review_badge"] == "Insert into selected cells"
    assert act["auto_applicable"] is False
    assert act["payload"]["edits"][0]["addr"] == "D10"
    assert recorder.calls[0]["headers"]["x-goog-user-project"] == "555666777888"
