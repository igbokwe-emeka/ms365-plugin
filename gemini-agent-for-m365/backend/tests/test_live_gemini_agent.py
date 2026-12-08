"""Live integration suite against Gemini Enterprise ``AssistantService.StreamAssist`` (never Vertex AI).

Skipped automatically unless ``GOOGLE_CLOUD_PROJECT`` and ``DISCOVERY_ENGINE_ID`` are configured.
"""

from __future__ import annotations

import json
import os
import time

import pytest
from fastapi.testclient import TestClient

from app.config import WORKSPACE_ROOT
from app.db import get_assist_session, get_settings, save_settings
from app.excel_intelligence import (
    audit_workbook_deep,
    inspect_vba_project,
    inspect_workbook_protection,
    parse_color_coded_programme,
)
from app.main import app
from tests.generate_cbre_fixtures import generate_all_fixtures

client = TestClient(app)

LIVE_PROJECT = os.environ.get("GEMINI_AGENT_LIVE_GCP_PROJECT") or os.environ.get("GOOGLE_CLOUD_PROJECT", "")
LIVE_ENGINE_ID = os.environ.get("GEMINI_AGENT_LIVE_ENGINE_ID") or os.environ.get("DISCOVERY_ENGINE_ID", "")
LIVE_LOCATION = os.environ.get("DISCOVERY_LOCATION") or os.environ.get("GEMINI_AGENT_LIVE_GCP_LOCATION", "global")
LIVE_AGENT_ID = os.environ.get("GEMINI_ENTERPRISE_AGENT_ID") or os.environ.get("GEMINI_AGENT_LIVE_AGENT_ID", "")

pytestmark = pytest.mark.skipif(
    not (LIVE_PROJECT and LIVE_ENGINE_ID),
    reason="Set GOOGLE_CLOUD_PROJECT and DISCOVERY_ENGINE_ID to run live Gemini Enterprise StreamAssist tests.",
)


@pytest.fixture(scope="module")
def live_gemini_enterprise_env(tmp_path_factory: pytest.TempPathFactory):
    fixtures = generate_all_fixtures(tmp_path_factory.mktemp("live_cbre_fixtures"))
    prev = dict(get_settings())
    live_cfg = {
        **prev,
        "provider": "gemini_enterprise",
        "gcp_project": LIVE_PROJECT,
        "discovery_engine_id": LIVE_ENGINE_ID,
        "discovery_location": LIVE_LOCATION,
        "gemini_enterprise_agent_id": LIVE_AGENT_ID,
        "zero_data_retention": False,
        "require_human_approval": True,
    }
    save_settings(live_cfg)
    yield fixtures
    save_settings(prev)


def _run_live_turn(
    session_id: str,
    prompt: str,
    file_name: str,
    active_view: str,
    selection: str,
    summary: str,
    host_app: str = "excel",
    mode: str = "step_by_step",
) -> dict:
    t0 = time.perf_counter()
    r = client.post(
        f"/api/sessions/{session_id}/chat",
        json={
            "prompt": prompt,
            "host_app": host_app,
            "execution_mode": mode,
            "context": {
                "host_app": host_app,
                "workbook_id": f"live-{file_name}",
                "file_name": file_name,
                "active_view": active_view,
                "selection": selection,
                "summary": summary,
            },
        },
    )
    elapsed_ms = round((time.perf_counter() - t0) * 1000, 1)
    assert r.status_code == 200, f"HTTP {r.status_code}: {r.text}"
    body = r.json()
    msg = body["assistant_message"]
    msg["_elapsed_ms"] = elapsed_ms
    assert msg["provider_used"].startswith(f"gemini_enterprise:{LIVE_ENGINE_ID}"), (
        f"Expected live Gemini Enterprise StreamAssist, got provider_used={msg['provider_used']}"
    )
    assert len(msg["content"].strip()) > 20
    return msg


def test_live_gemini_enterprise_stream_assist_status(live_gemini_enterprise_env):
    """Verify resolved StreamAssist endpoint in the configured GCP project."""
    r = client.get("/api/gemini-agent/status")
    assert r.status_code == 200
    status = r.json()
    assert status["connected"] is True, f"StreamAssist not configured: {status}"
    assert status["project"] == LIVE_PROJECT
    assert status["engine_id"] == LIVE_ENGINE_ID
    assert "discoveryengine.googleapis.com" in status["stream_assist_endpoint"]
    assert ":streamAssist" in status["stream_assist_endpoint"]


def test_live_suite_a_cbre_underwriting_model(live_gemini_enterprise_env):
    f1 = WORKSPACE_ROOT / "CBRE_Institutional_CRE_Underwriting_Model.xlsm"
    deep = audit_workbook_deep(f1)
    sess = client.post("/api/sessions", json={"title": "Live StreamAssist Suite A (F1)"}).json()
    msg = _run_live_turn(
        session_id=sess["id"],
        prompt="Run a +25 bps Exit Cap Rate sensitivity (6.25% -> 6.50%) on 'Assumptions_Scenarios'!E19 without overwriting live formulas.",
        file_name=f1.name,
        active_view="Assumptions_Scenarios",
        selection="'Assumptions_Scenarios'!E19",
        summary=f"{f1.name}: {deep['sheets_scanned']} tabs, {deep['formula_count']} formulas, 0 errors. Base Exit Cap E19=6.25%, Levered IRR C36=16.67%, DSCR C34=1.66x.",
    )
    assert any(tok in msg["content"] for tok in ("6.50%", "6.5%", "E19", "Assumptions_Scenarios"))


def test_live_stateful_cross_app_assist_session(live_gemini_enterprise_env):
    """Verify StreamAssist sessionInfo.session chaining across Excel -> Word turns."""
    sess = client.post("/api/sessions", json={"title": "Live StreamAssist Cross-App Chaining"}).json()
    _run_live_turn(
        session_id=sess["id"],
        prompt="Remember this Excel underwriting stress result for our session: Deal Code CBRE-UK-4491 has a stressed Exit Cap of 6.75% and Adjusted Levered IRR of 13.84%.",
        file_name="CBRE_Institutional_CRE_Underwriting_Model.xlsm",
        active_view="Assumptions_Scenarios",
        selection="'Assumptions_Scenarios'!E19",
        summary="Active Excel tab Assumptions_Scenarios.",
        host_app="excel",
    )
    s1 = get_assist_session(sess["id"], "local-user")
    assert "/sessions/" in s1
    turn2 = _run_live_turn(
        session_id=sess["id"],
        prompt="Now in Word, draft one concise IC Memo sentence referencing the exact Deal Code and Adjusted Levered IRR from my previous Excel turn.",
        file_name="CBRE_IC_Investment_Memo_One_Midtown_Plaza.docx",
        active_view="Section 3 — Sensitivity",
        selection="Paragraph 1",
        summary="Word IC Memo Section 3.",
        host_app="word",
    )
    assert "CBRE-UK-4491" in turn2["content"] or "13.84%" in turn2["content"]
