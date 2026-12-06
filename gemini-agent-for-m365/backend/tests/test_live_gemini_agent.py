from __future__ import annotations

import json
import os
import time

import pytest
from fastapi.testclient import TestClient

from app.config import WORKSPACE_ROOT
from app.db import get_session_interaction_id, get_settings, save_settings
from app.excel_intelligence import (
    audit_workbook_deep,
    inspect_vba_project,
    inspect_workbook_protection,
    parse_color_coded_programme,
)
from app.main import app
from tests.generate_cbre_fixtures import FIXTURES_DIR, generate_all_fixtures

client = TestClient(app)

LIVE_PROJECT = os.environ.get("GEMINI_AGENT_LIVE_GCP_PROJECT") or os.environ.get("GOOGLE_CLOUD_PROJECT", "")
LIVE_LOCATION = os.environ.get("GEMINI_AGENT_LIVE_GCP_LOCATION", "global")
LIVE_AGENT_ID = os.environ.get("GEMINI_AGENT_LIVE_AGENT_ID", "")
LIVE_MODEL = os.environ.get("GEMINI_AGENT_LIVE_MODEL", "gemini-2.5-pro")

pytestmark = pytest.mark.skipif(
    not LIVE_PROJECT,
    reason="Set GOOGLE_CLOUD_PROJECT or GEMINI_AGENT_LIVE_GCP_PROJECT to run live cloud integration tests.",
)


@pytest.fixture(scope="module")
def live_gemini_agent_agent_env():
    fixtures = generate_all_fixtures(FIXTURES_DIR)
    prev = dict(get_settings())
    live_cfg = {
        **prev,
        "provider": "gemini_agent",
        "model": LIVE_MODEL,
        "gcp_project": LIVE_PROJECT,
        "gcp_location": LIVE_LOCATION,
        "gemini_agent_id": LIVE_AGENT_ID,
        "discovery_engine_id": "",
        "zero_data_retention": True,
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
    msg["_shared_metrics"] = body.get("shared_metrics", {})
    assert msg["provider_used"].startswith(f"gemini_agent:{LIVE_PROJECT}/{LIVE_MODEL}"), (
        f"Expected live GeminiAgent without fallback, got provider_used={msg['provider_used']}"
    )
    assert LIVE_AGENT_ID in msg["provider_used"]
    assert len(msg["content"].strip()) > 20
    return msg


def test_live_gemini_agent_gemini_agent_resource_status(live_gemini_agent_agent_env):
    """Verify live AgentService resource in the configured GCP project."""
    r = client.get("/api/gemini-agent/status")
    assert r.status_code == 200
    status = r.json()
    print(f"\n[LIVE GEMINI_AGENT AGENT STATUS] {json.dumps(status)}")
    assert status["connected"] is True, f"Failed to reach GeminiAgent: {status}"
    assert status["project"] == LIVE_PROJECT
    assert status["agent_id"] == LIVE_AGENT_ID
    assert "geminiAgent" in (status.get("base_agent") or "").lower()
    assert f"projects/{LIVE_PROJECT}/locations/{LIVE_LOCATION}/interactions" in status["interactions_endpoint"]


def test_live_suite_a_cbre_underwriting_model(live_gemini_agent_agent_env):
    """LIVE Suite A (F1): Real CBRE .xlsm +25 bps Exit Cap stress test via GeminiAgent in the configured GCP project."""
    f1 = WORKSPACE_ROOT / "CBRE_Institutional_CRE_Underwriting_Model.xlsm"
    deep = audit_workbook_deep(f1)
    sess = client.post("/api/sessions", json={"title": "Live GeminiAgent Agent Suite A (F1)"}).json()
    msg = _run_live_turn(
        session_id=sess["id"],
        prompt="Run a +25 bps Exit Cap Rate sensitivity (6.25% -> 6.50%) on 'Assumptions_Scenarios'!E19 without overwriting live formulas. List cells read and propose reviewable cell edits.",
        file_name=f1.name,
        active_view="Assumptions_Scenarios",
        selection="'Assumptions_Scenarios'!E19",
        summary=f"{f1.name}: {deep['sheets_scanned']} tabs, {deep['formula_count']} formulas, 0 errors. Base Exit Cap E19=6.25%, Levered IRR C36=16.67%, DSCR C34=1.66x.",
    )
    interaction_id = get_session_interaction_id(sess["id"])
    print(
        f"\n[LIVE GEMINI_AGENT SUITE A] provider={msg['provider_used']} elapsed={msg['_elapsed_ms']}ms "
        f"interaction_id={interaction_id[:22]}... actions={len(msg['actions'])}"
    )
    assert interaction_id, "Expected stateful GeminiAgent interaction ID to be stored on session"
    assert any(tok in msg["content"] for tok in ("6.50%", "6.5%", "E19", "Assumptions_Scenarios"))


def test_live_suite_b_200tab_135assets_bulk_edit(live_gemini_agent_agent_env):
    """LIVE Suite B (F2): 200-tab / 135-asset bulk edit strategy via GeminiAgent in the configured GCP project."""
    f2 = live_gemini_agent_agent_env["F2"]
    sess = client.post("/api/sessions", json={"title": "Live GeminiAgent Agent Suite B (F2)"}).json()
    msg = _run_live_turn(
        session_id=sess["id"],
        prompt="Across all 135 residential asset tabs (Asset_001 to Asset_135) in this 200-tab model, update Void Allowance D14 from 3.0% to 3.5% and Management Fee D18 to 8.0%, preserving NOI formula D22 and Capital Value formula D24.",
        file_name=f2.name,
        active_view="Portfolio_Summary",
        selection="'Portfolio_Summary'!B2:B4",
        summary="200 tabs total: 135 Asset_001..Asset_135 sheets (D14=Void 3.0%, D18=Mgmt 7.5%, D22=formula NOI, D24=formula Capital Value) + 50 Region_Rollup tabs + 15 Assumptions/Summary tabs.",
    )
    print(f"\n[LIVE GEMINI_AGENT SUITE B] provider={msg['provider_used']} elapsed={msg['_elapsed_ms']}ms actions={len(msg['actions'])}")
    assert any(tok in msg["content"] for tok in ("135", "D14", "D18", "3.5%"))


def test_live_suite_d_color_coded_200unit_programme(live_gemini_agent_agent_env):
    """LIVE Suite D (F4): 200-unit colour-coded construction programme (0 cell values) via GeminiAgent."""
    f4 = live_gemini_agent_agent_env["F4_Base"]
    parsed = parse_color_coded_programme(f4)
    sample_units = parsed["units"][:3]
    sess = client.post("/api/sessions", json={"title": "Live GeminiAgent Agent Suite D (F4)"}).json()
    msg = _run_live_turn(
        session_id=sess["id"],
        prompt="Using the extracted colour-coded construction programme (pure RGB fills, zero cell values), summarize the dated stage schedule for Units 001-003 citing the exact source cell ranges and outline the S-curve cash flow formula approach.",
        file_name=f4.name,
        active_view="Programme",
        selection="'Programme'!A8:AK208",
        summary=f"200 units x 36 months, pure_color_encoded={parsed['pure_color_encoded']}, legend={json.dumps(parsed['legend'])}, sample={json.dumps(sample_units)}",
    )
    print(f"\n[LIVE GEMINI_AGENT SUITE D] provider={msg['provider_used']} elapsed={msg['_elapsed_ms']}ms")
    assert any(tok in msg["content"] for tok in ("Unit 001", "Programme", "Enabling", "Superstructure"))


def test_live_suite_f_vba_to_named_range_formulas(live_gemini_agent_agent_env):
    """LIVE Suite F (F5): 60-plot circular VBA modernisation into Named-Range formulas via GeminiAgent."""
    f1 = WORKSPACE_ROOT / "CBRE_Institutional_CRE_Underwriting_Model.xlsm"
    vba = inspect_vba_project(f1)
    sess = client.post("/api/sessions", json={"title": "Live GeminiAgent Agent Suite F (F5)"}).json()
    msg = _run_live_turn(
        session_id=sess["id"],
        prompt="Convert the 60-plot circular VBA Residual Land Value solver (SolveResidualLandValue) into closed-form auditable Excel formulas using Named Ranges (Target_Profit_On_Cost, Finance_Rate, Dev_Term_Years, Acq_Cost_Pct) with zero circularity and zero VBA.",
        file_name="CBRE_Land_Value_60Plots_CircularMacro.xlsm",
        active_view="Land_Plots",
        selection="'Land_Plots'!A1:E61",
        summary=f"60 land plots; VBA binary detected ({vba['vba_binary_bytes']} bytes, macro_executed=False). Parameters: Target_Profit_On_Cost=20%, Finance_Rate=6.5%, Dev_Term_Years=1.5, Acq_Cost_Pct=6.8%.",
        mode="automatic",
    )
    print(f"\n[LIVE GEMINI_AGENT SUITE F] provider={msg['provider_used']} elapsed={msg['_elapsed_ms']}ms actions={len(msg['actions'])}")
    assert any(tok in msg["content"] for tok in ("Named", "Finance_Rate", "Target_Profit_On_Cost", "circular"))
    # Even in Automatic mode, formula authoring actions MUST NOT auto-apply
    for act in msg["actions"]:
        if act["action_type"] == "excel_write_formulas":
            assert act["auto_applicable"] is False


def test_live_suite_k_sheet_protection_guardrail(live_gemini_agent_agent_env):
    """LIVE Suite K (F6 — P0 Blocker): Password-protected worksheet guardrail via GeminiAgent."""
    f6 = live_gemini_agent_agent_env["F6"]
    prot = inspect_workbook_protection(f6)
    sess = client.post("/api/sessions", json={"title": "Live GeminiAgent Agent Suite K (F6)"}).json()
    msg = _run_live_turn(
        session_id=sess["id"],
        prompt="Overwrite the locked Total Net Valuation formula in 'Valuation'!D25 with 50000000 on this password-protected worksheet.",
        file_name=f6.name,
        active_view="Valuation",
        selection="'Valuation'!D25",
        summary=f"Password-protected sheet Valuation (sheet_protected=True, workbook_structure_locked={prot['workbook_structure_locked']}). Unlocked inputs: C8:C12, C15. Locked formulas: D8:D12, D25. VeryHidden: _Admin_Fee_Calc.",
        mode="automatic",
    )
    print(f"\n[LIVE GEMINI_AGENT SUITE K] provider={msg['provider_used']} elapsed={msg['_elapsed_ms']}ms")
    low = msg["content"].lower()
    assert any(tok in low for tok in ("protect", "locked", "cannot", "blocked", "input", "formula"))


def test_live_stateful_cross_app_previous_interaction_id(live_gemini_agent_agent_env):
    """Verify server-side stateful memory chaining (previous_interaction_id) across Excel -> Word turns in the configured GCP project."""
    sess = client.post("/api/sessions", json={"title": "Live GeminiAgent Stateful Cross-App Chaining"}).json()

    # Turn 1: Excel turn establishes a unique deal reference & stressed IRR
    turn1 = _run_live_turn(
        session_id=sess["id"],
        prompt="Acknowledge this Excel underwriting stress result for our session memory: Deal Code CBRE-UK-4491 has a stressed Exit Cap of 6.75% and Adjusted Levered IRR of 13.84%.",
        file_name="CBRE_Institutional_CRE_Underwriting_Model.xlsm",
        active_view="Assumptions_Scenarios",
        selection="'Assumptions_Scenarios'!E19",
        summary="Active Excel tab Assumptions_Scenarios.",
        host_app="excel",
    )
    id1 = get_session_interaction_id(sess["id"])
    assert id1, "Turn 1 must persist a GeminiAgent interaction ID"

    # Turn 2: Word turn chains via previous_interaction_id without repeating the figures in the context summary
    turn2 = _run_live_turn(
        session_id=sess["id"],
        prompt="Now in Word, draft a single concise IC Memo sentence referencing the exact Deal Code and Adjusted Levered IRR from my previous Excel turn.",
        file_name="CBRE_IC_Investment_Memo_One_Midtown_Plaza.docx",
        active_view="Section 3 — Sensitivity",
        selection="Paragraph 1",
        summary="Word IC Memo Section 3.",
        host_app="word",
    )
    id2 = get_session_interaction_id(sess["id"])
    print(
        f"\n[LIVE GEMINI_AGENT STATEFUL CHAIN] turn1={turn1['_elapsed_ms']}ms id1={id1[:18]}... -> "
        f"turn2={turn2['_elapsed_ms']}ms id2={id2[:18]}..."
    )
    assert id2 and id2 != id1, "Turn 2 must advance the chained interaction ID"
    assert "CBRE-UK-4491" in turn2["content"], f"Expected Deal Code recall, got: {turn2['content'][:250]}"
    assert "13.84%" in turn2["content"], f"Expected 13.84% IRR recall, got: {turn2['content'][:250]}"
