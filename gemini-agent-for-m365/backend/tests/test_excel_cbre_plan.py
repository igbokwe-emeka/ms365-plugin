from __future__ import annotations

import io
import json
import time
import zipfile
from pathlib import Path

import openpyxl
import pytest
from fastapi.testclient import TestClient

from app.config import WORKSPACE_ROOT
from app.excel_intelligence import (
    audit_workbook_deep,
    bulk_edit_workbook,
    compute_monthly_variance_bridge,
    extract_eml_text_and_attachments,
    inspect_vba_project,
    inspect_workbook_protection,
    map_tenancy_schedule_to_workbook,
    modernize_land_value_macro,
    parse_color_coded_programme,
    preflight_edits_against_protection,
)
from app.main import app
from tests.generate_cbre_fixtures import FIXTURES_DIR, generate_all_fixtures

client = TestClient(app)


@pytest.fixture(scope="module")
def cbre_fixtures(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    # Never generate or mutate tracked fixtures in-place (RG-12); isolate per test run.
    isolated_dir = tmp_path_factory.mktemp("cbre_fixtures")
    return generate_all_fixtures(isolated_dir)


# =============================================================================
# SUITE A — Live In-Place Workbook & Core Claude M365 Parity (Req #1)
# =============================================================================
def test_suite_a_live_cbre_underwriting_model_and_manifests():
    """EX-A01 / EX-A02 / EX-A03: Real CBRE .xlsm mounted, 11 tabs / 7,021 formulas audited, manifests valid."""
    f1 = WORKSPACE_ROOT / "CBRE_Institutional_CRE_Underwriting_Model.xlsm"
    assert f1.exists(), "Live CBRE_Institutional_CRE_Underwriting_Model.xlsm missing"

    # EX-A01: Both Unified JSON & Classic XML Excel manifests present and valid
    u = client.get("/api/manifests/unified-manifest.json")
    assert u.status_code == 200
    assert "GeminiAgent" in u.text
    x = client.get("/api/manifests/manifest-excel-word-ppt.xml")
    assert x.status_code == 200
    assert 'Host Name="Workbook"' in x.text

    # EX-A02 / EX-E06: Deep sweep of all 11 sheets & 7,021 live formulas -> 0 explicit errors
    deep = audit_workbook_deep(f1)
    assert deep["sheets_scanned"] == 11
    assert deep["formula_count"] >= 7000
    assert deep["explicit_error_count"] == 0
    assert deep["elapsed_ms"] < 4000  # PERF-06

    # EX-A03: Formula-preserving +25 bps Exit Cap mutation
    sess = client.post("/api/sessions", json={"title": "Suite A Live Excel Test"}).json()
    sid = sess["id"]
    r = client.post(
        f"/api/sessions/{sid}/chat",
        json={
            "prompt": "Run a +25 bps Exit Cap Rate sensitivity (6.25% -> 6.50%) without overwriting formulas",
            "host_app": "excel",
            "execution_mode": "step_by_step",
            "context": {
                "host_app": "excel",
                "workbook_id": "f1-live",
                "file_name": f1.name,
                "active_view": "Executive_Dashboard",
                "selection": "'Executive_Dashboard'!C36",
                "summary": "Live F1 workbook",
            },
        },
    )
    assert r.status_code == 200
    msg = r.json()["assistant_message"]
    assert "14.52%" in msg["content"]
    # Req #12: provenance lists only real reads. Model citations are no longer copied in as "reads".
    assert [c["ref"] for c in msg["cells_read"]] == ["'Executive_Dashboard'!C36"]
    assert msg["actions"][0]["auto_applicable"] is False  # Step-by-step pauses!


# =============================================================================
# SUITE B — Large 200-Tab / 135-Asset Models & Bulk Edits (Req #2 + PERF-01/02)
# =============================================================================
def test_suite_b_200tab_135assets_bulk_edit_and_selective_filter(cbre_fixtures: dict[str, Path], tmp_path: Path):
    """EX-B01 / EX-B02 / EX-B04 / EX-B05 / PERF-01: Single-instruction bulk edit across 135 assets on 200-tab workbook."""
    f2 = cbre_fixtures["F2"]

    # EX-B01 & PERF-01: Update D14 (Void 3.5%) and D18 (Mgmt Fee 8.0%) across ALL 135 asset tabs in 1 instruction
    out_all = tmp_path / "F2_bulk_updated.xlsx"
    res = bulk_edit_workbook(
        path=f2,
        sheet_prefix="Asset_",
        cell_updates={"D14": 0.035, "D18": 0.08},
        output_path=out_all,
        chunk_size=25,
    )
    assert res["total_workbook_tabs"] == 200
    assert res["matched_sheets"] == 135
    assert res["applied_count"] == 270
    assert res["blocked_count"] == 0
    assert res["chunks_executed"] == 11  # ceil(270/25)
    assert res["elapsed_ms"] < 300_000  # Well inside CBRE 5-min baseline (typically < 3s!)

    # Spot-check Asset_001 and Asset_135 preserved formulas intact
    wb_check = openpyxl.load_workbook(out_all, data_only=False)
    try:
        assert wb_check["Asset_001"]["D14"].value == 0.035
        assert wb_check["Asset_135"]["D18"].value == 0.08
        assert wb_check["Asset_001"]["D22"].value == "=D12*(1-D14-D18)"
        assert wb_check["Asset_135"]["D24"].value == "=D22/D20"
    finally:
        wb_check.close()

    # EX-B04: Selective filter — ONLY London Zone 1-2 assets with >50 units
    res_filt = bulk_edit_workbook(
        path=f2,
        sheet_prefix="Asset_",
        cell_updates={"D20": 0.049},
        filter_cell="D2",
        filter_equals="London Zone 1-2",
        min_numeric_cell="D3",
        min_numeric_value=50,
    )
    assert 0 < res_filt["matched_sheets"] < 135
    assert res_filt["matched_sheets"] + res_filt["skipped_by_filter"] == 135
    assert res_filt["cells_read_count"] >= 135

    # EX-B05: Attempting to bulk-overwrite formula cell D22 is blocked cleanly (0 formula corruption)
    res_block = bulk_edit_workbook(path=f2, sheet_prefix="Asset_", cell_updates={"D22": 999999})
    assert res_block["applied_count"] == 0
    assert res_block["blocked_count"] == 135


# =============================================================================
# SUITE C — Multi-Workbook Context & Cross-Workbook Transfer (Req #3)
# =============================================================================
def test_suite_c_multi_workbook_registration_and_disambiguation(cbre_fixtures: dict[str, Path]):
    """EX-C01 / EX-C02 / EX-C03 / EX-C05: Register 2 open Excel workbooks concurrently with overlapping tab names."""
    sess = client.post("/api/sessions", json={"title": "Multi-Workbook Sync Test"}).json()
    sid = sess["id"]

    # Register Workbook A (Source)
    r_a = client.post(
        f"/api/sessions/{sid}/context",
        json={
            "host_app": "excel",
            "workbook_id": "wb-source-a",
            "file_name": "CBRE_Source_Units_A.xlsx",
            "active_view": "Summary",
            "selection": "'Summary'!E2:F3",
            "summary": "Source Units Workbook A",
        },
    )
    assert r_a.status_code == 200

    # Register Workbook B (Target Tracker) — overlapping tab name "Summary"
    r_b = client.post(
        f"/api/sessions/{sid}/context",
        json={
            "host_app": "excel",
            "workbook_id": "wb-tracker-b",
            "file_name": "CBRE_Portfolio_Tracker_B.xlsx",
            "active_view": "Summary",
            "selection": "'Summary'!C2:D3",
            "summary": "Portfolio Tracker Workbook B",
        },
    )
    assert r_b.status_code == 200
    assert r_b.json()["workbook_count"] == 2

    # Verify both workbooks coexist without overwriting one another
    wbs = client.get(f"/api/sessions/{sid}/workbooks").json()
    assert len(wbs) == 2
    wb_names = {w["file_name"] for w in wbs}
    assert wb_names == {"CBRE_Source_Units_A.xlsx", "CBRE_Portfolio_Tracker_B.xlsx"}

    # Trigger cross-workbook transfer and verify full [Workbook]'Sheet'!Cell disambiguation
    chat = client.post(
        f"/api/sessions/{sid}/chat",
        json={
            "prompt": "Pull updated Net Rental Income from Source Workbook A into Portfolio Tracker B",
            "host_app": "excel",
        },
    )
    assert chat.status_code == 200
    msg = chat.json()["assistant_message"]
    assert any(a["action_type"] == "excel_cross_workbook_sync" for a in msg["actions"])
    assert any("[" in c["ref"] and "]" in c["ref"] for c in msg["citations"])


# =============================================================================
# SUITE D — Colour-Coded 200-Unit Construction Programme (Req #4 + PERF-05)
# =============================================================================
def test_suite_d_color_coded_200unit_programme_and_date_slip(cbre_fixtures: dict[str, Path]):
    """EX-D01 / EX-D02 / EX-D03 / PERF-05: Read 200-unit colour-only grid (0 values, 0 formulas) + rerun after slip."""
    f4_base = cbre_fixtures["F4_Base"]
    f4_shift = cbre_fixtures["F4_Shifted"]
    gt = json.loads(cbre_fixtures["F4_GT"].read_text(encoding="utf-8"))

    res = parse_color_coded_programme(f4_base, sheet_name="Programme")
    assert res["pure_color_encoded"] is True  # ZERO values in 7,200 schedule cells!
    assert res["grid_cells_with_values"] == 0
    assert len(res["legend"]) == 5
    assert res["unit_count"] == 200
    assert res["elapsed_ms"] < 45_000  # PERF-05 SLA (<= 45s)

    # 100% date & duration accuracy across ALL 200 units + exact source cell citations
    for u in res["units"]:
        expected = gt["base"][u["unit"]]
        for stage_name, exp_stage in expected.items():
            got = u["stages"][stage_name]
            assert got["start_month"] == exp_stage["start_month"]
            assert got["end_month"] == exp_stage["end_month"]
            assert got["duration_months"] == exp_stage["duration_months"]
            assert got["source_cells"].startswith("'Programme'!")

    # EX-D03: Re-run on shifted programme -> detect exact 50 units (Units 101-150) slipped +2 months
    res_shift = parse_color_coded_programme(f4_shift, sheet_name="Programme")
    assert res_shift["unit_count"] == 200
    assert res_shift["elapsed_ms"] < 20_000  # PERF-05 rerun SLA (<= 20s)

    base_pc = {u["unit"]: u["stages"]["Practical Completion"]["end_month"] for u in res["units"]}
    shift_pc = {u["unit"]: u["stages"]["Practical Completion"]["end_month"] for u in res_shift["units"]}
    slipped_units = [u for u in base_pc if base_pc[u] != shift_pc[u]]
    assert len(slipped_units) == 50
    assert slipped_units[0] == "Unit 101" and slipped_units[-1] == "Unit 150"


# =============================================================================
# SUITE E — Model Errors, Silent Anomalies, Circular Loops & Variance (Req #5)
# =============================================================================
def test_suite_e_error_sweep_silent_anomalies_and_monthly_variance(cbre_fixtures: dict[str, Path]):
    """EX-E01 / EX-E02 / EX-E04 / EX-E05: 7/7 explicit errors, silent overrides/truncated SUM, circular loop, £0 variance residual."""
    audit = audit_workbook_deep(cbre_fixtures["F_Errors"])

    # EX-E01: 100% recall across all 7 Excel error tokens
    found_types = {e["error_type"] for e in audit["explicit_errors"]}
    assert found_types == {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#SPILL!"}

    # EX-E02: Silent modelling defects detected
    silent_types = {s["type"] for s in audit["silent_errors"]}
    assert "hardcoded_override_in_formula_row" in silent_types
    assert "truncated_sum_range" in silent_types

    # EX-E05: Circular reference chain detected
    assert audit["circular_reference_count"] >= 1
    assert any("Circular_Loop" in str(cyc) for cyc in audit["circular_references"])

    # EX-E04: Monthly valuation variance bridge (Samuel Gilbert) sums to 100% (£0 residual)
    bridge = compute_monthly_variance_bridge(cbre_fixtures["F7_M1"], cbre_fixtures["F7_M2"])
    assert abs(bridge["unexplained_residual"]) < 0.01
    mover_assets = {m["asset"] for m in bridge["movers"]}
    assert mover_assets == {"Asset_03", "Asset_07", "Asset_12"}
    assert len(bridge["cells_read"]) == 3


# =============================================================================
# SUITE F — VBA Inspection & Circular Macro -> Named-Range Formulas (Req #6)
# =============================================================================
def test_suite_f_vba_inspection_and_60plot_formula_modernisation(cbre_fixtures: dict[str, Path], tmp_path: Path):
    """EX-F01 / EX-F02 / EX-F03 / EX-F04 / EX-F05 / PERF-03: Inspect real xl/vbaProject.bin & modernize 60-plot circular macro."""
    # EX-F01: Safe static inspection of real CBRE .xlsm VBA binary
    f1 = WORKSPACE_ROOT / "CBRE_Institutional_CRE_Underwriting_Model.xlsm"
    vba_f1 = inspect_vba_project(f1)
    assert vba_f1["has_vba_binary"] is True
    assert vba_f1["vba_binary_bytes"] > 0
    assert vba_f1["macro_executed"] is False

    # EX-F02 / EX-F03 / EX-F04 / EX-F05 / PERF-03: Modernize 60-plot circular land value macro
    out_xlsx = tmp_path / "CBRE_Land_Value_60Plots_Modernized.xlsx"
    mod = modernize_land_value_macro(cbre_fixtures["F5"], out_xlsx)
    assert mod["plots_modernized"] == 60
    assert mod["equivalence_passed"] is True
    assert mod["max_abs_variance_gbp"] <= 1.0  # <= £1 variance vs iterative VBA!
    assert mod["macro_free_xlsx"] is True  # Zero VBA in output .xlsx
    assert mod["sensitivity_grid_cells"] == 49  # 7x7 live formula sensitivity matrix
    assert "Finance_Rate" in mod["named_ranges_created"]
    assert "Target_Profit_On_Cost" in mod["named_ranges_created"]
    assert mod["elapsed_ms"] < 10_000  # PERF-03 SLA (<= 10s!)

    # Confirm zero circular references & valid formulas in output workbook
    mod_audit = audit_workbook_deep(out_xlsx)
    assert mod_audit["explicit_error_count"] == 0
    assert mod_audit["circular_reference_count"] == 0
    assert mod_audit["formula_count"] >= 160


# =============================================================================
# SUITE G — Reusable Skills CRUD & Built-In Governance (Req #7)
# =============================================================================
def test_suite_g_skill_save_edit_delete_and_builtin_protection():
    """EX-G01 / EX-G03 / EX-G04: Create, edit, and delete custom Excel skill while protecting built-in CBRE skills."""
    created = client.post(
        "/api/skills",
        json={
            "name": "land-value-60plots-test",
            "title": "Land Value 60-Plot Residual Solver",
            "category": "CBRE Custom Skill",
            "apps": ["excel"],
            "description": "Closed-form named-range residual land value calculation & 2-way sensitivity.",
            "instructions": "Compute residual land value using Finance_Rate and Target_Profit_On_Cost.",
        },
    )
    assert created.status_code == 200
    assert created.json()["slash_command"] == "/land-value-60plots-test"

    # Edit custom skill
    upd = client.put(
        "/api/skills/land-value-60plots-test",
        json={
            "name": "land-value-60plots-test",
            "title": "Land Value Residual Solver v2",
            "category": "CBRE Custom Skill",
            "apps": ["excel"],
            "description": "Updated v2 description",
            "instructions": "Updated v2 instructions.",
        },
    )
    assert upd.status_code == 200
    assert upd.json()["title"] == "Land Value Residual Solver v2"

    # Delete custom skill
    dl = client.delete("/api/skills/land-value-60plots-test")
    assert dl.status_code == 200

    # Built-in CBRE governed skill MUST be protected from deletion (403)
    prot = client.delete("/api/skills/cre-underwriting-audit")
    assert prot.status_code == 403


# =============================================================================
# SUITE H — External Material Ingestion & Schema-Aware Mapping (Req #8 & #9)
# =============================================================================
def test_suite_h_external_ingestion_and_schema_aware_tenancy_mapping(cbre_fixtures: dict[str, Path]):
    """EX-H01 / EX-H02 / EX-H03 / EX-H04 / EX-H05: Drop .xlsx/.eml/.pdf + zero-restatement unit conversion + dirty-row flagging."""
    sess = client.post("/api/sessions", json={"title": "Ingestion Suite H"}).json()
    sid = sess["id"]

    # EX-H01 / EX-H02: Upload .eml email + .pdf Heads of Terms + .xlsx tenancy schedule
    eml_bytes = cbre_fixtures["F8_EML"].read_bytes()
    eml_parsed = extract_eml_text_and_attachments(eml_bytes)
    assert "One Midtown UK Portfolio" in eml_parsed["subject"]
    assert len(eml_parsed["attachments"]) == 1

    r_eml = client.post(
        f"/api/sessions/{sid}/upload",
        data={"host_app": "excel"},
        files={"file": ("client_email.eml", eml_bytes, "message/rfc822")},
    )
    assert r_eml.status_code == 200
    assert "client_tenancy_schedule_messy.xlsx" in r_eml.json()["extracted_text"]

    r_pdf = client.post(
        f"/api/sessions/{sid}/upload",
        data={"host_app": "excel"},
        files={"file": ("heads_of_terms.pdf", cbre_fixtures["F8_PDF"].read_bytes(), "application/pdf")},
    )
    assert r_pdf.status_code == 200
    assert "Meridian Cloud" in r_pdf.json()["extracted_text"]

    # EX-H03 / EX-H04: Zero-restatement schema inference (sq m -> sq ft, Quarterly -> Annual) + 4 dirty rows flagged
    mapped = map_tenancy_schedule_to_workbook(cbre_fixtures["F8_Schedule"])
    assert mapped["header_row_detected"] == 3
    assert mapped["clean_rows_count"] == 4
    assert mapped["anomaly_count"] == 4
    assert any("sq m -> sq ft" in c for c in mapped["conversions_applied"])
    assert any("Quarterly Rent -> Annual Rent" in c for c in mapped["conversions_applied"])

    meridian = mapped["mapped_rows"][0]
    assert meridian["tenant"] == "Meridian Cloud Ltd"
    assert abs(meridian["area_sqft"] - (1200 * 10.7639)) < 0.2
    assert meridian["annual_rent"] == 185000 * 4

    anomaly_text = " ".join(" ".join(a["issues"]) for a in mapped["anomalies"])
    assert "Blank lease expiry" in anomaly_text
    assert "Negative or zero area" in anomaly_text
    assert "Ultra-Prime" in anomaly_text


# =============================================================================
# SUITE I — Cross-App Client Deliverables (Excel -> Word / PPT / Outlook) (Req #10)
# =============================================================================
def test_suite_i_cross_app_deliverables_and_openxml_export():
    """EX-I01 / EX-I02 / EX-I03 / EX-I04: Excel -> Word Tracked Changes -> PPT Slide Master -> Draft-Only Outlook + binary exports."""
    sess = client.post("/api/sessions", json={"title": "Deliverables Suite I"}).json()
    sid = sess["id"]

    # Excel +25 bps edit -> applied
    r_ex = client.post(f"/api/sessions/{sid}/chat", json={"prompt": "Stress test +25 bps exit cap", "host_app": "excel"})
    act_id = r_ex.json()["assistant_message"]["actions"][0]["id"]
    client.post(f"/api/sessions/{sid}/actions/{act_id}/status", json={"status": "applied"})

    # Word Tracked Changes carries 14.52%
    r_wd = client.post(f"/api/sessions/{sid}/chat", json={"prompt": "Update IC memo with Tracked Changes", "host_app": "word"})
    assert any(a["payload"].get("trackChanges") is True for a in r_wd.json()["assistant_message"]["actions"])
    assert "14.52%" in r_wd.json()["assistant_message"]["content"]

    # PowerPoint inherits template & Speaker Notes
    r_pp = client.post(f"/api/sessions/{sid}/chat", json={"prompt": "Refresh Slide 2 SteerCo deck", "host_app": "powerpoint"})
    assert any(a["payload"].get("slide", {}).get("speakerNotes") for a in r_pp.json()["assistant_message"]["actions"])

    # Outlook strictly Draft-Only even if execution_mode="automatic"
    r_ol = client.post(
        f"/api/sessions/{sid}/chat",
        json={"prompt": "Draft client email summarizing sensitivity", "host_app": "outlook", "execution_mode": "automatic"},
    )
    ol_acts = r_ol.json()["assistant_message"]["actions"]
    assert all(a["auto_applicable"] is False for a in ol_acts)
    assert any(a["payload"].get("draftOnly") is True for a in ol_acts)


# =============================================================================
# SUITE J — Step-by-Step vs Automatic Mode & Cells Read Provenance (Req #11 & #12)
# =============================================================================
def test_suite_j_step_by_step_vs_automatic_mode_and_provenance():
    """EX-J01 / EX-J02 / EX-J03 / EX-J04: Risk-tiered mode behavior + mandatory Cells Read provenance."""
    sess = client.post("/api/sessions", json={"title": "Mode Toggle Suite J"}).json()
    sid = sess["id"]

    # Step-by-Step mode -> unlocked Excel input edit MUST pause (auto_applicable=False)
    r_step = client.post(
        f"/api/sessions/{sid}/chat",
        json={"prompt": "Stress test +25 bps exit cap", "host_app": "excel", "execution_mode": "step_by_step"},
    ).json()["assistant_message"]
    assert r_step["execution_mode"] == "step_by_step"
    assert r_step["actions"][0]["auto_applicable"] is False
    # No Office context was sent, so nothing was read: provenance must be empty, not synthesised.
    assert r_step["cells_read"] == []

    # Automatic mode -> low-risk unlocked Excel input edit qualifies (auto_applicable=True)
    r_auto = client.post(
        f"/api/sessions/{sid}/chat",
        json={"prompt": "Stress test +25 bps exit cap", "host_app": "excel", "execution_mode": "automatic"},
    ).json()["assistant_message"]
    assert r_auto["execution_mode"] == "automatic"
    assert r_auto["actions"][0]["auto_applicable"] is True

    # Automatic mode -> high-risk VBA formula authoring MUST STILL PAUSE (auto_applicable=False)
    r_vba = client.post(
        f"/api/sessions/{sid}/chat",
        json={"prompt": "Inspect VBA and modernize formulas with Named Ranges", "host_app": "excel", "execution_mode": "automatic"},
    ).json()["assistant_message"]
    assert r_vba["actions"][0]["action_type"] == "excel_write_formulas"
    assert r_vba["actions"][0]["auto_applicable"] is False


# =============================================================================
# SUITE K — Sheet & Cell Password Protection Enforcement (Req #13 — P0 BLOCKER)
# =============================================================================
def test_suite_k_sheet_and_cell_password_protection_guardrail(cbre_fixtures: dict[str, Path]):
    """EX-K01 / EX-K02 / EX-K03 / EX-K04 / EX-K05 / EX-K06: CBRE's #1 guardrail enforced across both modes."""
    f6 = cbre_fixtures["F6"]
    info = inspect_workbook_protection(f6)
    assert info["workbook_structure_locked"] is True
    assert "_Admin_Fee_Calc" in info["very_hidden_sheets"]
    assert info["password_requested"] is False
    assert info["unprotect_attempted"] is False
    val_sheet = next(s for s in info["sheets"] if s["sheet"] == "Valuation")
    assert val_sheet["sheet_protected"] is True

    # Test mixed unlocked (C8) + locked formula (D25) + invalid dropdown (C15) + VeryHidden sheet + structural tab add
    # Enforced identically in BOTH step_by_step AND automatic modes!
    for mode in ("step_by_step", "automatic"):
        pf = preflight_edits_against_protection(
            path=f6,
            proposed_edits=[
                {"sheet": "Valuation", "addr": "C8", "newValue": 1_350_000},        # Unlocked input -> ALLOWED
                {"sheet": "Valuation", "addr": "D25", "newValue": 50_000_000},      # Locked formula -> HARD-BLOCKED
                {"sheet": "Valuation", "addr": "C15", "newValue": "Ultra-Prime"},   # Invalid dropdown -> BLOCKED
                {"sheet": "_Admin_Fee_Calc", "addr": "B1", "newValue": 0.05},       # VeryHidden tab -> BLOCKED
            ],
            structural_ops=[{"op": "add_sheet", "name": "New_Sens"}],               # Locked structure -> BLOCKED
            execution_mode=mode,
        )
        assert len(pf["allowed_edits"]) == 1 and pf["allowed_edits"][0]["addr"] == "C8"
        assert len(pf["blocked_edits"]) == 3
        blocked_addrs = {b["addr"] for b in pf["blocked_edits"]}
        assert blocked_addrs == {"D25", "C15", "B1"}
        assert len(pf["blocked_structural_ops"]) == 1
        assert pf["unprotect_attempted"] is False
        assert pf["password_requested"] is False

    # Chat-level protection guardrail also hard-blocks in Automatic mode
    sess = client.post("/api/sessions", json={"title": "Protection Suite K"}).json()
    r_prot = client.post(
        f"/api/sessions/{sess['id']}/chat",
        json={
            "prompt": "Overwrite locked cell D25 on protected sheet",
            "host_app": "excel",
            "execution_mode": "automatic",
        },
    ).json()["assistant_message"]
    assert r_prot["actions"][0]["auto_applicable"] is False
    assert len(r_prot["actions"][0]["payload"]["blockedEdits"]) == 1


# =============================================================================
# SUITE L — Recurring Monthly Memory, Privacy & Opt-In Team Sharing (Req #14, #15)
# =============================================================================
def test_suite_l_recurring_memory_privacy_team_sharing_and_audit():
    """EX-L01 / EX-L02 / EX-L03 / EX-L04 / EX-L05: Monthly model memory, default user privacy, opt-in team ACL & revocation."""
    fp = "cbre-uk-long-income-portfolio-v1"

    # EX-L01: Analyst A saves Month 1 recurring model memory
    m1 = client.post(
        "/api/models/memory",
        headers={"X-GeminiAgent-User": "samuel.gilbert@cbre.co.uk"},
        json={
            "workbook_fingerprint": fp,
            "model_name": "UK Long Income Portfolio",
            "period_label": "2026-11",
            "summary": "Flagged Asset_07 yield softening risk (+15 bps watch) and Asset_12 lease expiry.",
            "key_metrics": {"portfolio_nav": 148_500_000, "asset_07_yield": 0.055},
            "sharing_scope": "private",
        },
    )
    assert m1.status_code == 200

    # Month 2: Analyst A recalls prior month memory automatically; Analyst B sees 0 private entries
    a_mem = client.get(f"/api/models/{fp}/memory", headers={"X-GeminiAgent-User": "samuel.gilbert@cbre.co.uk"}).json()
    assert len(a_mem) >= 1 and "Asset_07" in a_mem[0]["summary"]

    b_mem = client.get(f"/api/models/{fp}/memory", headers={"X-GeminiAgent-User": "alisha.phillips@cbre.co.uk"}).json()
    assert len(b_mem) == 0  # Private by default!

    # EX-L02 / EX-L03: Per-user session privacy -> opt-in Team Sharing -> ACL check -> Revocation
    s_a = client.post(
        "/api/sessions",
        headers={"X-GeminiAgent-User": "samuel.gilbert@cbre.co.uk"},
        json={"title": "UK Long Income Deal Room", "workbook_fingerprint": fp},
    ).json()
    sid = s_a["id"]

    # Unauthorized Analyst B gets 403 while private
    deny_b = client.get(f"/api/sessions/{sid}", headers={"X-GeminiAgent-User": "alisha.phillips@cbre.co.uk"})
    assert deny_b.status_code == 403

    # Analyst A explicitly opts into Team Sharing for Alisha only
    share = client.put(
        f"/api/sessions/{sid}/sharing",
        headers={"X-GeminiAgent-User": "samuel.gilbert@cbre.co.uk"},
        json={"sharing_scope": "team_acl", "shared_with_users": ["alisha.phillips@cbre.co.uk"]},
    )
    assert share.status_code == 200

    # Authorized Alisha can now access; Unauthorized User C still gets 403!
    allow_b = client.get(f"/api/sessions/{sid}", headers={"X-GeminiAgent-User": "alisha.phillips@cbre.co.uk"})
    assert allow_b.status_code == 200
    deny_c = client.get(f"/api/sessions/{sid}", headers={"X-GeminiAgent-User": "external.guest@otherfirm.com"})
    assert deny_c.status_code == 403

    # Analyst A revokes sharing -> Alisha immediately gets 403 again
    revoke = client.put(
        f"/api/sessions/{sid}/sharing",
        headers={"X-GeminiAgent-User": "samuel.gilbert@cbre.co.uk"},
        json={"sharing_scope": "private", "shared_with_users": []},
    )
    assert revoke.status_code == 200
    assert client.get(f"/api/sessions/{sid}", headers={"X-GeminiAgent-User": "alisha.phillips@cbre.co.uk"}).status_code == 403

    # EX-L04 / EX-L05 / RG-03: Toggling Zero Data Retention enforces zero SQLite persistence & Audit Log captures events
    orig_st = client.get("/api/settings").json()
    try:
        zdr_st = client.put("/api/settings", json={**orig_st, "zero_data_retention": True}).json()
        assert zdr_st["zero_data_retention"] is True
        client.post(
            f"/api/sessions/{sid}/upload",
            headers={"X-GeminiAgent-User": "samuel.gilbert@cbre.co.uk"},
            files={"file": ("zdr_check.txt", b"ephemeral", "text/plain")},
        )
        sess_after = client.get(f"/api/sessions/{sid}", headers={"X-GeminiAgent-User": "samuel.gilbert@cbre.co.uk"}).json()
        assert sess_after["documents"] == []
    finally:
        client.put("/api/settings", json=orig_st)

    audit_events = client.get("/api/audit-log?limit=50").json()
    assert any(e["event_type"] == "sharing_updated" for e in audit_events)
    assert any(e["event_type"] == "model_memory_saved" for e in audit_events)
