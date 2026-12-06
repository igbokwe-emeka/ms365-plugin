from __future__ import annotations

import json
import os
import re
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import openpyxl
import pytest

from app.gemini_agent_engine import run_genai_tool_loop
from app.models import OfficeContextSnapshot
from app.office_tools import ToolExecutionRecorder


def _build_unseen_workbook(path: Path) -> dict[str, Any]:
    """Generate a brand-new, unseen financial workbook with live formulas and a protected summary sheet."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Underwriting"
    ws["A1"] = "Asset"
    ws["B1"] = "Northgate Logistics Park"
    ws["A2"] = "Purchase Price"
    ws["B2"] = 84500000
    ws["A3"] = "Year 1 NOI"
    ws["B3"] = 5746000
    ws["A4"] = "Going-In Cap Rate"
    ws["B4"] = "=B3/B2"
    ws["A5"] = "Annual Debt Service"
    ws["B5"] = 3650000
    ws["A6"] = "Year 1 DSCR"
    ws["B6"] = "=B3/B5"

    # Unlock B2, B3, B5; keep formula cells B4, B6 locked; protect sheet
    for coord in ("B2", "B3", "B5"):
        ws[coord].protection = openpyxl.styles.Protection(locked=False)
    for coord in ("B4", "B6"):
        ws[coord].protection = openpyxl.styles.Protection(locked=True)
    ws.protection.sheet = True

    wb.save(path)
    wb.close()
    return {
        "sheet": "Underwriting",
        "asset": "Northgate Logistics Park",
        "purchase_price": 84500000,
        "year1_noi": 5746000,
        "going_in_cap_rate": 5746000 / 84500000,
        "debt_service": 3650000,
        "dscr": 5746000 / 3650000,
    }


def _make_openpyxl_live_caller(wb_path: Path):
    """Simulate a live Office.js WebSocket taskpane backed by the generated unseen workbook."""

    async def _caller(_session_id: str, tool_name: str, args: dict[str, Any]) -> dict[str, Any]:
        wb = openpyxl.load_workbook(wb_path, data_only=False)
        try:
            if tool_name == "list_sheets":
                return {
                    "ok": True,
                    "sheets": [
                        {"name": s, "visibility": wb[s].sheet_state, "protected": bool(wb[s].protection.sheet)}
                        for s in wb.sheetnames
                    ],
                }
            if tool_name == "read_range":
                ws = wb[args["sheet"]]
                rng = ws[args["range_address"]]
                rows = rng if isinstance(rng, tuple) else ((rng,),)
                if rows and not isinstance(rows[0], tuple):
                    rows = (rows,)
                values = [[c.value for c in row] for row in rows]
                return {"ok": True, "sheet": ws.title, "range_address": args["range_address"], "values": values}
            if tool_name == "preflight_protection":
                ws = wb[args["sheet"]]
                protected = bool(ws.protection.sheet)
                cells = []
                for addr in args.get("addresses", []):
                    c = ws[addr]
                    locked = bool(c.protection.locked) if c.protection is not None else True
                    is_f = isinstance(c.value, str) and c.value.startswith("=")
                    cells.append({"addr": addr, "locked": locked, "isFormula": is_f, "canEdit": not (protected and locked) and not is_f})
                return {"ok": True, "sheet": ws.title, "sheetProtected": protected, "cells": cells}
            return {"ok": False, "error": f"Unsupported tool {tool_name}"}
        finally:
            wb.close()

    return _caller


@pytest.mark.anyio
async def test_multi_step_tool_loop_reads_unseen_workbook_and_records_verified_provenance(tmp_path: Path) -> None:
    """Verify plan -> read -> preflight -> propose loop logs real tool-verified cells_read provenance."""
    wb_path = tmp_path / "Northgate_Logistics_Park.xlsx"
    truth = _build_unseen_workbook(wb_path)

    # Deterministic 3-step fake Gemini client simulating function calling
    class FakeModels:
        def __init__(self) -> None:
            self.step = 0

        def generate_content(self, *, model: str, contents: Any, config: Any) -> Any:
            self.step += 1
            if self.step == 1:
                return SimpleNamespace(
                    function_calls=[
                        SimpleNamespace(name="list_sheets", args={}),
                        SimpleNamespace(name="read_range", args={"sheet": "Underwriting", "range_address": "A1:B6"}),
                    ],
                    candidates=[],
                    text="",
                )
            if self.step == 2:
                return SimpleNamespace(
                    function_calls=[
                        SimpleNamespace(
                            name="preflight_protection",
                            args={"sheet": "Underwriting", "addresses": ["B2", "B4"]},
                        )
                    ],
                    candidates=[],
                    text="",
                )
            final_json = {
                "content": f"{truth['asset']} purchase price is $84,500,000 ('Underwriting'!B2) with Year 1 NOI $5,746,000 ('Underwriting'!B3). Cell B4 is a locked formula cell.",
                "citations": [
                    {"label": "Purchase Price", "app": "excel", "ref": "'Underwriting'!B2", "snippet": "84500000"},
                    {"label": "Going-In Cap Rate", "app": "excel", "ref": "'Underwriting'!B4", "snippet": "=B3/B2"},
                ],
                "actions": [],
            }
            return SimpleNamespace(function_calls=[], candidates=[], text=json.dumps(final_json))

    fake_client = SimpleNamespace(models=FakeModels())
    snap = OfficeContextSnapshot(
        host_app="excel",
        file_name=wb_path.name,
        active_view="Underwriting",
        selection="A1",
        summary="Unseen workbook",
    )
    recorder = ToolExecutionRecorder(
        session_id="eval-session",
        live_caller=_make_openpyxl_live_caller(wb_path),
        active_context=snap,
        all_snapshots={},
    )

    result = await run_genai_tool_loop(fake_client, "gemini-2.5-pro", "Inspect Northgate Logistics Park", recorder)
    assert result is not None
    assert "Northgate Logistics Park" in result["content"]
    # Verify real tool calls were executed and recorded in cells_read provenance
    assert len(recorder.trace) == 3
    assert any(cr.ref == "'Underwriting'!A1:B6" and "read_range" in cr.purpose for cr in recorder.cells_read)
    assert any("preflight_protection" in cr.purpose for cr in recorder.cells_read)


@pytest.mark.anyio
@pytest.mark.skipif(
    not (os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_CLOUD_PROJECT")),
    reason="Set GEMINI_API_KEY or GOOGLE_CLOUD_PROJECT to run live unseen-workbook evaluation.",
)
async def test_live_provider_unseen_workbook_citations_match_cells(tmp_path: Path) -> None:
    """Live evaluation (Section 5 #9): run real Gemini against an unseen workbook and verify cited cells exist."""
    from google import genai

    wb_path = tmp_path / "Northgate_Logistics_Park.xlsx"
    truth = _build_unseen_workbook(wb_path)
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    project = os.environ.get("GOOGLE_CLOUD_PROJECT", "").strip()
    client = genai.Client(api_key=api_key) if api_key else genai.Client(vertexai=True, project=project, location=os.environ.get("GOOGLE_CLOUD_LOCATION", "us-central1"))
    model = os.environ.get("GEMINI_AGENT_MODEL", "gemini-2.5-flash")

    snap = OfficeContextSnapshot(
        host_app="excel",
        file_name=wb_path.name,
        active_view="Underwriting",
        selection="A1",
        summary="Use your Excel read tools to inspect this workbook.",
    )
    recorder = ToolExecutionRecorder(
        session_id="live-eval-session",
        live_caller=_make_openpyxl_live_caller(wb_path),
        active_context=snap,
        all_snapshots={},
    )
    result = await run_genai_tool_loop(
        client,
        model,
        "Read the Underwriting sheet using your tools, state the Asset name, Purchase Price, and Year 1 NOI, and cite the exact cells.",
        recorder,
    )
    assert result is not None
    assert truth["asset"] in result.get("content", "")
    assert len(recorder.cells_read) >= 1

    # Assert every cited Excel cell actually exists in the workbook
    wb = openpyxl.load_workbook(wb_path, data_only=False)
    try:
        for cit in result.get("citations", []):
            ref = str(cit.get("ref", ""))
            m = re.match(r"^(?:'([^']+)'|([^!]+))!([A-Z]+\d+)$", ref)
            if m:
                sname = m.group(1) or m.group(2)
                addr = m.group(3)
                assert sname in wb.sheetnames, f"Cited non-existent sheet: {sname}"
                assert wb[sname][addr].value is not None, f"Cited empty cell: {ref}"
    finally:
        wb.close()
