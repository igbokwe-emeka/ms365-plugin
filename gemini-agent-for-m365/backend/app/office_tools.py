from __future__ import annotations

import logging
from typing import Any, Awaitable, Callable

from .models import CellReadProvenance, OfficeContextSnapshot

logger = logging.getLogger(__name__)

MAX_TOOL_STEPS = 5

# Tool schemas exposed to Gemini function calling (google-genai FunctionDeclaration format)
OFFICE_TOOL_SPECS: list[dict[str, Any]] = [
    {
        "name": "list_sheets",
        "description": "List all worksheet names, visibility (visible/hidden/veryHidden), and protection status in the open Excel workbook.",
        "parameters": {
            "type": "OBJECT",
            "properties": {},
        },
    },
    {
        "name": "read_range",
        "description": "Read values, formulas, number formats, and cell lock states from a specific sheet and A1 range (e.g. 'Assumptions!A1:F20') in the open Excel workbook.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "sheet": {"type": "STRING", "description": "Worksheet name (e.g. 'Assumptions_Scenarios')."},
                "range_address": {"type": "STRING", "description": "A1 range address (e.g. 'A1:F20' or 'E19')."},
            },
            "required": ["sheet", "range_address"],
        },
    },
    {
        "name": "get_formulas",
        "description": "Retrieve all formula cells (address, formula string, and cached value) within a sheet and A1 range.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "sheet": {"type": "STRING", "description": "Worksheet name."},
                "range_address": {"type": "STRING", "description": "A1 range address to scan for formulas."},
            },
            "required": ["sheet", "range_address"],
        },
    },
    {
        "name": "preflight_protection",
        "description": "Pre-flight check worksheet protection, cell lock states, and Excel Data Validation rules on target cells BEFORE proposing edits.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "sheet": {"type": "STRING", "description": "Worksheet name."},
                "addresses": {
                    "type": "ARRAY",
                    "items": {"type": "STRING"},
                    "description": "List of cell addresses (e.g. ['E19', 'D25']) to pre-flight before editing.",
                },
            },
            "required": ["sheet", "addresses"],
        },
    },
    {
        "name": "read_slide",
        "description": "Read the text shapes and layout details of a specific slide (1-based index) in the open PowerPoint deck.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "slide_index": {"type": "INTEGER", "description": "1-based slide index to read."},
            },
            "required": ["slide_index"],
        },
    },
    {
        "name": "read_doc_section",
        "description": "Search or read paragraphs and reviewer comments from the open Word document.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "query": {"type": "STRING", "description": "Optional heading or search phrase to focus on."},
            },
        },
    },
    {
        "name": "read_mail_item",
        "description": "Read the active email subject, sender, recipients, and body in Outlook.",
        "parameters": {
            "type": "OBJECT",
            "properties": {},
        },
    },
]

LiveToolCaller = Callable[[str, str, dict[str, Any]], Awaitable[dict[str, Any] | None]]


def _fallback_snapshot_tool(
    tool_name: str,
    args: dict[str, Any],
    active_context: OfficeContextSnapshot | None,
    all_snapshots: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    """Serve bounded read-only tool requests from the latest synced context snapshot when no live WS taskpane is attached."""
    excel_data = (active_context.data if active_context and active_context.host_app == "excel" else None) or (
        all_snapshots.get("excel", {}).get("data") or {}
    )
    if tool_name == "list_sheets":
        return {
            "ok": True,
            "source": "synced_snapshot",
            "sheets": [
                {
                    "name": s,
                    "visibility": "veryHidden" if s in (excel_data.get("veryHiddenSheets") or []) else "visible",
                    "protected": bool(excel_data.get("activeSheetProtected")) if s == excel_data.get("activeSheet") else None,
                }
                for s in (excel_data.get("sheetNames") or [])
            ],
        }
    if tool_name in ("read_range", "get_formulas"):
        return {
            "ok": True,
            "source": "synced_snapshot",
            "sheet": args.get("sheet") or excel_data.get("activeSheet", ""),
            "range_address": args.get("range_address") or excel_data.get("selectedAddress", ""),
            "selectionGrid": excel_data.get("selectionGrid"),
            "usedRange": excel_data.get("usedRange"),
        }
    if tool_name == "preflight_protection":
        sheet = str(args.get("sheet") or "")
        addresses = list(args.get("addresses") or [])
        protected = bool(excel_data.get("activeSheetProtected")) if sheet == excel_data.get("activeSheet") else False
        return {
            "ok": True,
            "source": "synced_snapshot",
            "sheet": sheet,
            "sheetProtected": protected,
            "cells": [{"addr": a, "locked": None, "canEdit": not protected} for a in addresses],
        }
    if tool_name == "read_slide":
        ppt_data = (active_context.data if active_context and active_context.host_app == "powerpoint" else None) or (
            all_snapshots.get("powerpoint", {}).get("data") or {}
        )
        slides = ppt_data.get("slides") or []
        idx = int(args.get("slide_index") or 1)
        match = next((s for s in slides if s.get("index") == idx), None)
        return {"ok": True, "source": "synced_snapshot", "slide": match, "slideCount": ppt_data.get("slideCount", len(slides))}
    if tool_name == "read_doc_section":
        wd_data = (active_context.data if active_context and active_context.host_app == "word" else None) or (
            all_snapshots.get("word", {}).get("data") or {}
        )
        return {
            "ok": True,
            "source": "synced_snapshot",
            "excerpt": wd_data.get("excerpt", ""),
            "comments": wd_data.get("comments", []),
        }
    if tool_name == "read_mail_item":
        ol_data = (active_context.data if active_context and active_context.host_app == "outlook" else None) or (
            all_snapshots.get("outlook", {}).get("data") or {}
        )
        return {"ok": True, "source": "synced_snapshot", **ol_data}
    return {"ok": False, "error": f"Unknown tool: {tool_name}"}


class ToolExecutionRecorder:
    """Dispatches Office tool calls (live WS first, snapshot fallback) and logs verified cells_read provenance."""

    def __init__(
        self,
        session_id: str,
        live_caller: LiveToolCaller | None,
        active_context: OfficeContextSnapshot | None,
        all_snapshots: dict[str, dict[str, Any]],
    ) -> None:
        self.session_id = session_id
        self.live_caller = live_caller
        self.active_context = active_context
        self.all_snapshots = all_snapshots
        self.cells_read: list[CellReadProvenance] = []
        self.trace: list[dict[str, str]] = []

    async def execute(self, tool_name: str, args: dict[str, Any]) -> dict[str, Any]:
        result: dict[str, Any] | None = None
        source = "live_office_ws"
        if self.live_caller is not None:
            try:
                result = await self.live_caller(self.session_id, tool_name, args)
            except Exception as exc:
                logger.debug("Live WS tool %s failed, falling back to snapshot: %s", tool_name, exc)
                result = None

        if result is None:
            source = "synced_snapshot"
            result = _fallback_snapshot_tool(tool_name, args, self.active_context, self.all_snapshots)

        self.trace.append(
            {
                "stage": f"Tool {len(self.trace) + 1}",
                "label": f"{tool_name} ({source})",
                "status": "done" if result.get("ok", True) else "skipped",
                "detail": str(args)[:220],
            }
        )

        # Record real verified cell provenance for Excel read/preflight tools
        if tool_name in ("read_range", "get_formulas", "preflight_protection") and result.get("ok", True):
            sheet = str(args.get("sheet") or result.get("sheet") or "")
            if tool_name == "preflight_protection":
                addrs = ", ".join(str(a) for a in (args.get("addresses") or []))
                ref = f"'{sheet}'!{addrs}" if sheet else addrs
            else:
                rng = str(args.get("range_address") or result.get("range_address") or "")
                ref = f"'{sheet}'!{rng}" if sheet and "!" not in rng else rng
            if ref:
                wb_name = self.active_context.file_name if self.active_context else ""
                self.cells_read.append(
                    CellReadProvenance(
                        workbook=wb_name,
                        sheet=sheet,
                        ref=ref,
                        purpose=f"Verified via {tool_name} ({source})",
                        snippet=str(result.get("values") or result.get("formulas") or result.get("cells") or "")[:140],
                    )
                )
        return result
