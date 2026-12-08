from __future__ import annotations

import logging
import re
from typing import Any, Awaitable, Callable

from .models import CellReadProvenance, OfficeContextSnapshot

logger = logging.getLogger(__name__)

MAX_TOOL_STEPS = 12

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
    {
        "name": "search_workbook",
        "description": "Search across visible sheets of the open Excel workbook for cells matching a label, value, or formula substring.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "query": {"type": "STRING", "description": "Case-insensitive text, value, or formula substring to search for."},
                "max_results": {"type": "INTEGER", "description": "Maximum matching cells to return (default 25, max 50)."},
            },
            "required": ["query"],
        },
    },
    {
        "name": "list_named_ranges_and_tables",
        "description": "List all Named Ranges and structured Excel Tables (with header names and addresses) in the open workbook.",
        "parameters": {
            "type": "OBJECT",
            "properties": {},
        },
    },
    {
        "name": "trace_precedents",
        "description": "Trace precedent cell and Named Range chains (up to 3 hops) for a formula cell in Excel.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "sheet": {"type": "STRING", "description": "Worksheet name."},
                "addr": {"type": "STRING", "description": "Single cell address (e.g. 'E24')."},
                "depth": {"type": "INTEGER", "description": "Number of precedent hops to walk (1-3, default 2)."},
            },
            "required": ["sheet", "addr"],
        },
    },
    {
        "name": "trace_dependents",
        "description": "Find all cells across the workbook whose formulas directly depend on the specified cell.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "sheet": {"type": "STRING", "description": "Worksheet name."},
                "addr": {"type": "STRING", "description": "Single cell address (e.g. 'B5')."},
            },
            "required": ["sheet", "addr"],
        },
    },
    {
        "name": "read_color_grid",
        "description": "Read cell background RGB fill colours and values from a sheet range (for colour-coded construction programmes or heatmaps where formatting encodes data).",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "sheet": {"type": "STRING", "description": "Worksheet name."},
                "range_address": {"type": "STRING", "description": "A1 range address (e.g. 'A8:AK50')."},
            },
            "required": ["sheet", "range_address"],
        },
    },
    {
        "name": "search_mailbox",
        "description": "Search Outlook mailbox via browser-side Microsoft Graph (Mail.ReadWrite). Capped at 25 emails per call unless approved.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "query": {"type": "STRING", "description": "Keyword or KQL search string."},
                "top": {"type": "INTEGER", "description": "Max emails to return (1-25)."},
            },
            "required": ["query"],
        },
    },
    {
        "name": "read_mail_thread",
        "description": "Read all messages in the active Outlook conversation thread via browser-side Microsoft Graph with per-email citations.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "conversation_id": {"type": "STRING", "description": "Optional conversationId; defaults to the active email's thread."},
            },
        },
    },
    {
        "name": "find_meeting_times",
        "description": "Query attendee free/busy availability via browser-side Microsoft Graph (Calendars.Read) to propose open meeting slots.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "attendees": {"type": "ARRAY", "items": {"type": "STRING"}, "description": "Attendee email addresses."},
                "duration_minutes": {"type": "INTEGER", "description": "Meeting length in minutes (default 30)."},
                "start_iso": {"type": "STRING", "description": "Search window start (ISO-8601)."},
                "end_iso": {"type": "STRING", "description": "Search window end (ISO-8601)."},
            },
            "required": ["attendees"],
        },
    },
    {
        "name": "read_mail_attachments",
        "description": "List and extract text from .docx/.xlsx attachments on the active Outlook message via browser-side Microsoft Graph.",
        "parameters": {
            "type": "OBJECT",
            "properties": {
                "message_id": {"type": "STRING", "description": "Optional Graph messageId; defaults to active email."},
            },
        },
    },
]

LiveToolCaller = Callable[[str, str, dict[str, Any]], Awaitable[dict[str, Any] | None]]

# Which host app's task pane can execute each tool. Used to route live tool calls.
TOOL_HOSTS: dict[str, str] = {
    "list_sheets": "excel",
    "read_range": "excel",
    "get_formulas": "excel",
    "preflight_protection": "excel",
    "search_workbook": "excel",
    "list_named_ranges_and_tables": "excel",
    "trace_precedents": "excel",
    "trace_dependents": "excel",
    "read_color_grid": "excel",
    "read_slide": "powerpoint",
    "read_doc_section": "word",
    "read_mail_item": "outlook",
    "search_mailbox": "outlook",
    "read_mail_thread": "outlook",
    "find_meeting_times": "outlook",
    "read_mail_attachments": "outlook",
}

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d+)$")


def _col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def _num_to_col(n: int) -> str:
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def parse_a1(address: str) -> tuple[str, int, int, int, int] | None:
    """Parse "Sheet!A1:B2", "'My Sheet'!B3" or "A1:B2" into (sheet, row1, col1, row2, col2); 1-based, inclusive."""
    addr = (address or "").strip()
    sheet = ""
    if "!" in addr:
        sheet, addr = addr.rsplit("!", 1)
        sheet = sheet.strip()
        if sheet.startswith("'") and sheet.endswith("'"):
            sheet = sheet[1:-1].replace("''", "'")
    parts = addr.split(":")
    if len(parts) not in (1, 2):
        return None
    cells = []
    for p in parts:
        m = _CELL_RE.match(p.strip())
        if not m:
            return None
        cells.append((int(m.group(2)), _col_to_num(m.group(1))))
    (r1, c1), (r2, c2) = cells[0], cells[-1]
    return sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def _sub_grid(
    grid: dict[str, Any] | None, snapshot_sheet: str, req_sheet: str, req_range: str, address_key: str
) -> dict[str, Any] | None:
    """Return the requested sub-range from a snapshot grid, or None if the snapshot does not cover it."""
    if not grid:
        return None
    src = parse_a1(str(grid.get(address_key) or ""))
    req = parse_a1(req_range)
    if not src or not req:
        return None
    src_sheet = src[0] or snapshot_sheet
    want_sheet = req[0] or req_sheet or snapshot_sheet
    if not want_sheet or src_sheet != want_sheet:
        return None
    _, sr1, sc1, sr2, sc2 = src
    _, rr1, rc1, rr2, rc2 = req
    if not (sr1 <= rr1 and rr2 <= sr2 and sc1 <= rc1 and rc2 <= sc2):
        return None
    r0, c0 = rr1 - sr1, rc1 - sc1
    nrows, ncols = rr2 - rr1 + 1, rc2 - rc1 + 1
    values_key = "values" if "values" in grid else "previewValues"
    formulas_key = "formulas" if "formulas" in grid else "previewFormulas"

    def cut(rows: Any) -> list[list[Any]] | None:
        if not isinstance(rows, list):
            return None
        out = [list(r[c0 : c0 + ncols]) if isinstance(r, list) else [] for r in rows[r0 : r0 + nrows]]
        # The snapshot grid is itself truncated; refuse if it does not actually contain every cell.
        if len(out) != nrows or any(len(r) != ncols for r in out):
            return None
        return out

    values = cut(grid.get(values_key))
    if values is None:
        return None
    exact = f"'{want_sheet}'!{_num_to_col(rc1)}{rr1}" + (
        f":{_num_to_col(rc2)}{rr2}" if (nrows, ncols) != (1, 1) else ""
    )
    return {"sheet": want_sheet, "range_address": exact, "values": values, "formulas": cut(grid.get(formulas_key))}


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
        # Answer only when the synced snapshot really contains the requested cells; never substitute
        # a different range for the one asked for.
        active_sheet = str(excel_data.get("activeSheet") or "")
        req_sheet = str(args.get("sheet") or "")
        req_range = str(args.get("range_address") or "")
        hit = _sub_grid(excel_data.get("selectionGrid"), active_sheet, req_sheet, req_range, "address") or _sub_grid(
            excel_data.get("usedRange"), active_sheet, req_sheet, req_range, "previewAddress"
        )
        if hit is None:
            return {
                "ok": False,
                "source": "synced_snapshot",
                "error": (
                    f"Range {req_sheet + '!' if req_sheet else ''}{req_range} is not available: no live Excel task pane "
                    "is connected and the last synced snapshot does not contain those cells. Do not guess its contents."
                ),
            }
        return {"ok": True, "source": "synced_snapshot", **hit}
    if tool_name == "preflight_protection":
        sheet = str(args.get("sheet") or "")
        addresses = list(args.get("addresses") or [])
        # Protection is only known for the active sheet; lock state per cell is unknown offline.
        known = bool(sheet) and sheet == excel_data.get("activeSheet")
        protected = bool(excel_data.get("activeSheetProtected")) if known else None
        return {
            "ok": True,
            "source": "synced_snapshot",
            "sheet": sheet,
            "sheetProtected": protected,
            "note": "Offline snapshot: cell lock state unknown. The add-in re-checks protection before any write.",
            "cells": [{"addr": a, "locked": None, "canEdit": None} for a in addresses],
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
        allowed_hosts: set[str] | None = None,
        on_progress: Callable[[dict[str, Any]], None] | None = None,
    ) -> None:
        self.session_id = session_id
        self.live_caller = live_caller
        self.active_context = active_context
        self.all_snapshots = all_snapshots
        self.allowed_hosts = allowed_hosts
        self.on_progress = on_progress
        self.cells_read: list[CellReadProvenance] = []
        self.trace: list[dict[str, str]] = []

    async def execute(self, tool_name: str, args: dict[str, Any]) -> dict[str, Any]:
        target_host = TOOL_HOSTS.get(tool_name)
        if self.allowed_hosts is not None and target_host and target_host not in self.allowed_hosts:
            blocked = {
                "ok": False,
                "error": f"Cross-app tool '{tool_name}' ({target_host}) is disabled by administrator policy (allow_cross_app=false).",
            }
            self.trace.append(
                {
                    "stage": f"Tool {len(self.trace) + 1}",
                    "label": f"{tool_name} (blocked by policy)",
                    "status": "skipped",
                    "detail": str(args)[:220],
                }
            )
            return blocked

        if self.on_progress is not None:
            try:
                self.on_progress({"stage": "tool_call", "tool": tool_name, "args": args})
            except Exception:
                pass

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

        # Record provenance from what was actually returned (result), never from what was requested (args).
        if result.get("ok") is True:
            ref = ""
            sheet = str(result.get("sheet") or "")
            if tool_name in ("read_range", "get_formulas", "read_color_grid"):
                rng = str(result.get("range_address") or args.get("range_address") or "")
                ref = rng if "!" in rng or not sheet else f"'{sheet}'!{rng}"
            elif tool_name in ("trace_precedents", "trace_dependents"):
                c_addr = str(result.get("addr") or args.get("addr") or "")
                ref = c_addr if "!" in c_addr or not sheet else f"'{sheet}'!{c_addr}"
            elif tool_name == "preflight_protection" and source == "live_office_ws":
                cells = result.get("cells") or []
                addrs = ", ".join(str(c.get("addr")) for c in cells if isinstance(c, dict))
                ref = f"'{sheet}'!{addrs}" if sheet and addrs else ""
            if ref:
                label = "live Office.js read" if source == "live_office_ws" else "last synced snapshot (may be stale)"
                wb_name = self.active_context.file_name if self.active_context else ""
                self.cells_read.append(
                    CellReadProvenance(
                        workbook=wb_name,
                        sheet=sheet,
                        ref=ref,
                        purpose=f"{tool_name} via {label}",
                        snippet=str(result.get("values") or result.get("formulas") or result.get("cells") or "")[:140],
                    )
                )
        return result
