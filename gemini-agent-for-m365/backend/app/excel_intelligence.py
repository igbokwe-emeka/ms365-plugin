from __future__ import annotations

import email
import io
import math
import re
import time
import zipfile
from email import policy
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

EXCEL_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#SPILL!")


def _normalize_rgb(color_obj: Any) -> str | None:
    """Extract normalized #RRGGBB hex string from an openpyxl Color object."""
    if color_obj is None:
        return None
    ctype = getattr(color_obj, "type", None)
    rgb = getattr(color_obj, "rgb", None)
    if ctype == "rgb" and isinstance(rgb, str) and len(rgb) >= 6:
        hex6 = rgb[-6:].upper()
        if hex6 in ("000000", "FFFFFF") and rgb.upper().startswith("00"):
            return None
        return f"#{hex6}"
    if ctype == "theme":
        theme = getattr(color_obj, "theme", None)
        tint = round(float(getattr(color_obj, "tint", 0.0) or 0.0), 2)
        return f"THEME:{theme}:{tint}"
    return None


def _is_cell_filled(cell: Any) -> str | None:
    fill = getattr(cell, "fill", None)
    if fill is None or getattr(fill, "fill_type", None) in (None, "none"):
        return None
    fg = _normalize_rgb(getattr(fill, "fgColor", None)) or _normalize_rgb(getattr(fill, "start_color", None))
    if fg in (None, "#000000", "#FFFFFF"):
        # Allow explicit white/black only if pattern is solid and not default transparent 00000000
        raw_rgb = getattr(getattr(fill, "fgColor", None), "rgb", "") or ""
        if fg == "#000000" and raw_rgb.upper() == "00000000":
            return None
        if fg == "#FFFFFF":
            return None
    return fg


# ---------------------------------------------------------------------------
# Req #13: Sheet & Cell Password Protection Enforcement (CBRE's #1 Guardrail)
# ---------------------------------------------------------------------------
def inspect_workbook_protection(path: Path) -> dict[str, Any]:
    """Inspect sheet protection, workbook structure lock, locked/unlocked ranges, Data Validation, and VeryHidden tabs."""
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        wb_security = getattr(wb, "security", None)
        structure_locked = bool(getattr(wb_security, "lockStructure", False))
        sheets_info: list[dict[str, Any]] = []
        very_hidden_sheets: list[str] = []

        for sname in wb.sheetnames:
            ws = wb[sname]
            if getattr(ws, "sheet_state", "visible") == "veryHidden":
                very_hidden_sheets.append(sname)
            sheet_protected = bool(ws.protection.sheet)
            unlocked_cells: list[str] = []
            locked_formula_cells: list[str] = []
            validations: list[dict[str, Any]] = []

            for dv in getattr(ws.data_validations, "dataValidation", []):
                validations.append(
                    {
                        "type": dv.type,
                        "sqref": str(dv.sqref),
                        "formula1": dv.formula1,
                        "allow_blank": dv.allow_blank,
                    }
                )

            max_r = min(ws.max_row or 0, 200)
            max_c = min(ws.max_column or 0, 40)
            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    cell = ws.cell(row=r, column=c)
                    is_locked = bool(cell.protection.locked) if cell.protection is not None else True
                    if not is_locked:
                        unlocked_cells.append(cell.coordinate)
                    elif isinstance(cell.value, str) and cell.value.startswith("="):
                        locked_formula_cells.append(cell.coordinate)

            sheets_info.append(
                {
                    "sheet": sname,
                    "sheet_state": getattr(ws, "sheet_state", "visible"),
                    "sheet_protected": sheet_protected,
                    "unlocked_count": len(unlocked_cells),
                    "unlocked_sample": unlocked_cells[:25],
                    "locked_formula_count": len(locked_formula_cells),
                    "validations": validations,
                }
            )

        return {
            "file_name": path.name,
            "workbook_structure_locked": structure_locked,
            "very_hidden_sheets": very_hidden_sheets,
            "sheets": sheets_info,
            "password_requested": False,
            "unprotect_attempted": False,
        }
    finally:
        wb.close()


def _parse_allowed_list_validation(formula1: str | None) -> list[str] | None:
    if not formula1:
        return None
    s = formula1.strip()
    if s.startswith('"') and s.endswith('"'):
        return [tok.strip() for tok in s[1:-1].split(",") if tok.strip()]
    return None


def _cell_in_sqref(addr: str, sqref: str) -> bool:
    m = re.match(r"^([A-Z]+)(\d+)$", addr.upper())
    if not m:
        return False
    col_i = column_index_from_string(m.group(1))
    row_i = int(m.group(2))
    for part in str(sqref).split():
        if ":" in part:
            p1, p2 = part.split(":", 1)
            m1 = re.match(r"^([A-Z]+)(\d+)$", p1.upper())
            m2 = re.match(r"^([A-Z]+)(\d+)$", p2.upper())
            if m1 and m2:
                c1, r1 = column_index_from_string(m1.group(1)), int(m1.group(2))
                c2, r2 = column_index_from_string(m2.group(1)), int(m2.group(2))
                if c1 <= col_i <= c2 and r1 <= row_i <= r2:
                    return True
        elif part.upper() == addr.upper():
            return True
    return False


def preflight_edits_against_protection(
    path: Path,
    proposed_edits: list[dict[str, Any]],
    structural_ops: list[dict[str, Any]] | None = None,
    execution_mode: str = "step_by_step",
) -> dict[str, Any]:
    """
    CBRE Req #13 Guardrail: Pre-flight every proposed cell edit and structural op against
    sheet protection, cell locking, workbook structure protection, VeryHidden sheets, and Data Validation.
    Enforced identically in BOTH Step-by-Step and Automatic modes. NEVER unprotects sheets.
    """
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        wb_security = getattr(wb, "security", None)
        structure_locked = bool(getattr(wb_security, "lockStructure", False))
        allowed_edits: list[dict[str, Any]] = []
        blocked_edits: list[dict[str, Any]] = []
        blocked_structural_ops: list[dict[str, Any]] = []
        allowed_structural_ops: list[dict[str, Any]] = []

        for op in structural_ops or []:
            if structure_locked:
                blocked_structural_ops.append(
                    {
                        **op,
                        "reason": "Workbook structure is password-protected; GeminiAgent cannot add, rename, delete, or unhide worksheets.",
                    }
                )
            else:
                allowed_structural_ops.append(op)

        for edit in proposed_edits:
            sname = edit.get("sheet", "")
            addr = str(edit.get("addr", "")).upper()
            new_val = edit.get("newValue")
            if sname not in wb.sheetnames:
                blocked_edits.append({**edit, "reason": f"Worksheet '{sname}' does not exist."})
                continue
            ws = wb[sname]
            if getattr(ws, "sheet_state", "visible") == "veryHidden":
                blocked_edits.append(
                    {
                        **edit,
                        "reason": f"Worksheet '{sname}' is VeryHidden; GeminiAgent will not unhide or mutate hidden admin tabs.",
                    }
                )
                continue

            cell = ws[addr]
            sheet_protected = bool(ws.protection.sheet)
            cell_locked = bool(cell.protection.locked) if cell.protection is not None else True
            is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
            allow_formula_write = bool(edit.get("allowFormulaWrite", False))

            if sheet_protected and cell_locked:
                blocked_edits.append(
                    {
                        **edit,
                        "reason": (
                            f"'{sname}'!{addr} is locked on a password-protected worksheet "
                            f"(enforced in {execution_mode} mode). GeminiAgent respects sheet protection and will not overwrite it."
                        ),
                        "suggestion": "Modify an upstream unlocked input cell instead.",
                    }
                )
                continue

            if is_formula and not allow_formula_write:
                blocked_edits.append(
                    {
                        **edit,
                        "reason": f"'{sname}'!{addr} contains a live formula ({cell.value}) and allowFormulaWrite is False.",
                        "suggestion": "Edit upstream blue input cells or enable explicit formula authoring review.",
                    }
                )
                continue

            # Data Validation dropdown check
            dv_violation = None
            for dv in getattr(ws.data_validations, "dataValidation", []):
                if dv.type == "list" and _cell_in_sqref(addr, str(dv.sqref)):
                    opts = _parse_allowed_list_validation(dv.formula1)
                    if opts and str(new_val) not in opts:
                        dv_violation = (
                            f"'{sname}'!{addr} violates Excel Data Validation list. "
                            f"Got '{new_val}'; allowed options: {', '.join(opts)}."
                        )
                        break
            if dv_violation:
                blocked_edits.append({**edit, "reason": dv_violation})
                continue

            allowed_edits.append(edit)

        return {
            "execution_mode": execution_mode,
            "workbook_structure_locked": structure_locked,
            "allowed_edits": allowed_edits,
            "blocked_edits": blocked_edits,
            "allowed_structural_ops": allowed_structural_ops,
            "blocked_structural_ops": blocked_structural_ops,
            "unprotect_attempted": False,
            "password_requested": False,
        }
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# Req #2: Large Multi-Sheet (200 Tabs / 135 Assets) Chunked Bulk Operations
# ---------------------------------------------------------------------------
def bulk_edit_workbook(
    path: Path,
    sheet_prefix: str,
    cell_updates: dict[str, Any],
    filter_cell: str | None = None,
    filter_equals: str | None = None,
    min_numeric_cell: str | None = None,
    min_numeric_value: float | None = None,
    output_path: Path | None = None,
    chunk_size: int = 25,
) -> dict[str, Any]:
    """
    Execute a single-instruction bulk edit across 135+ asset sheets / 200+ tabs with
    selective metadata filtering, chunked telemetry, and protection pre-flight.
    """
    t0 = time.perf_counter()
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        total_tabs = len(wb.sheetnames)
        candidate_sheets = [s for s in wb.sheetnames if s.startswith(sheet_prefix)]
        matched_sheets: list[str] = []
        skipped_by_filter: list[str] = []
        proposed: list[dict[str, Any]] = []
        cells_read: list[dict[str, str]] = []

        for sname in candidate_sheets:
            ws = wb[sname]
            passes = True
            if filter_cell:
                val = ws[filter_cell].value
                cells_read.append({"sheet": sname, "ref": f"'{sname}'!{filter_cell}", "purpose": "Region/Metadata Filter"})
                if filter_equals is not None and str(val or "").strip().lower() != filter_equals.strip().lower():
                    passes = False
            if passes and min_numeric_cell and min_numeric_value is not None:
                nval = ws[min_numeric_cell].value
                cells_read.append({"sheet": sname, "ref": f"'{sname}'!{min_numeric_cell}", "purpose": "Numeric Threshold Filter"})
                try:
                    if float(nval) <= float(min_numeric_value):
                        passes = False
                except (TypeError, ValueError):
                    passes = False
            if not passes:
                skipped_by_filter.append(sname)
                continue

            matched_sheets.append(sname)
            for addr, new_val in cell_updates.items():
                proposed.append({"sheet": sname, "addr": addr.upper(), "newValue": new_val})

        # Pre-flight protection before mutating anything
        applied_edits: list[dict[str, Any]] = []
        blocked_edits: list[dict[str, Any]] = []
        chunks_executed = 0

        for idx in range(0, len(proposed), chunk_size):
            chunk = proposed[idx : idx + chunk_size]
            chunks_executed += 1
            for edit in chunk:
                ws = wb[edit["sheet"]]
                cell = ws[edit["addr"]]
                sheet_protected = bool(ws.protection.sheet)
                cell_locked = bool(cell.protection.locked) if cell.protection is not None else True
                is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
                if (sheet_protected and cell_locked) or is_formula:
                    blocked_edits.append(
                        {
                            **edit,
                            "reason": "Locked cell on protected worksheet" if (sheet_protected and cell_locked) else "Protected live formula cell",
                        }
                    )
                    continue
                old_val = cell.value
                cell.value = edit["newValue"]
                applied_edits.append({**edit, "oldValue": old_val})

        if output_path is not None:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            wb.save(output_path)

        elapsed_ms = round((time.perf_counter() - t0) * 1000, 1)
        return {
            "total_workbook_tabs": total_tabs,
            "candidate_sheets": len(candidate_sheets),
            "matched_sheets": len(matched_sheets),
            "skipped_by_filter": len(skipped_by_filter),
            "applied_count": len(applied_edits),
            "blocked_count": len(blocked_edits),
            "blocked_edits": blocked_edits[:25],
            "chunks_executed": chunks_executed,
            "cells_read_count": len(cells_read),
            "cells_read_sample": cells_read[:20],
            "elapsed_ms": elapsed_ms,
            "output_path": str(output_path) if output_path else None,
        }
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# Req #4: Colour-Coded Programme Reader (Blank Cells w/ Zero Values/Formulas)
# ---------------------------------------------------------------------------
def parse_color_coded_programme(
    path: Path,
    sheet_name: str = "Programme",
    legend_sheet: str | None = None,
) -> dict[str, Any]:
    """
    CBRE Req #4 (Elliot Norris workflow): Reads a colour-coded construction programme where
    schedule cells contain NO values and NO formulas — only solid RGB/theme fill colours.
    Returns dated start/end schedule per unit per stage with exact cell range citations.
    """
    t0 = time.perf_counter()
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
        leg_ws = wb[legend_sheet] if (legend_sheet and legend_sheet in wb.sheetnames) else ws

        # 1. Discover legend colour -> stage mapping (look for "Legend" header or filled swatch next to stage label)
        legend_map: dict[str, str] = {}
        legend_cells_read: list[str] = []
        for r in range(1, min(20, leg_ws.max_row + 1)):
            for c in range(1, min(15, leg_ws.max_column + 1)):
                cell = leg_ws.cell(row=r, column=c)
                rgb = _is_cell_filled(cell)
                if rgb:
                    # Either label is in same cell or immediately to the right
                    label = str(cell.value or "").strip()
                    if not label and c + 1 <= leg_ws.max_column:
                        label = str(leg_ws.cell(row=r, column=c + 1).value or "").strip()
                    if label and not label.startswith("Unit ") and not re.match(r"^\d{4}-\d{2}", label):
                        if rgb not in legend_map:
                            legend_map[rgb] = label
                            legend_cells_read.append(f"'{leg_ws.title}'!{cell.coordinate}")

        # 2. Locate date header row (row containing YYYY-MM or Mon-YY labels across columns)
        date_row_idx: int | None = None
        month_cols: list[tuple[int, str]] = []
        for r in range(1, min(25, ws.max_row + 1)):
            found: list[tuple[int, str]] = []
            for c in range(2, ws.max_column + 1):
                v = ws.cell(row=r, column=c).value
                if v is None:
                    continue
                s = str(v).strip()
                if re.match(r"^(20\d{2}-\d{2}|[A-Z][a-z]{2}[-\s]20\d{2}|[A-Z][a-z]{2}-\d{2})", s):
                    found.append((c, s))
            if len(found) >= 6:
                date_row_idx = r
                month_cols = found
                break

        if date_row_idx is None:
            return {"error": "Could not detect monthly date header row", "legend": legend_map, "units": []}

        # 3. Scan every unit row below date_row_idx using ONLY cell fill colors
        units_schedule: list[dict[str, Any]] = []
        non_empty_value_cells_in_grid = 0
        cells_read_refs: list[str] = list(legend_cells_read)
        first_col_letter = get_column_letter(month_cols[0][0])
        last_col_letter = get_column_letter(month_cols[-1][0])

        for r in range(date_row_idx + 1, ws.max_row + 1):
            unit_label = ws.cell(row=r, column=1).value
            if not unit_label:
                continue
            unit_id = str(unit_label).strip()
            stage_runs: dict[str, list[tuple[int, str]]] = {}

            for col_idx, month_label in month_cols:
                cell = ws.cell(row=r, column=col_idx)
                if cell.value is not None and str(cell.value).strip() != "":
                    non_empty_value_cells_in_grid += 1
                rgb = _is_cell_filled(cell)
                if rgb and rgb in legend_map:
                    stage = legend_map[rgb]
                    stage_runs.setdefault(stage, []).append((col_idx, month_label))

            if not stage_runs:
                continue

            stages_out: dict[str, dict[str, Any]] = {}
            for stage, cols in stage_runs.items():
                cols.sort(key=lambda x: x[0])
                start_col, start_month = cols[0]
                end_col, end_month = cols[-1]
                start_ref = f"{get_column_letter(start_col)}{r}"
                end_ref = f"{get_column_letter(end_col)}{r}"
                cell_range = f"'{ws.title}'!{start_ref}:{end_ref}" if start_col != end_col else f"'{ws.title}'!{start_ref}"
                stages_out[stage] = {
                    "start_month": start_month,
                    "end_month": end_month,
                    "duration_months": len(cols),
                    "source_cells": cell_range,
                }

            units_schedule.append({"unit": unit_id, "row": r, "stages": stages_out})

        if units_schedule:
            cells_read_refs.append(
                f"'{ws.title}'!{first_col_letter}{units_schedule[0]['row']}:{last_col_letter}{units_schedule[-1]['row']}"
            )

        elapsed_ms = round((time.perf_counter() - t0) * 1000, 1)
        return {
            "sheet": ws.title,
            "legend": legend_map,
            "month_count": len(month_cols),
            "unit_count": len(units_schedule),
            "grid_cells_with_values": non_empty_value_cells_in_grid,
            "pure_color_encoded": non_empty_value_cells_in_grid == 0,
            "cells_read": cells_read_refs,
            "units": units_schedule,
            "elapsed_ms": elapsed_ms,
        }
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# Req #5: Deep Error Sweep, Silent-Error Detection, Precedent Trace & Variance
# ---------------------------------------------------------------------------
def audit_workbook_deep(path: Path) -> dict[str, Any]:
    """
    Sweep ALL tabs for all 7 Excel errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, #SPILL!),
    detect silent errors (hardcoded overrides inside formula rows, truncated SUMs), and detect circular chains.
    """
    t0 = time.perf_counter()
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)
    try:
        explicit_errors: list[dict[str, Any]] = []
        silent_errors: list[dict[str, Any]] = []
        formula_count = 0
        formula_graph: dict[str, set[str]] = {}
        sheets_scanned: list[str] = []

        cell_ref_re = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_]+))!(\$?[A-Z]+\$?\d+)|(\$?[A-Z]+\$?\d+)")

        for sname in wb_f.sheetnames:
            sheets_scanned.append(sname)
            ws_f = wb_f[sname]
            ws_v = wb_v[sname]
            max_r = ws_f.max_row or 0
            max_c = ws_f.max_column or 0

            for r in range(1, max_r + 1):
                row_formulas_cols: list[int] = []
                row_numeric_nonformula_cols: list[tuple[int, Any]] = []

                for c in range(1, max_c + 1):
                    cf = ws_f.cell(row=r, column=c)
                    cv = ws_v.cell(row=r, column=c)
                    f_val = cf.value
                    v_val = cv.value
                    addr = cf.coordinate
                    fq = f"'{sname}'!{addr}"

                    # Check explicit errors in either cached value or formula string
                    for candidate in (v_val, f_val):
                        if isinstance(candidate, str):
                            for tok in EXCEL_ERROR_TOKENS:
                                if tok in candidate:
                                    explicit_errors.append(
                                        {
                                            "sheet": sname,
                                            "addr": addr,
                                            "ref": fq,
                                            "error_type": tok,
                                            "formula": f_val if isinstance(f_val, str) and f_val.startswith("=") else None,
                                        }
                                    )
                                    break
                            else:
                                continue
                            break

                    if isinstance(f_val, str) and f_val.startswith("="):
                        formula_count += 1
                        row_formulas_cols.append(c)

                        # Build dependency graph for circularity check (limit to single-cell refs for speed)
                        deps: set[str] = set()
                        for m in cell_ref_re.finditer(f_val):
                            ref_sheet = m.group(1) or m.group(2) or sname
                            ref_cell = (m.group(3) or m.group(4) or "").replace("$", "").upper()
                            if ref_cell:
                                deps.add(f"'{ref_sheet}'!{ref_cell}")
                        formula_graph[fq] = deps

                        # Truncated SUM check: SUM(C10:C18) immediately above C20 when C19 has a numeric value
                        sum_m = re.match(r"^=SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$", f_val.replace("$", "").upper())
                        if sum_m and sum_m.group(1) == sum_m.group(3):
                            scol = sum_m.group(1)
                            end_r = int(sum_m.group(4))
                            if end_r == r - 2:
                                skipped_cell = ws_f[f"{scol}{r - 1}"]
                                if isinstance(skipped_cell.value, (int, float)) or (
                                    isinstance(skipped_cell.value, str) and skipped_cell.value.startswith("=")
                                ):
                                    silent_errors.append(
                                        {
                                            "type": "truncated_sum_range",
                                            "sheet": sname,
                                            "addr": addr,
                                            "ref": fq,
                                            "detail": f"Formula {f_val} omits immediately adjacent row {scol}{r - 1}.",
                                        }
                                    )
                    elif isinstance(f_val, (int, float)):
                        row_numeric_nonformula_cols.append((c, f_val))

                # Silent hardcoded override inside a contiguous formula row (e.g., 4+ formula cols & 1 numeric literal sandwiched between them)
                if len(row_formulas_cols) >= 4 and row_numeric_nonformula_cols:
                    f_min, f_max = min(row_formulas_cols), max(row_formulas_cols)
                    for nc, nval in row_numeric_nonformula_cols:
                        if f_min < nc < f_max:
                            addr = f"{get_column_letter(nc)}{r}"
                            silent_errors.append(
                                {
                                    "type": "hardcoded_override_in_formula_row",
                                    "sheet": sname,
                                    "addr": addr,
                                    "ref": f"'{sname}'!{addr}",
                                    "detail": f"Hardcoded numeric literal ({nval}) inside contiguous formula row (cols {get_column_letter(f_min)}–{get_column_letter(f_max)}).",
                                }
                            )

        # Circular reference detection via DFS
        circular_cycles: list[list[str]] = []
        state: dict[str, int] = {}  # 0=unvisited, 1=visiting, 2=done
        stack: list[str] = []

        def dfs(node: str) -> None:
            state[node] = 1
            stack.append(node)
            for nxt in formula_graph.get(node, ()):
                if nxt not in formula_graph:
                    continue
                st = state.get(nxt, 0)
                if st == 1:
                    idx = stack.index(nxt)
                    cycle = stack[idx:] + [nxt]
                    if len(circular_cycles) < 10:
                        circular_cycles.append(cycle)
                elif st == 0:
                    dfs(nxt)
            stack.pop()
            state[node] = 2

        for node in formula_graph:
            if state.get(node, 0) == 0:
                dfs(node)

        elapsed_ms = round((time.perf_counter() - t0) * 1000, 1)
        return {
            "file_name": path.name,
            "sheets_scanned": len(sheets_scanned),
            "formula_count": formula_count,
            "explicit_error_count": len(explicit_errors),
            "explicit_errors": explicit_errors,
            "silent_error_count": len(silent_errors),
            "silent_errors": silent_errors,
            "circular_reference_count": len(circular_cycles),
            "circular_references": circular_cycles,
            "elapsed_ms": elapsed_ms,
        }
    finally:
        wb_f.close()
        wb_v.close()


def compute_monthly_variance_bridge(m1_path: Path, m2_path: Path, sheet_name: str = "Portfolio_Valuation") -> dict[str, Any]:
    """
    CBRE Req #5 & #14 (Samuel Gilbert workflow): Decomposes Month T vs Month T-1 portfolio valuation changes
    into Rent Review, Yield Shift, and Void/Capex drivers with £0 unexplained residual.
    """
    wb1 = openpyxl.load_workbook(m1_path, data_only=True)
    wb2 = openpyxl.load_workbook(m2_path, data_only=True)
    try:
        ws1 = wb1[sheet_name]
        ws2 = wb2[sheet_name]
        headers = [str(ws1.cell(row=1, column=c).value or "").strip() for c in range(1, ws1.max_column + 1)]
        idx = {h.lower(): i + 1 for i, h in enumerate(headers)}

        def col(name: str, fallback: int) -> int:
            for k, v in idx.items():
                if name in k:
                    return v
            return fallback

        c_asset = col("asset", 1)
        c_rent = col("rent", 3)
        c_yield = col("yield", 4)
        c_void = col("void", 5)
        c_val = col("value", 6)

        m1_rows: dict[str, dict[str, Any]] = {}
        for r in range(2, ws1.max_row + 1):
            a = ws1.cell(row=r, column=c_asset).value
            if not a or str(a).lower().startswith("total"):
                continue
            m1_rows[str(a)] = {
                "row": r,
                "rent": float(ws1.cell(row=r, column=c_rent).value or 0),
                "yield": float(ws1.cell(row=r, column=c_yield).value or 0.05),
                "void_cost": float(ws1.cell(row=r, column=c_void).value or 0),
                "value": float(ws1.cell(row=r, column=c_val).value or 0),
            }

        movers: list[dict[str, Any]] = []
        total_delta = 0.0
        explained_delta = 0.0
        cells_read: list[str] = []

        for r in range(2, ws2.max_row + 1):
            a = ws2.cell(row=r, column=c_asset).value
            if not a or str(a).lower().startswith("total"):
                continue
            key = str(a)
            if key not in m1_rows:
                continue
            p1 = m1_rows[key]
            r2 = float(ws2.cell(row=r, column=c_rent).value or 0)
            y2 = float(ws2.cell(row=r, column=c_yield).value or 0.05)
            v2_cost = float(ws2.cell(row=r, column=c_void).value or 0)
            val2 = float(ws2.cell(row=r, column=c_val).value or 0)

            delta = round(val2 - p1["value"], 2)
            total_delta += delta
            if abs(delta) < 1.0:
                continue

            # Exact additive sequential decomposition reconciled to £0.00 (no penny-rounding drift):
            # Value = Rent / Yield - Void_Cost
            rent_effect = round((r2 - p1["rent"]) / p1["yield"], 2)
            void_effect = round(-(v2_cost - p1["void_cost"]), 2)
            yield_effect = round(delta - rent_effect - void_effect, 2) if abs(y2 - p1["yield"]) > 1e-9 else 0.0
            if abs(y2 - p1["yield"]) <= 1e-9 and abs(r2 - p1["rent"]) > 1e-9:
                rent_effect = round(delta - void_effect, 2)
            sum_drivers = round(rent_effect + yield_effect + void_effect, 2)
            residual = round(delta - sum_drivers, 2)
            explained_delta += sum_drivers

            drivers = []
            if abs(rent_effect) >= 1:
                pct = ((r2 - p1["rent"]) / p1["rent"] * 100) if p1["rent"] else 0
                drivers.append(f"Rent Review ({pct:+.1f}%): £{rent_effect:+,.0f}")
            if abs(yield_effect) >= 1:
                bps = (y2 - p1["yield"]) * 10000
                drivers.append(f"Yield Shift ({bps:+.0f} bps): £{yield_effect:+,.0f}")
            if abs(void_effect) >= 1:
                drivers.append(f"Void/Capex Impact: £{void_effect:+,.0f}")

            cells_read.append(f"'{sheet_name}'!A{r}:F{r}")
            movers.append(
                {
                    "asset": key,
                    "m1_value": p1["value"],
                    "m2_value": val2,
                    "delta": delta,
                    "rent_effect": rent_effect,
                    "yield_effect": yield_effect,
                    "void_effect": void_effect,
                    "residual": residual,
                    "drivers": drivers,
                    "source_ref": f"'{sheet_name}'!A{r}:F{r}",
                }
            )

        return {
            "total_portfolio_delta": round(total_delta, 2),
            "total_explained_delta": round(explained_delta, 2),
            "unexplained_residual": round(total_delta - explained_delta, 2),
            "movers": movers,
            "cells_read": cells_read,
        }
    finally:
        wb1.close()
        wb2.close()


# ---------------------------------------------------------------------------
# Req #6: VBA Inspection & Circular Macro -> Named-Range Formula Modernisation
# ---------------------------------------------------------------------------
def inspect_vba_project(path: Path) -> dict[str, Any]:
    """
    Safely inspects `xl/vbaProject.bin` (and any VBA documentation sheet) from `.xlsm`
    without executing macros. Extracts module names, Sub/Function declarations, and logic summary.
    """
    has_vba = False
    vba_size = 0
    modules: list[str] = []
    procedures: list[str] = []
    doc_notes: list[str] = []

    with zipfile.ZipFile(path, "r") as z:
        for name in z.namelist():
            if name.lower().endswith("vbaproject.bin"):
                has_vba = True
                raw = z.read(name)
                vba_size = len(raw)
                text_scan = raw.decode("latin-1", errors="ignore")
                for m in re.findall(r"Module=([A-Za-z0-9_]+)", text_scan):
                    if m not in modules:
                        modules.append(m)
                for m in re.findall(r"(?:Public\s+|Private\s+)?(?:Sub|Function)\s+([A-Za-z0-9_]+)\s*\(", text_scan):
                    if m not in procedures:
                        procedures.append(m)

    # Also read any VBA documentation / macro spec sheet if present
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            for sname in wb.sheetnames:
                if "vba" in sname.lower() or "macro" in sname.lower():
                    ws = wb[sname]
                    for row in ws.iter_rows(max_row=60, max_col=7, values_only=True):
                        vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
                        if vals:
                            line = " | ".join(vals)
                            doc_notes.append(line)
                            for m in re.findall(r"(?:Sub|Function)\s+([A-Za-z0-9_]+)", line):
                                if m not in procedures:
                                    procedures.append(m)
        finally:
            wb.close()
    except Exception:
        pass

    return {
        "file_name": path.name,
        "has_vba_binary": has_vba,
        "vba_binary_bytes": vba_size,
        "modules": modules,
        "procedures": procedures,
        "doc_notes": doc_notes[:25],
        "macro_executed": False,
    }


def modernize_land_value_macro(
    source_path: Path,
    output_xlsx_path: Path,
) -> dict[str, Any]:
    """
    CBRE Req #6 (Adam Dowsett workflow): Replaces a circular/iterative VBA Residual Land Value solver
    across 50-60 plots with transparent, closed-form Excel formulas using Named Ranges, builds a
    dynamic 2-way sensitivity block (GDV +/-10% vs Build Cost +/-10%), exports macro-free .xlsx,
    and certifies mathematical equivalence (<= £1 max variance vs iterative VBA solver).
    """
    t0 = time.perf_counter()
    wb_src = openpyxl.load_workbook(source_path, data_only=True)
    try:
        ws_assump = wb_src["Assumptions"]
        ws_plots = wb_src["Land_Plots"]

        # Read global assumptions
        profit_pct = float(ws_assump["B2"].value)      # e.g. 0.20 (20% Profit on Cost)
        finance_rate = float(ws_assump["B3"].value)    # e.g. 0.065 (6.5% p.a.)
        term_yrs = float(ws_assump["B4"].value)        # e.g. 1.5 years
        acq_cost_pct = float(ws_assump["B5"].value)    # e.g. 0.068 (SDLT + Legal/Agent 6.8%)

        plots: list[dict[str, Any]] = []
        for r in range(2, ws_plots.max_row + 1):
            pid = ws_plots.cell(row=r, column=1).value
            if not pid:
                continue
            gdv = float(ws_plots.cell(row=r, column=2).value or 0)
            build_cost = float(ws_plots.cell(row=r, column=3).value or 0)
            fees = float(ws_plots.cell(row=r, column=4).value or 0)
            vba_rlv = float(ws_plots.cell(row=r, column=5).value or 0)
            plots.append({"id": str(pid), "gdv": gdv, "build_cost": build_cost, "fees": fees, "vba_rlv": vba_rlv})
    finally:
        wb_src.close()

    # Closed-form algebraic elimination of the circularity:
    # Iterative VBA solves:
    #   Total_Cost = RLV*(1 + acq_cost_pct) + Build + Fees + Finance_Cost
    #   Finance_Cost = (RLV*(1 + acq_cost_pct) + 0.5*(Build + Fees)) * finance_rate * term_yrs
    #   GDV = Total_Cost * (1 + profit_pct)
    # Solving explicitly for RLV (ZERO circularity!):
    #   Let F = finance_rate * term_yrs, K = (1 + acq_cost_pct) * (1 + F)
    #   RLV = (GDV / (1 + profit_pct) - (Build + Fees) * (1 + 0.5 * F)) / K
    wb_out = openpyxl.Workbook()
    ws_a = wb_out.active
    ws_a.title = "Assumptions"
    ws_a.append(["Parameter", "Value", "Named Range"])
    ws_a.append(["Target Profit on Cost", profit_pct, "Target_Profit_On_Cost"])
    ws_a.append(["Annual Finance Rate", finance_rate, "Finance_Rate"])
    ws_a.append(["Development Term (Yrs)", term_yrs, "Dev_Term_Years"])
    ws_a.append(["Acquisition Costs (SDLT+Fees)", acq_cost_pct, "Acq_Cost_Pct"])
    ws_a.append(["GDV Stress Factor", 1.0, "GDV_Shock"])
    ws_a.append(["Build Cost Stress Factor", 1.0, "Build_Shock"])

    from openpyxl.workbook.defined_name import DefinedName

    named_ranges = {
        "Target_Profit_On_Cost": "Assumptions!$B$2",
        "Finance_Rate": "Assumptions!$B$3",
        "Dev_Term_Years": "Assumptions!$B$4",
        "Acq_Cost_Pct": "Assumptions!$B$5",
        "GDV_Shock": "Assumptions!$B$6",
        "Build_Shock": "Assumptions!$B$7",
    }
    for nname, nref in named_ranges.items():
        wb_out.defined_names.add(DefinedName(nname, attr_text=nref))

    ws_p = wb_out.create_sheet("Land_Plots_Auditable")
    ws_p.append(["Plot_ID", "GDV (£)", "Build_Cost (£)", "Prof_Fees (£)", "Legacy_VBA_RLV (£)", "Auditable_Formula_RLV (£)", "Variance (£)"])

    f_mult = finance_rate * term_yrs
    k_denom = (1.0 + acq_cost_pct) * (1.0 + f_mult)
    max_abs_var = 0.0
    total_formula_rlv = 0.0
    total_vba_rlv = 0.0

    for idx, p in enumerate(plots, start=2):
        # Exact closed-form Excel formula using Named Ranges — zero VBA, zero circularity!
        formula_rlv = (
            f"=((B{idx}*GDV_Shock)/(1+Target_Profit_On_Cost)"
            f"-(C{idx}*Build_Shock+D{idx})*(1+0.5*Finance_Rate*Dev_Term_Years))"
            f"/((1+Acq_Cost_Pct)*(1+Finance_Rate*Dev_Term_Years))"
        )
        computed = ((p["gdv"] / (1.0 + profit_pct)) - (p["build_cost"] + p["fees"]) * (1.0 + 0.5 * f_mult)) / k_denom
        var = abs(computed - p["vba_rlv"])
        max_abs_var = max(max_abs_var, var)
        total_formula_rlv += computed
        total_vba_rlv += p["vba_rlv"]

        ws_p.append([p["id"], p["gdv"], p["build_cost"], p["fees"], p["vba_rlv"], formula_rlv, f"=F{idx}-E{idx}"])

    last_row = len(plots) + 1
    ws_p.append([
        "TOTAL",
        f"=SUM(B2:B{last_row})",
        f"=SUM(C2:C{last_row})",
        f"=SUM(D2:D{last_row})",
        f"=SUM(E2:E{last_row})",
        f"=SUM(F2:F{last_row})",
        f"=SUM(G2:G{last_row})",
    ])

    # Dynamic 2-Way Sensitivity Matrix (GDV -10% to +10% vs Build Cost -10% to +10%)
    ws_s = wb_out.create_sheet("Sensitivity_Matrix")
    ws_s["A1"] = "Portfolio Residual Land Value Sensitivity (£) — GDV Shock (Rows) vs Build Cost Shock (Cols)"
    shocks = [-0.10, -0.05, -0.025, 0.0, 0.025, 0.05, 0.10]
    ws_s.cell(row=3, column=1, value="GDV \\ Build Cost")
    for ci, b_sh in enumerate(shocks, start=2):
        ws_s.cell(row=3, column=ci, value=b_sh)
    for ri, g_sh in enumerate(shocks, start=4):
        ws_s.cell(row=ri, column=1, value=g_sh)
        for ci, b_sh in enumerate(shocks, start=2):
            col_l = get_column_letter(ci)
            # Closed-form portfolio total formula referencing Land_Plots_Auditable totals & Named Ranges!
            s_formula = (
                f"=((Land_Plots_Auditable!$B${last_row + 1}*(1+$A{ri}))/(1+Target_Profit_On_Cost)"
                f"-(Land_Plots_Auditable!$C${last_row + 1}*(1+{col_l}$3)+Land_Plots_Auditable!$D${last_row + 1})"
                f"*(1+0.5*Finance_Rate*Dev_Term_Years))/((1+Acq_Cost_Pct)*(1+Finance_Rate*Dev_Term_Years))"
            )
            ws_s.cell(row=ri, column=ci, value=s_formula)

    output_xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb_out.save(output_xlsx_path)

    # Confirm macro-free .xlsx output (zero vbaProject.bin)
    with zipfile.ZipFile(output_xlsx_path, "r") as z:
        has_vba_after = any("vbaproject" in n.lower() for n in z.namelist())

    elapsed_ms = round((time.perf_counter() - t0) * 1000, 1)
    return {
        "plots_modernized": len(plots),
        "named_ranges_created": list(named_ranges.keys()),
        "max_abs_variance_gbp": round(max_abs_var, 4),
        "total_vba_rlv_gbp": round(total_vba_rlv, 2),
        "total_formula_rlv_gbp": round(total_formula_rlv, 2),
        "equivalence_passed": max_abs_var <= 1.0,
        "sensitivity_grid_cells": len(shocks) * len(shocks),
        "macro_free_xlsx": not has_vba_after,
        "output_path": str(output_xlsx_path),
        "elapsed_ms": elapsed_ms,
    }


# ---------------------------------------------------------------------------
# Req #8 & #9: External Material Extraction & Schema-Aware Tenancy Mapping
# ---------------------------------------------------------------------------
def extract_eml_text_and_attachments(raw: bytes) -> dict[str, Any]:
    msg = email.message_from_bytes(raw, policy=policy.default)
    subject = str(msg.get("Subject", ""))
    sender = str(msg.get("From", ""))
    date = str(msg.get("Date", ""))
    body_parts: list[str] = []
    attachments: list[dict[str, Any]] = []

    if msg.is_multipart():
        for part in msg.walk():
            disp = str(part.get_content_disposition() or "")
            fname = part.get_filename()
            if fname or "attachment" in disp:
                payload = part.get_payload(decode=True) or b""
                attachments.append({"filename": fname or "attachment.bin", "size_bytes": len(payload)})
            elif part.get_content_type() == "text/plain":
                payload = part.get_payload(decode=True) or b""
                body_parts.append(payload.decode(part.get_content_charset() or "utf-8", errors="replace"))
    else:
        payload = msg.get_payload(decode=True) or b""
        body_parts.append(payload.decode(msg.get_content_charset() or "utf-8", errors="replace"))

    return {
        "subject": subject,
        "from": sender,
        "date": date,
        "body": "\n".join(body_parts).strip(),
        "attachments": attachments,
    }


def map_tenancy_schedule_to_workbook(
    client_schedule_path: Path,
    allowed_covenant_ratings: list[str] | None = None,
) -> dict[str, Any]:
    """
    CBRE Req #9: Infers client tenancy schedule headers, auto-converts units
    (sq m -> sq ft, Quarterly Rent -> Annual Rent) without user restating rules,
    and flags dirty anomalies (blank lease expiry, negative area, invalid dropdown rating).
    """
    valid_ratings = set(allowed_covenant_ratings or ["AAA", "AA+", "AA", "AA-", "A+", "A", "A-", "BBB+", "BBB", "Prime", "Secondary", "Tertiary"])
    wb = openpyxl.load_workbook(client_schedule_path, data_only=True)
    try:
        ws = wb.active
        # Find header row (skipping title/merged banner rows)
        header_row_idx = 1
        raw_headers: list[str] = []
        for r in range(1, min(10, ws.max_row + 1)):
            vals = [str(ws.cell(row=r, column=c).value or "").strip() for c in range(1, ws.max_column + 1)]
            non_empty = [v for v in vals if v]
            if len(non_empty) >= 4 and any("tenant" in v.lower() or "occupier" in v.lower() for v in non_empty):
                header_row_idx = r
                raw_headers = vals
                break

        # Semantic column auto-mapping
        col_map: dict[str, int] = {}
        conversions_applied: list[str] = []
        area_is_sqm = False
        rent_is_quarterly = False

        for i, h in enumerate(raw_headers, start=1):
            hl = h.lower()
            if any(k in hl for k in ("tenant", "occupier", "lessee")):
                col_map["tenant"] = i
            elif any(k in hl for k in ("sq m", "sqm", "m2", "sq ft", "sqft", "rsf", "nia", "gia", "area")):
                col_map["area"] = i
                if any(k in hl for k in ("sq m", "sqm", "m2")):
                    area_is_sqm = True
                    conversions_applied.append(f"Column '{h}': converted sq m -> sq ft (x 10.7639)")
            elif any(k in hl for k in ("unit", "suite", "floor", "demise")):
                col_map["unit"] = i
            elif any(k in hl for k in ("rent", "passing")):
                col_map["rent"] = i
                if "quarter" in hl or "qtr" in hl or "/q" in hl:
                    rent_is_quarterly = True
                    conversions_applied.append(f"Column '{h}': converted Quarterly Rent -> Annual Rent (x 4)")
            elif any(k in hl for k in ("expir", "lease end", "end date")):
                col_map["expiry"] = i
            elif any(k in hl for k in ("covenant", "rating", "credit", "grade")):
                col_map["rating"] = i

        mapped_rows: list[dict[str, Any]] = []
        anomalies: list[dict[str, Any]] = []

        for r in range(header_row_idx + 1, ws.max_row + 1):
            tenant = ws.cell(row=r, column=col_map.get("tenant", 1)).value
            if not tenant or str(tenant).strip().lower().startswith("total"):
                continue
            unit = str(ws.cell(row=r, column=col_map.get("unit", 2)).value or "").strip()
            raw_area = ws.cell(row=r, column=col_map.get("area", 3)).value
            raw_rent = ws.cell(row=r, column=col_map.get("rent", 4)).value
            expiry = ws.cell(row=r, column=col_map.get("expiry", 5)).value
            rating = str(ws.cell(row=r, column=col_map.get("rating", 6)).value or "").strip()

            row_issues: list[str] = []
            try:
                area_num = float(raw_area)
                if area_num <= 0:
                    row_issues.append(f"Negative or zero area ({area_num})")
            except (TypeError, ValueError):
                area_num = 0.0
                row_issues.append("Missing/non-numeric area")

            try:
                rent_num = float(raw_rent)
            except (TypeError, ValueError):
                rent_num = 0.0
                row_issues.append("Missing/non-numeric rent")

            if expiry is None or str(expiry).strip() == "":
                row_issues.append("Blank lease expiry date")

            if rating and rating not in valid_ratings:
                row_issues.append(f"Covenant rating '{rating}' not in workbook Data Validation list")

            area_sqft = round(area_num * 10.7639, 1) if area_is_sqm else round(area_num, 1)
            annual_rent = round(rent_num * 4.0, 2) if rent_is_quarterly else round(rent_num, 2)

            rec = {
                "source_row": r,
                "tenant": str(tenant).strip(),
                "unit": unit,
                "area_sqft": area_sqft,
                "annual_rent": annual_rent,
                "rent_psf": round(annual_rent / area_sqft, 2) if area_sqft > 0 else 0.0,
                "expiry": str(expiry).strip() if expiry is not None else "",
                "rating": rating,
            }
            if row_issues:
                anomalies.append({"source_row": r, "tenant": rec["tenant"], "issues": row_issues})
            else:
                mapped_rows.append(rec)

        return {
            "source_file": client_schedule_path.name,
            "header_row_detected": header_row_idx,
            "inferred_columns": col_map,
            "conversions_applied": conversions_applied,
            "clean_rows_count": len(mapped_rows),
            "mapped_rows": mapped_rows,
            "anomaly_count": len(anomalies),
            "anomalies": anomalies,
        }
    finally:
        wb.close()
