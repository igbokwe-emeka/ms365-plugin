from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

import openpyxl
from pptx import Presentation

from .config import WORKSPACE_ROOT

logger = logging.getLogger(__name__)


def _format_cell_display(val: Any, num_fmt: str | None = None) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, (int, float)):
        fmt = (num_fmt or "").lower()
        if "%" in fmt:
            return f"{val * 100:.2f}%"
        if "$" in fmt:
            if abs(val) >= 1_000_000:
                return f"${val:,.0f}"
            if abs(val) >= 1000:
                return f"${val:,.0f}"
            return f"${val:,.2f}"
        if "x" in fmt:
            return f"{val:.2f}x"
        if abs(val) >= 1_000_000:
            return f"{val:,.0f}"
        if isinstance(val, float):
            if abs(val) < 1 and val != 0:
                return f"{val:.4f}"
            return f"{val:,.2f}"
        return f"{val:,}"
    return str(val)


def load_excel_workspace_model() -> dict[str, Any]:
    """Load real sheets, formulas, and cached values from CBRE_Institutional_CRE_Underwriting_Model.xlsm."""
    xlsm_path = WORKSPACE_ROOT / "CBRE_Institutional_CRE_Underwriting_Model.xlsm"
    if not xlsm_path.exists():
        return _fallback_excel_model()

    try:
        wb_f = openpyxl.load_workbook(xlsm_path, data_only=False, read_only=True)
        wb_v = openpyxl.load_workbook(xlsm_path, data_only=True, read_only=True)
        target_sheets = [
            ("Executive_Dashboard", 42, 12),
            ("Assumptions_Scenarios", 44, 9),
            ("Rent_Roll_Leases", 28, 12),
            ("Operating_ProForma_DCF", 35, 11),
            ("Debt_Schedule", 26, 10),
        ]
        sheets_out: list[dict[str, Any]] = []
        formula_count = 0
        error_cells: list[str] = []

        for sname, max_r, max_c in target_sheets:
            if sname not in wb_f.sheetnames:
                continue
            ws_f = wb_f[sname]
            ws_v = wb_v[sname]
            rows_f = list(ws_f.iter_rows(min_row=1, max_row=max_r, max_col=max_c, values_only=False))
            rows_v = list(ws_v.iter_rows(min_row=1, max_row=max_r, max_col=max_c, values_only=False))
            grid: list[list[dict[str, Any]]] = []
            for r_idx in range(min(len(rows_f), len(rows_v))):
                row_cells: list[dict[str, Any]] = []
                for c_idx in range(min(len(rows_f[r_idx]), len(rows_v[r_idx]))):
                    cf = rows_f[r_idx][c_idx]
                    cv = rows_v[r_idx][c_idx]
                    raw_f = cf.value
                    raw_v = cv.value
                    col_letter = openpyxl.utils.get_column_letter(c_idx + 1)
                    addr = f"{col_letter}{r_idx + 1}"
                    formula = raw_f if isinstance(raw_f, str) and raw_f.startswith("=") else None
                    if formula:
                        formula_count += 1
                    num_fmt = getattr(cf, "number_format", None)
                    val_for_display = raw_v if raw_v is not None else ("" if formula else raw_f)
                    if isinstance(val_for_display, str) and any(
                        tok in val_for_display for tok in ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A")
                    ):
                        error_cells.append(f"'{sname}'!{addr}")
                    display = _format_cell_display(val_for_display, num_fmt)
                    is_input = (
                        formula is None
                        and isinstance(raw_v, (int, float))
                        and sname == "Assumptions_Scenarios"
                        and c_idx in (2, 4, 5, 6)
                        and r_idx >= 5
                    )
                    row_cells.append(
                        {
                            "addr": addr,
                            "value": raw_v if isinstance(raw_v, (int, float, str, bool)) or raw_v is None else str(raw_v),
                            "display": display,
                            "formula": formula,
                            "numFmt": num_fmt or "",
                            "isInput": is_input,
                        }
                    )
                grid.append(row_cells)
            sheets_out.append(
                {
                    "name": sname,
                    "rowCount": len(grid),
                    "colCount": max_c,
                    "rows": grid,
                }
            )
        wb_f.close()
        wb_v.close()
        return {
            "fileName": xlsm_path.name,
            "sourcePath": str(xlsm_path),
            "isRealWorkspaceFile": True,
            "allSheetNames": [s["name"] for s in sheets_out],
            "totalWorkbookSheets": 11,
            "formulaCount": formula_count,
            "errorCells": error_cells,
            "activeSheet": "Executive_Dashboard",
            "selectedCell": "C36",
            "sheets": sheets_out,
        }
    except Exception as exc:
        logger.warning("Failed parsing XLSM, falling back to structured seed: %s", exc)
        return _fallback_excel_model()


def _fallback_excel_model() -> dict[str, Any]:
    return {
        "fileName": "CBRE_Institutional_CRE_Underwriting_Model.xlsm",
        "sourcePath": "",
        "isRealWorkspaceFile": False,
        "allSheetNames": ["Executive_Dashboard", "Assumptions_Scenarios"],
        "totalWorkbookSheets": 2,
        "formulaCount": 24,
        "errorCells": [],
        "activeSheet": "Executive_Dashboard",
        "selectedCell": "C8",
        "sheets": [
            {
                "name": "Executive_Dashboard",
                "rowCount": 10,
                "colCount": 5,
                "rows": [
                    [{"addr": f"{c}1", "value": v, "display": v, "formula": None, "numFmt": "", "isInput": False}
                     for c, v in zip("ABCDE", ["One Midtown Plaza — Executive Dashboard", "", "1: Base Case", "2: Upside", "3: Downside"])],
                    [{"addr": f"{c}2", "value": v, "display": d, "formula": f, "numFmt": "", "isInput": False}
                     for c, v, d, f in [
                         ("A", "Purchase Price", "Purchase Price", None),
                         ("B", "", "", None),
                         ("C", 162500000, "$162,500,000", "=Assumptions_Scenarios!C16"),
                         ("D", 158000000, "$158,000,000", None),
                         ("E", 167000000, "$167,000,000", None),
                     ]],
                ],
            }
        ],
    }


def load_powerpoint_decks() -> dict[str, Any]:
    """Load real slides from CBRE_Claude_to_GeminiAgent_Capability_Mapping.pptx plus editable One Midtown Plaza SteerCo deck."""
    steerco_slides: list[dict[str, Any]] = [
        {
            "id": "sc-1",
            "index": 1,
            "layout": "Title & Executive KPI Hero",
            "eyebrow": "INVESTMENT COMMITTEE · STEERCO BRIEFING",
            "headline": "One Midtown Plaza — Austin CBD Class-A Acquisition",
            "subtitle": "285,000 RSF Trophy Tower · $162.5M ($570/RSF) · 6.85% Going-In Cap Rate",
            "kpis": [
                {"label": "Purchase Price", "value": "$162.5M", "delta": "$570 / RSF", "source": "'Executive_Dashboard'!C29"},
                {"label": "Year 1 NOI", "value": "$11.13M", "delta": "6.85% Going-In Cap", "source": "'Executive_Dashboard'!C30"},
                {"label": "Levered IRR", "value": "16.67%", "delta": "2.12x Equity Multiple", "source": "'Executive_Dashboard'!C36"},
                {"label": "Min Hold DSCR", "value": "1.66x", "delta": "$101.6M Senior Loan", "source": "'Executive_Dashboard'!C34"},
            ],
            "bullets": [
                "91.6% in-place occupancy anchored by AA- Meridian Cloud (28.5k RSF) & A+ Vanguard LLP (34.0k RSF).",
                "24,000 RSF vacant turnkey spec suites (Suites 400 & 900) drive Year 2 stabilization to 96.5%.",
                "Conservative 62.5% LTV Senior Loan ($101.6M) + $12.2M Mezz clears 1.30x DSCR covenant with 36 bps cushion.",
            ],
            "table": None,
            "chart": None,
            "speakerNotes": "Source: CBRE_Institutional_CRE_Underwriting_Model.xlsm ('Executive_Dashboard'!C29:E38). Prepared via GeminiAgent for PowerPoint inheriting corporate Slide Master.",
            "themeAccent": "#0B57D0",
        },
        {
            "id": "sc-2",
            "index": 2,
            "layout": "Scenario Comparison & Native Chart",
            "eyebrow": "02 · UNDERWRITING SCENARIOS & SENSITIVITY",
            "headline": "Base Case Delivers 16.7% Levered IRR Across 5-Year Hold",
            "subtitle": "Live-linked to CBRE_Institutional_CRE_Underwriting_Model.xlsm (Base / Upside / Downside)",
            "kpis": [],
            "bullets": [
                "Base Case (6.25% Exit Cap): 16.67% Levered IRR, 15.38% LP Net IRR, 2.12x Equity Multiple.",
                "Upside Case (5.75% Exit Cap): 30.55% Levered IRR, 25.75% LP Net IRR on faster spec absorption.",
                "Downside Case (7.00% Exit Cap): -0.39% Levered IRR — exit cap expansion is primary return driver.",
            ],
            "table": {
                "headers": ["Underwriting Metric", "1: Base Case", "2: Upside Case", "3: Downside Case"],
                "rows": [
                    ["Purchase Price", "$162.5M", "$158.0M", "$167.0M"],
                    ["Year 1 NOI", "$11.13M", "$11.79M", "$10.13M"],
                    ["Exit Cap Rate", "6.25%", "5.75%", "7.00%"],
                    ["Min Hold DSCR", "1.66x", "2.02x", "1.45x"],
                    ["Levered IRR", "16.67%", "30.55%", "-0.39%"],
                    ["LP Net IRR", "15.38%", "25.75%", "-0.39%"],
                ],
            },
            "chart": {
                "title": "Levered vs. Unlevered IRR by Scenario (%)",
                "type": "bar",
                "series": [
                    {"label": "Base Case", "primary": 16.67, "secondary": 10.90},
                    {"label": "Upside Case", "primary": 30.55, "secondary": 15.86},
                    {"label": "Downside Case", "primary": -0.39, "secondary": 3.68},
                ],
            },
            "speakerNotes": "All figures reconciled deterministically from 'Executive_Dashboard'!C29:E38. Ask GeminiAgent to update this slide after running any Excel sensitivity!",
            "themeAccent": "#0B57D0",
        },
        {
            "id": "sc-3",
            "index": 3,
            "layout": "Tenant Roster & Credit Quality",
            "eyebrow": "03 · RENT ROLL & CREDIT PROFILE",
            "headline": "Investment-Grade Tenancy Covers 74% of Occupied RSF",
            "subtitle": "Top 5 Tenants represent 124,000 RSF (43.5% of Total Building NRA)",
            "kpis": [],
            "bullets": [
                "Vanguard & Sterling LLP (A+, 34,000 RSF) and Meridian Cloud (AA-, 28,500 RSF) anchor high-rise floors 16–18.",
                "Helix BioTherapeutics (BBB+, 24,000 RSF) diversifies income away from pure tech exposure.",
                "Immediate upside: Leasing Spec Suite 900 (14,000 RSF) & Suite 400 (10,000 RSF) adds ~$1.15M incremental NOI.",
            ],
            "table": {
                "headers": ["Suite", "Tenant Name", "Sector", "Credit", "RSF"],
                "rows": [
                    ["1600", "Vanguard & Sterling LLP", "Legal (AmLaw 50)", "A+", "34,000"],
                    ["1800", "Meridian Cloud Technologies", "Technology", "AA-", "28,500"],
                    ["1200", "Helix BioTherapeutics Inc", "Life Sciences", "BBB+", "24,000"],
                    ["1400", "Solara Semiconductor Corp", "Technology", "A-", "19,500"],
                    ["1500", "Crestline Private Credit", "Financial Services", "A", "18,000"],
                ],
            },
            "chart": None,
            "speakerNotes": "Source: 'Rent_Roll_Leases'!B6:I23. Total Building RSF = 285,000 across 18 suites (16 occupied, 2 marketed spec suites).",
            "themeAccent": "#0D9488",
        },
    ]

    # Also extract real CBRE Capability Mapping deck slides if present
    cbre_slides: list[dict[str, Any]] = []
    pptx_path = WORKSPACE_ROOT / "CBRE_Claude_to_GeminiAgent_Capability_Mapping.pptx"
    if pptx_path.exists():
        try:
            prs = Presentation(str(pptx_path))
            for idx, sl in enumerate(prs.slides, 1):
                texts = []
                for sh in sl.shapes:
                    if sh.has_text_frame:
                        t = sh.text_frame.text.strip()
                        if t:
                            texts.append(" ".join(t.split()))
                eyebrow = texts[0][:68] if len(texts) > 0 else f"SLIDE {idx}"
                headline = texts[1][:84] if len(texts) > 1 else f"Slide {idx}"
                body = [t[:130] for t in texts[2:7] if len(t) > 18][:4]
                notes = ""
                if sl.has_notes_slide and sl.notes_slide.notes_text_frame:
                    notes = sl.notes_slide.notes_text_frame.text.strip()
                cbre_slides.append(
                    {
                        "id": f"cbre-{idx}",
                        "index": idx,
                        "layout": "Imported Corporate Master",
                        "eyebrow": eyebrow,
                        "headline": headline,
                        "subtitle": "Imported live from CBRE_Claude_to_GeminiAgent_Capability_Mapping.pptx",
                        "kpis": [],
                        "bullets": body or ["Slide content loaded from CBRE EAP Capability Mapping deck."],
                        "table": None,
                        "chart": None,
                        "speakerNotes": notes or f"Imported Slide {idx} from {pptx_path.name}",
                        "themeAccent": "#003F2D",
                    }
                )
        except Exception as exc:
            logger.warning("Could not parse CBRE PPTX: %s", exc)

    return {
        "activeDeckId": "steerco",
        "decks": {
            "steerco": {
                "id": "steerco",
                "fileName": "One_Midtown_Plaza_SteerCo_Deck.pptx",
                "templateName": "Institutional SteerCo Master (16:9)",
                "slides": steerco_slides,
            },
            "cbre_eap": {
                "id": "cbre_eap",
                "fileName": pptx_path.name,
                "templateName": "CBRE EAP Executive Master (Real Workspace File)",
                "slides": cbre_slides or steerco_slides[:1],
            },
        },
    }


def load_word_initial_doc() -> dict[str, Any]:
    return {
        "fileName": "One_Midtown_Plaza_IC_Memo_v3.docx",
        "templateStyle": "Institutional Investment Committee Standard",
        "trackChangesEnabled": True,
        "sections": [
            {
                "id": "sec-1",
                "style": "Heading 1",
                "number": "1.",
                "heading": "Executive Summary & Investment Thesis",
                "text": (
                    "We recommend acquiring One Midtown Plaza, a 285,000 RSF Class-A trophy office and ground-floor retail "
                    "tower in Downtown Austin CBD, for a Base Case purchase price of $162,500,000 ($570/RSF). "
                    "At 91.6% in-place occupancy, the asset generates $11,133,282 in Year 1 NOI (6.85% going-in cap rate) "
                    "and projects a 16.67% Levered IRR (2.12x equity multiple, 15.38% LP Net IRR) over a 5-year hold at a 6.25% exit cap rate."
                ),
                "revisions": [],
            },
            {
                "id": "sec-2",
                "style": "Heading 1",
                "number": "2.",
                "heading": "Capital Structure & Debt Sizing Covenants",
                "text": (
                    "Total capitalization of $170,438,281 is funded via a $101,562,500 Senior Acquisition Loan (62.5% LTV), "
                    "$12,187,500 Mezzanine Tranche, $51,019,453 Institutional LP Equity (90%), and $5,668,828 Sponsor GP Co-Invest (10%). "
                    "Minimum hold senior DSCR stands at 1.66x against the lender's 1.30x minimum DSCR covenant and 10.25% debt yield floor."
                ),
                "revisions": [],
            },
            {
                "id": "sec-3",
                "style": "Heading 1",
                "number": "3.",
                "heading": "Key Underwriting Risks & Exit Cap Sensitivity",
                "text": (
                    "Primary downside risk centers on Austin CBD cap rate expansion and lease-up timing for 24,000 RSF of vacant spec suites "
                    "(Suites 400 and 900). Under the Downside scenario (7.00% exit cap), Levered IRR compresses to -0.39%. "
                    "[TBD: Insert +25 bps Exit Cap Rate sensitivity stress test requested by Investment Committee prior to Tuesday sign-off.]"
                ),
                "revisions": [],
            },
            {
                "id": "sec-4",
                "style": "Heading 1",
                "number": "4.",
                "heading": "Tenancy & Leasing Rollover Mitigants",
                "text": (
                    "Over 74% of occupied space is leased to investment-grade tenants led by Vanguard & Sterling LLP (34,000 RSF, A+) "
                    "and Meridian Cloud Technologies (28,500 RSF, AA-). Upfront CapEx reserves of $3.50M fully cover turnkey spec buildouts "
                    "and lobby amenity upgrades."
                ),
                "revisions": [],
            },
        ],
        "comments": [
            {
                "id": "cmt-1",
                "sectionId": "sec-3",
                "author": "Elena Vance (MD, Capital Markets)",
                "role": "Credit Committee",
                "timestamp": "Today, 9:14 AM",
                "text": "Please replace the [TBD] bracket with the +25 bps Exit Cap (6.50%) stress test from the Excel model and confirm DSCR remains above 1.30x.",
                "resolved": False,
                "replies": [],
            },
            {
                "id": "cmt-2",
                "sectionId": "sec-2",
                "author": "Marcus Reid (VP, Legal & DSF)",
                "role": "Legal Review",
                "timestamp": "Today, 10:02 AM",
                "text": "Can we explicitly note the Senior Debt Yield (Year 1 NOI / Senior Loan = 10.96%) clears the 10.25% lender floor by 71 bps?",
                "resolved": False,
                "replies": [],
            },
        ],
    }


def load_outlook_initial_state() -> dict[str, Any]:
    return {
        "userEmail": "alex.morgan@cbre-eap.example.com",
        "userName": "Alex Morgan",
        "emails": [
            {
                "id": "mail-1",
                "fromName": "Elena Vance",
                "fromEmail": "elena.vance@cbre-eap.example.com",
                "to": ["alex.morgan@cbre-eap.example.com", "marcus.reid@cbre-eap.example.com", "priya.nair@cbre-eap.example.com"],
                "subject": "URGENT: One Midtown Plaza IC Review — Need +25 bps Exit Cap Sensitivity & Deck Refresh",
                "receivedAt": "Today, 9:12 AM",
                "unread": True,
                "priority": "high",
                "attachments": ["CBRE_Institutional_CRE_Underwriting_Model.xlsm", "One_Midtown_Plaza_IC_Memo_v3.docx"],
                "body": (
                    "Team,\n\n"
                    "Ahead of Tuesday's Investment Committee review for One Midtown Plaza ($162.5M Austin CBD Class-A), "
                    "the chair asked for three concrete updates before 4:00 PM today:\n\n"
                    "1. Stress-test the Excel underwriting model for a +25 bps Exit Cap Rate expansion (6.25% -> 6.50%) without breaking existing formulas.\n"
                    "2. Redline Section 3 of the Word IC Memo with Tracked Changes to reflect the new sensitivity and answer Marcus's Debt Yield comment.\n"
                    "3. Refresh Slide 2 of the SteerCo PowerPoint deck with the updated numbers and schedule a 30-minute pre-IC review with me, Marcus, and Priya next week.\n\n"
                    "Please send me a quick confirmation once the draft memo and deck are staged.\n\n"
                    "Best,\nElena Vance\nManaging Director, Institutional Capital Markets"
                ),
            },
            {
                "id": "mail-2",
                "fromName": "Marcus Reid",
                "fromEmail": "marcus.reid@cbre-eap.example.com",
                "to": ["alex.morgan@cbre-eap.example.com", "elena.vance@cbre-eap.example.com"],
                "subject": "Re: One Midtown Plaza — Senior Debt Sizing & Rate Cap Confirmation",
                "receivedAt": "Today, 10:05 AM",
                "unread": True,
                "priority": "medium",
                "attachments": [],
                "body": (
                    "Alex,\n\n"
                    "Lender counsel confirmed the Senior Acquisition Loan remains sized at $101.56M (62.5% LTV) with a 10.25% Debt Yield floor "
                    "and 1.30x minimum DSCR covenant. Since Year 1 NOI is $11.13M, our Going-In Debt Yield is 10.96% (+71 bps cushion).\n\n"
                    "I left a comment in Section 2 of the Word IC Memo so we capture this cleanly before sending to Credit Committee.\n\n"
                    "Thanks,\nMarcus Reid\nVP, Debt & Structured Finance"
                ),
            },
            {
                "id": "mail-3",
                "fromName": "Priya Nair",
                "fromEmail": "priya.nair@cbre-eap.example.com",
                "to": ["alex.morgan@cbre-eap.example.com"],
                "subject": "Meridian Cloud (Suite 1800) & Spec Suite 900 Leasing Update",
                "receivedAt": "Yesterday, 4:48 PM",
                "unread": True,
                "priority": "normal",
                "attachments": [],
                "body": (
                    "Hi Alex,\n\n"
                    "Quick leasing update for the SteerCo deck: Meridian Cloud (28,500 RSF, AA-) reaffirmed their Austin HQ footprint, "
                    "and we have two active tours for Spec Suite 900 (14,000 RSF) at $48.50/RSF NNN — ahead of our $46.10/RSF Base Case.\n\n"
                    "Let me know when you book the 30-min pre-IC sync next week.\n\n"
                    "— Priya"
                ),
            },
            {
                "id": "mail-4",
                "fromName": "EAP Program Office",
                "fromEmail": "eap-office@cbre-eap.example.com",
                "to": ["alex.morgan@cbre-eap.example.com"],
                "subject": "FYI: GeminiAgent for Microsoft 365 Pilot — Skills Registry & Manifest Rollout",
                "receivedAt": "Yesterday, 2:15 PM",
                "unread": False,
                "priority": "low",
                "attachments": ["CBRE_Claude_to_GeminiAgent_Capability_Mapping.pptx"],
                "body": (
                    "Hello Pilot Lead,\n\n"
                    "The Wave 1 GeminiAgent Skills Registry is now live across Excel, PowerPoint, Word, and Outlook. "
                    "Zero-data-retention GeminiAgent endpoints are verified and audit logging is active.\n\n"
                    "Regards,\nEAP Program Office"
                ),
            },
        ],
        "calendarAttendees": [
            {
                "name": "Elena Vance",
                "email": "elena.vance@cbre-eap.example.com",
                "busy": ["Mon 09:00-10:30", "Mon 13:00-15:00", "Tue 10:00-11:30", "Wed 14:00-16:00"],
            },
            {
                "name": "Marcus Reid",
                "email": "marcus.reid@cbre-eap.example.com",
                "busy": ["Mon 10:00-11:00", "Mon 14:00-15:30", "Tue 09:00-10:00", "Wed 11:00-12:00"],
            },
            {
                "name": "Priya Nair",
                "email": "priya.nair@cbre-eap.example.com",
                "busy": ["Mon 09:30-11:00", "Tue 13:30-15:00", "Wed 09:00-10:30"],
            },
        ],
        "drafts": [],
        "meetingDrafts": [],
    }


def load_full_bootstrap() -> dict[str, Any]:
    return {
        "excel": load_excel_workspace_model(),
        "powerpoint": load_powerpoint_decks(),
        "word": load_word_initial_doc(),
        "outlook": load_outlook_initial_state(),
    }
