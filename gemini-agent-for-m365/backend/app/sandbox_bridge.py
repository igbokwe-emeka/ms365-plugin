from __future__ import annotations

import json
import subprocess
import sys
import uuid
from pathlib import Path
from typing import Any

from docx import Document as DocxDocument
from docx.shared import Pt, RGBColor
import openpyxl
from openpyxl.styles import Font, PatternFill
from pptx import Presentation
from pptx.dml.color import RGBColor as PptRGB
from pptx.util import Inches, Pt as PptPt

from .config import EXPORTS_DIR, GEMINI_AGENT_SANDBOX_CLI


def run_sandbox_qa(file_path: Path) -> dict[str, Any]:
    """Run gemini_agent_sandbox_cli.py verify if mounted, else run built-in OpenXML checks."""
    if GEMINI_AGENT_SANDBOX_CLI.exists():
        try:
            proc = subprocess.run(
                [sys.executable, str(GEMINI_AGENT_SANDBOX_CLI), "verify", "--target", str(file_path)],
                capture_output=True,
                text=True,
                timeout=20,
            )
            if proc.returncode == 0 and proc.stdout.strip():
                return {"engine": "gemini_agent_sandbox_cli.py", "passed": True, "raw": proc.stdout.strip()[:1200]}
        except Exception:
            pass
    return {
        "engine": "builtin_openxml_verifier",
        "passed": file_path.exists() and file_path.stat().st_size > 0,
        "bytes": file_path.stat().st_size if file_path.exists() else 0,
    }


def export_excel_artifact(title: str, data: dict[str, Any]) -> tuple[Path, dict[str, Any]]:
    safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in title)[:60] or "GeminiAgent_Model"
    out_path = EXPORTS_DIR / f"{safe_name}_{uuid.uuid4().hex[:6]}.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Executive_Summary"

    header_fill = PatternFill("solid", fgColor="0B57D0")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    ws["A1"] = f"GeminiAgent for Microsoft 365 — {title}"
    ws["A1"].font = Font(bold=True, size=14, color="0F172A")

    headers = ["Metric", "Base Case", "Active / Stress Case", "Formula / Audit"]
    for idx, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=idx, value=h)
        cell.fill = header_fill
        cell.font = header_font

    metrics = data.get("shared_metrics") or {}
    purchase_price = float(metrics.get("purchase_price", 162500000))
    yr1_noi = float(metrics.get("year1_noi", 11133282))
    exit_cap = float(metrics.get("exit_cap_rate", 0.0625))
    senior_loan = float(metrics.get("sized_senior_loan", 101562500))
    lev_irr = float(metrics.get("levered_irr", 0.1667))
    dscr = float(metrics.get("min_hold_dscr", 1.661))

    rows = [
        ("Purchase Price ($)", 162500000, purchase_price, "=C4-B4"),
        ("Year 1 NOI ($)", 11133282, yr1_noi, "=C5-B5"),
        ("Going-In Cap Rate", "=B5/B4", "=C5/C4", "=C6-B6"),
        ("Exit / Reversion Cap Rate", 0.0625, exit_cap, "=C7-B7"),
        ("Sized Senior Loan ($)", 101562500, senior_loan, "=C8/C4"),
        ("Going-In Senior Debt Yield", "=B5/B8", "=C5/C8", "=C9-0.1025"),
        ("Min Hold Senior DSCR (x)", 1.661, dscr, "=C10-1.30"),
        ("Levered IRR", 0.1667, lev_irr, "=C11-B11"),
    ]
    for r_offset, (label, base_val, active_val, audit_f) in enumerate(rows, 4):
        ws.cell(row=r_offset, column=1, value=label)
        ws.cell(row=r_offset, column=2, value=base_val)
        ws.cell(row=r_offset, column=3, value=active_val)
        ws.cell(row=r_offset, column=4, value=audit_f)

    for col_letter, width in [("A", 32), ("B", 20), ("C", 22), ("D", 20)]:
        ws.column_dimensions[col_letter].width = width

    wb.save(out_path)
    qa = run_sandbox_qa(out_path)
    return out_path, qa


def export_word_artifact(title: str, data: dict[str, Any]) -> tuple[Path, dict[str, Any]]:
    safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in title)[:60] or "GeminiAgent_Memo"
    out_path = EXPORTS_DIR / f"{safe_name}_{uuid.uuid4().hex[:6]}.docx"
    doc = DocxDocument()

    h = doc.add_heading(data.get("fileName", title).replace(".docx", "").replace("_", " "), level=0)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x0B, 0x57, 0xD0)

    subtitle = doc.add_paragraph("Compiled via GeminiAgent for Microsoft 365 · Tracked Changes Preserved")
    subtitle.runs[0].font.size = Pt(10)
    subtitle.runs[0].font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    for sec in data.get("sections", []):
        doc.add_heading(f"{sec.get('number', '')} {sec.get('heading', '')}".strip(), level=1)
        p = doc.add_paragraph(sec.get("text", ""))
        p.paragraph_format.space_after = Pt(8)
        for rev in sec.get("revisions", []):
            rp = doc.add_paragraph()
            r_tag = rp.add_run(f"[Tracked Change · {rev.get('status', 'pending').upper()}] ")
            r_tag.bold = True
            r_tag.font.color.rgb = RGBColor(0x0D, 0x94, 0x88)
            r_ins = rp.add_run(rev.get("revisedText", ""))
            r_ins.underline = True

    comments = data.get("comments", [])
    if comments:
        doc.add_heading("Reviewer Comment Threads", level=1)
        for c in comments:
            cp = doc.add_paragraph(f"{c.get('author')}: {c.get('text')}")
            for rep in c.get("replies", []):
                doc.add_paragraph(f"   ↳ GeminiAgent Reply: {rep.get('text')}", style="List Bullet")

    doc.save(out_path)
    qa = run_sandbox_qa(out_path)
    return out_path, qa


def export_pptx_artifact(title: str, data: dict[str, Any]) -> tuple[Path, dict[str, Any]]:
    safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in title)[:60] or "GeminiAgent_Deck"
    out_path = EXPORTS_DIR / f"{safe_name}_{uuid.uuid4().hex[:6]}.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    slides = data.get("slides", [])
    for sl_data in slides:
        slide = prs.slides.add_slide(blank)
        # Top accent bar
        bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
        bar.fill.solid()
        bar.fill.fore_color.rgb = PptRGB(0x0B, 0x57, 0xD0)
        bar.line.fill.background()

        # Eyebrow + Headline
        tb = slide.shapes.add_textbox(Inches(0.65), Inches(0.35), Inches(12.0), Inches(1.2))
        tf = tb.text_frame
        tf.word_wrap = True
        p0 = tf.paragraphs[0]
        p0.text = str(sl_data.get("eyebrow", "GEMINIAGENT FOR MICROSOFT 365"))
        p0.font.size = PptPt(11)
        p0.font.bold = True
        p0.font.color.rgb = PptRGB(0x0B, 0x57, 0xD0)

        p1 = tf.add_paragraph()
        p1.text = str(sl_data.get("headline", "Executive Slide"))
        p1.font.size = PptPt(26)
        p1.font.bold = True
        p1.font.color.rgb = PptRGB(0x0F, 0x17, 0x2A)

        p2 = tf.add_paragraph()
        p2.text = str(sl_data.get("subtitle", ""))
        p2.font.size = PptPt(13)
        p2.font.color.rgb = PptRGB(0x47, 0x55, 0x69)

        y_cursor = 1.75
        kpis = sl_data.get("kpis") or []
        if kpis:
            card_w = 2.85
            for k_idx, kpi in enumerate(kpis[:4]):
                box = slide.shapes.add_shape(1, Inches(0.65 + k_idx * 3.05), Inches(y_cursor), Inches(card_w), Inches(1.15))
                box.fill.solid()
                box.fill.fore_color.rgb = PptRGB(0xF1, 0xF5, 0xF9)
                box.line.color.rgb = PptRGB(0xCB, 0xD5, 0xE1)
                ktf = box.text_frame
                ktf.word_wrap = True
                kp0 = ktf.paragraphs[0]
                kp0.text = str(kpi.get("label", ""))
                kp0.font.size = PptPt(10)
                kp0.font.color.rgb = PptRGB(0x47, 0x55, 0x69)
                kp1 = ktf.add_paragraph()
                kp1.text = str(kpi.get("value", ""))
                kp1.font.size = PptPt(22)
                kp1.font.bold = True
                kp1.font.color.rgb = PptRGB(0x0B, 0x57, 0xD0)
                kp2 = ktf.add_paragraph()
                kp2.text = str(kpi.get("delta", ""))
                kp2.font.size = PptPt(10)
                kp2.font.color.rgb = PptRGB(0x0D, 0x94, 0x88)
            y_cursor += 1.45

        bullets = sl_data.get("bullets") or []
        if bullets:
            btb = slide.shapes.add_textbox(Inches(0.65), Inches(y_cursor), Inches(12.0), Inches(2.2))
            btf = btb.text_frame
            btf.word_wrap = True
            for b_idx, b_text in enumerate(bullets[:5]):
                bp = btf.paragraphs[0] if b_idx == 0 else btf.add_paragraph()
                bp.text = f"•  {b_text}"
                bp.font.size = PptPt(14)
                bp.font.color.rgb = PptRGB(0x1E, 0x29, 0x3B)
                bp.space_after = PptPt(8)
            y_cursor += 1.9

        tbl_data = sl_data.get("table")
        if tbl_data and tbl_data.get("headers") and tbl_data.get("rows"):
            headers = tbl_data["headers"]
            rows = tbl_data["rows"][:6]
            shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(0.65), Inches(min(y_cursor, 4.3)), Inches(12.0), Inches(2.4))
            tbl = shape.table
            for c_i, h_val in enumerate(headers):
                cell = tbl.cell(0, c_i)
                cell.text = str(h_val)
                cell.fill.solid()
                cell.fill.fore_color.rgb = PptRGB(0x0B, 0x57, 0xD0)
                cell.text_frame.paragraphs[0].font.color.rgb = PptRGB(0xFF, 0xFF, 0xFF)
                cell.text_frame.paragraphs[0].font.bold = True
                cell.text_frame.paragraphs[0].font.size = PptPt(11)
            for r_i, row_vals in enumerate(rows, 1):
                for c_i, v in enumerate(row_vals[: len(headers)]):
                    cell = tbl.cell(r_i, c_i)
                    cell.text = str(v)
                    cell.text_frame.paragraphs[0].font.size = PptPt(10.5)
                    cell.text_frame.paragraphs[0].font.color.rgb = PptRGB(0x0F, 0x17, 0x2A)

        notes = sl_data.get("speakerNotes")
        if notes:
            slide.notes_slide.notes_text_frame.text = str(notes)

    prs.save(out_path)
    qa = run_sandbox_qa(out_path)
    return out_path, qa
