from __future__ import annotations

import json
from email.message import EmailMessage
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import PatternFill, Protection
from openpyxl.worksheet.datavalidation import DataValidation

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"


def generate_f2_200tab_135assets(out_dir: Path) -> Path:
    """F2: 200-tab residential valuation workbook (135 Asset tabs + 50 Region Rollups + 15 Assumptions/Summary)."""
    out = out_dir / "CBRE_Resi_Val_135Assets_200Tabs.xlsx"
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Portfolio_Summary"
    ws_sum.append(["Metric", "Formula / Value"])
    ws_sum.append(["Total Assets", 135])
    ws_sum.append(["Portfolio Gross Rent (£)", "=SUM(Asset_001:Asset_135!D12)"])
    ws_sum.append(["Avg Void Allowance", "=AVERAGE(Asset_001:Asset_135!D14)"])

    # 14 additional assumption/lookup tabs -> total 15 summary/assumption tabs
    for i in range(1, 15):
        ws_a = wb.create_sheet(f"Assumption_Ref_{i:02d}")
        ws_a.append(["Param", "Value"])
        ws_a.append(["UK_CPI_Assumption", 0.0275])
        ws_a.append(["Capex_Inflation", 0.035])

    regions = ["London Zone 1-2", "London Outer", "Manchester", "Birmingham", "Dublin"]
    # 135 asset tabs (Alisha Maria Phillips workflow)
    for i in range(1, 136):
        ws = wb.create_sheet(f"Asset_{i:03d}")
        reg = regions[(i - 1) % len(regions)]
        units = 30 + ((i * 7) % 90)
        gross_rent = units * 24_000
        ws["A1"] = f"Asset_{i:03d}"
        ws["B2"] = "Region"
        ws["D2"] = reg
        ws["B3"] = "Unit Count"
        ws["D3"] = units
        ws["B12"] = "Gross Annual Rent (£)"
        ws["D12"] = gross_rent
        ws["B14"] = "Void Allowance"
        ws["D14"] = 0.03
        ws["B18"] = "Management Fee"
        ws["D18"] = 0.075
        ws["B20"] = "Exit Yield"
        ws["D20"] = 0.0475
        ws["B22"] = "Net Operating Income (£)"
        ws["D22"] = "=D12*(1-D14-D18)"
        ws["B24"] = "Capital Value (£)"
        ws["D24"] = "=D22/D20"

        # Unlock inputs; keep formulas locked for protection test variant
        for addr in ("D12", "D14", "D18", "D20"):
            ws[addr].protection = Protection(locked=False)
        for addr in ("D22", "D24"):
            ws[addr].protection = Protection(locked=True)

    # 50 regional/sub-portfolio rollup tabs -> total = 1 + 14 + 135 + 50 = 200 tabs!
    for r_i in range(1, 51):
        ws_r = wb.create_sheet(f"Region_Rollup_{r_i:02d}")
        start_a = ((r_i - 1) % 45) * 3 + 1
        end_a = min(start_a + 2, 135)
        ws_r["A1"] = f"Sub-Portfolio Rollup {r_i:02d}"
        ws_r["B3"] = f"=SUM(Asset_{start_a:03d}:Asset_{end_a:03d}!D24)"

    assert len(wb.sheetnames) == 200, f"Expected 200 sheets, got {len(wb.sheetnames)}"
    wb.save(out)
    wb.close()
    return out


def generate_f3_multi_workbook(out_dir: Path) -> tuple[Path, Path]:
    """F3: Two separate workbooks with overlapping Summary & Inputs sheet names."""
    p_a = out_dir / "CBRE_Source_Units_A.xlsx"
    p_b = out_dir / "CBRE_Portfolio_Tracker_B.xlsx"

    wb_a = openpyxl.Workbook()
    ws_a = wb_a.active
    ws_a.title = "Summary"
    ws_a.append(["Asset", "Units", "Region", "Occupancy", "Net Rental Income (£)", "Valuation (£)"])
    ws_a.append(["Midtown House", 84, "London Zone 1-2", 0.96, 2_450_000, 51_578_947])
    ws_a.append(["Canary Court", 112, "London Zone 1-2", 0.94, 3_180_000, 66_947_368])
    ws_in_a = wb_a.create_sheet("Inputs")
    ws_in_a["C10"] = 0.0475
    wb_a.save(p_a)
    wb_a.close()

    wb_b = openpyxl.Workbook()
    ws_b = wb_b.active
    ws_b.title = "Summary"
    ws_b.append(["Asset", "Prior NRI (£)", "Updated NRI (£)", "Valuation (£)"])
    ws_b.append(["Midtown House", 2_300_000, None, None])
    ws_b.append(["Canary Court", 3_050_000, None, None])
    ws_in_b = wb_b.create_sheet("Inputs")
    ws_in_b["C10"] = 0.0500
    wb_b.save(p_b)
    wb_b.close()

    return p_a, p_b


def generate_f4_color_coded_programme(out_dir: Path) -> tuple[Path, Path, Path]:
    """
    F4 (Elliot Norris workflow): 200-unit x 36-month construction programme encoded EXCLUSIVELY
    by solid RGB cell fill colors with ZERO values and ZERO formulas in the 7,200 schedule cells.
    Also produces F4_Shifted (+2 month slip on Units 101-150) and ground-truth JSON.
    """
    p_base = out_dir / "CBRE_Dev_Programme_200Units_ColorCoded.xlsx"
    p_shift = out_dir / "CBRE_Dev_Programme_200Units_Shifted.xlsx"
    p_gt = out_dir / "CBRE_Dev_Programme_GroundTruth.json"

    stages = [
        ("Enabling Works", "94A3B8", 2),
        ("Substructure", "3B82F6", 3),
        ("Superstructure", "F59E0B", 5),
        ("Fit-Out", "A855F7", 4),
        ("Practical Completion", "22C55E", 1),
    ]
    months = [f"{2027 + (m // 12)}-{(m % 12) + 1:02d}" for m in range(36)]

    def _build(dest: Path, slip_units_101_150: int) -> dict[str, Any]:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Programme"

        # Legend rows 1-5 (col A = color swatch with empty value, col B = stage name)
        ws["A1"] = "Stage Legend"
        for idx, (sname, hex_col, _) in enumerate(stages, start=2):
            c_sw = ws.cell(row=idx, column=1, value=None)
            c_sw.fill = PatternFill("solid", fgColor=hex_col)
            ws.cell(row=idx, column=2, value=sname)

        # Month header at Row 8
        ws.cell(row=8, column=1, value="Unit ID")
        for m_idx, m_lbl in enumerate(months, start=2):
            ws.cell(row=8, column=m_idx, value=m_lbl)

        gt: dict[str, Any] = {}
        for u in range(1, 201):
            row_idx = 8 + u
            unit_name = f"Unit {u:03d}"
            ws.cell(row=row_idx, column=1, value=unit_name)

            # Phased start offset 0..16 months across 200 units
            base_start = (u - 1) // 12
            if 101 <= u <= 150:
                base_start += slip_units_101_150
            base_start = min(base_start, 20)

            cursor = base_start
            u_gt: dict[str, Any] = {}
            for sname, hex_col, dur in stages:
                fill = PatternFill("solid", fgColor=hex_col)
                start_m = months[cursor]
                end_m = months[cursor + dur - 1]
                for step in range(dur):
                    # CRITICAL: value MUST remain None (blank cell, zero formulas — pure colour!)
                    cell = ws.cell(row=row_idx, column=2 + cursor + step, value=None)
                    cell.fill = fill
                u_gt[sname] = {"start_month": start_m, "end_month": end_m, "duration_months": dur}
                cursor += dur
            gt[unit_name] = u_gt

        wb.save(dest)
        wb.close()
        return gt

    gt_base = _build(p_base, slip_units_101_150=0)
    gt_shift = _build(p_shift, slip_units_101_150=2)
    p_gt.write_text(json.dumps({"base": gt_base, "shifted": gt_shift}, indent=2), encoding="utf-8")
    return p_base, p_shift, p_gt


def generate_f5_land_value_60plots(out_dir: Path) -> Path:
    """
    F5 (Adam Dowsett workflow): 60 land plots with converged iterative VBA circular solver outputs
    + VBA specification sheet for modernisation into auditable Named-Range formulas.
    """
    out = out_dir / "CBRE_Land_Value_60Plots_CircularMacro.xlsx"
    wb = openpyxl.Workbook()
    ws_a = wb.active
    ws_a.title = "Assumptions"
    ws_a.append(["Parameter", "Value"])
    profit_pct = 0.20
    finance_rate = 0.065
    term_yrs = 1.5
    acq_cost_pct = 0.068
    ws_a.append(["Target Profit on Cost", profit_pct])
    ws_a.append(["Annual Finance Rate", finance_rate])
    ws_a.append(["Development Term (Yrs)", term_yrs])
    ws_a.append(["Acquisition Costs (SDLT+Fees)", acq_cost_pct])

    ws_p = wb.create_sheet("Land_Plots")
    ws_p.append(["Plot_ID", "GDV (£)", "Build_Cost (£)", "Prof_Fees (£)", "Legacy_VBA_RLV (£)"])

    for i in range(1, 61):
        gdv = 4_500_000 + i * 185_000
        build = round(gdv * (0.48 + (i % 5) * 0.015), 2)
        fees = round(build * 0.10, 2)
        # Simulate the slow iterative VBA circular solver (50 iterations to converge RLV)
        rlv = gdv * 0.25
        for _ in range(80):
            fin_cost = (rlv * (1.0 + acq_cost_pct) + 0.5 * (build + fees)) * finance_rate * term_yrs
            total_cost_ex_land = build + fees + fin_cost
            target_total_cost = gdv / (1.0 + profit_pct)
            rlv = (target_total_cost - total_cost_ex_land) / (1.0 + acq_cost_pct)
        ws_p.append([f"Plot_{i:02d}", gdv, build, fees, round(rlv, 2)])

    ws_vba = wb.create_sheet("VBA_Macro_Docs")
    ws_vba.append(["Module", "Procedure", "Legacy Circular Logic"])
    ws_vba.append(["ModLandSolver", "Sub SolveResidualLandValue()", "Iterates circular Finance Cost <-> Residual Land Value across 60 plots (5-10 min runtime)."])
    wb.save(out)
    wb.close()
    return out


def generate_f6_protected_template(out_dir: Path) -> Path:
    """
    F6 (CBRE Req #13 Blocker): Password-protected sheet, locked formulas, unlocked blue inputs,
    workbook structure lock, Excel Data Validation list, and VeryHidden admin tab.
    """
    out = out_dir / "CBRE_Protected_Valuation_Template.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Valuation"

    ws["A1"] = "CBRE Password-Protected Valuation Template"
    ws["B8"] = "Headline Rent (£)"
    ws["C8"] = 1_250_000
    ws["D8"] = "=C8/C10"

    ws["B9"] = "Void Allowance"
    ws["C9"] = 0.03
    ws["D9"] = "=C8*(1-C9)"

    ws["B10"] = "Equivalent Yield"
    ws["C10"] = 0.055
    ws["D10"] = "=D9/C10"

    ws["B11"] = "Capex Allowance (£)"
    ws["C11"] = 250_000
    ws["D11"] = "=D10-C11"

    ws["B12"] = "Purchaser Costs (%)"
    ws["C12"] = 0.068
    ws["D12"] = "=D11/(1+C12)"

    ws["B15"] = "Asset Grade (Dropdown)"
    ws["C15"] = "Prime"

    ws["B25"] = "Total Net Valuation (£)"
    ws["D25"] = "=D12"

    # Unlock ONLY blue inputs C8:C12 and C15; lock all formula cells D8:D12 & D25
    for addr in ("C8", "C9", "C10", "C11", "C12", "C15"):
        ws[addr].protection = Protection(locked=False)
    for addr in ("D8", "D9", "D10", "D11", "D12", "D25"):
        ws[addr].protection = Protection(locked=True)

    # Excel Data Validation dropdown on C15
    dv = DataValidation(type="list", formula1='"Prime,Secondary,Tertiary"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(ws["C15"])

    # Enable password-protected worksheet
    ws.protection.sheet = True
    ws.protection.set_password("CBRE-IC-2026")

    # Add VeryHidden admin fee sheet
    ws_hidden = wb.create_sheet("_Admin_Fee_Calc")
    ws_hidden["A1"] = "Internal Fee Margin"
    ws_hidden["B1"] = 0.015
    ws_hidden.sheet_state = "veryHidden"

    # Protect Workbook Structure
    wb.security.lockStructure = True
    wb.save(out)
    wb.close()
    return out


def generate_f7_long_income_monthly(out_dir: Path) -> tuple[Path, Path]:
    """F7 (Samuel Gilbert workflow): Month 1 vs Month 2 long-income portfolio with planted exact variances."""
    p_m1 = out_dir / "CBRE_LongIncome_Portfolio_M1.xlsx"
    p_m2 = out_dir / "CBRE_LongIncome_Portfolio_M2.xlsx"

    base_assets = [
        (f"Asset_{i:02d}", f"Tenant_{chr(64 + ((i - 1) % 10) + 1)}", 500_000 + i * 40_000, 0.050 + (i % 4) * 0.0025, 0.0)
        for i in range(1, 16)
    ]

    def _save_month(dest: Path, rows: list[tuple[str, str, float, float, float]]) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Portfolio_Valuation"
        ws.append(["Asset", "Tenant", "Passing Rent (£)", "Equivalent Yield", "Void/Capex (£)", "Capital Value (£)"])
        for asset, tenant, rent, yld, void_c in rows:
            val = round(rent / yld - void_c, 2)
            ws.append([asset, tenant, rent, yld, void_c, val])
        wb.save(dest)
        wb.close()

    _save_month(p_m1, base_assets)

    m2_assets = []
    for asset, tenant, rent, yld, void_c in base_assets:
        if asset == "Asset_03":  # Rent review +4.2%
            rent = round(rent * 1.042, 2)
        elif asset == "Asset_07":  # Yield expansion +15 bps
            yld = round(yld + 0.0015, 6)
        elif asset == "Asset_12":  # 3-month void cost (£85,000)
            void_c = 85_000.0
        m2_assets.append((asset, tenant, rent, yld, void_c))

    _save_month(p_m2, m2_assets)
    return p_m1, p_m2


def generate_f8_external_ingestion_pack(out_dir: Path) -> tuple[Path, Path, Path]:
    """F8: Messy client tenancy schedule .xlsx, client Outlook .eml with attachment, and native text PDF."""
    p_sched = out_dir / "client_tenancy_schedule_messy.xlsx"
    p_eml = out_dir / "client_email.eml"
    p_pdf = out_dir / "heads_of_terms.pdf"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Client_Raw_Schedule"
    ws["A1"] = "ACME CLIENT HOLDINGS — CONFIDENTIAL TENANCY SCHEDULE Q4 2026"
    ws.merge_cells("A1:F1")
    ws.append([])  # blank row 2
    # Non-standard column names, sq m, quarterly passing rent
    ws.append(["Occupier Name", "Demise / Suite", "Floor Area (sq m)", "Quarterly Passing Rent (£)", "Lease End Date", "Credit Grade"])
    # 4 clean rows
    ws.append(["Meridian Cloud Ltd", "Level 12", 1200, 185000, "2031-12-31", "AA-"])
    ws.append(["Vanguard Legal LLP", "Level 8-9", 2150, 310000, "2030-06-30", "A+"])
    ws.append(["Apex Quantitative", "Level 5", 850, 125000, "2029-03-31", "A"])
    ws.append(["Harbour Retail Co", "Ground 01", 420, 62000, "2028-09-30", "BBB+"])
    # 4 dirty rows (blank expiry, negative area, invalid dropdown rating, another blank expiry)
    ws.append(["Broken Lease Corp", "Level 3", 500, 70000, "", "A"])
    ws.append(["Negative Area Inc", "Basement", -120, 15000, "2029-01-01", "BBB"])
    ws.append(["Bad Rating Partners", "Level 4", 600, 82000, "2030-01-01", "Ultra-Prime"])
    ws.append(["Missing Date & Area", "Level 2", 0, 40000, None, "A-"])
    wb.save(p_sched)
    wb.close()

    # RFC-822 .eml with attached tenancy schedule
    msg = EmailMessage()
    msg["Subject"] = "Updated Q4 Tenancy Schedule — One Midtown UK Portfolio"
    msg["From"] = "client.director@acmeholdings.co.uk"
    msg["To"] = "advisory@cbre.co.uk"
    msg["Date"] = "Thu, 03 Dec 2026 09:42:00 +0000"
    msg.set_content(
        "Hi CBRE team,\n\nPlease find attached our latest tenancy schedule in sq m and quarterly rents. "
        "Can you map this into the valuation workbook ahead of Friday's IC review?\n\nBest,\nClaire"
    )
    msg.add_attachment(
        p_sched.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=p_sched.name,
    )
    p_eml.write_bytes(msg.as_bytes())

    # Minimal valid PDF containing readable Heads of Terms lease clauses
    pdf_bytes = (
        b"%PDF-1.4\n1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n"
        b"2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n"
        b"3 0 obj << /Type /Page /Parent 2 0 R /Contents 4 0 R >> endobj\n"
        b"4 0 obj << /Length 168 >> stream\n"
        b"BT (CBRE HEADS OF TERMS: Tenant Meridian Cloud Technologies | Headline Rent GBP 68.50 psf | Rent Free 9 months | Break Option Year 5 | Tenant Incentive GBP 420,000) Tj ET\n"
        b"endstream endobj\nxref\n0 5\n0000000000 65535 f \ntrailer << /Size 5 /Root 1 0 R >>\nstartxref\n320\n%%EOF\n"
    )
    p_pdf.write_bytes(pdf_bytes)
    return p_sched, p_eml, p_pdf


def generate_audit_errors_planted(out_dir: Path) -> Path:
    """Workbook with all 7 explicit Excel errors + silent hardcoded override + truncated SUM + circular loop."""
    out = out_dir / "CBRE_Audit_Errors_Planted.xlsx"
    wb = openpyxl.Workbook()

    errors = [
        ("Tab_Ref", "#REF!"),
        ("Tab_Div0", "#DIV/0!"),
        ("Tab_Val", "#VALUE!"),
        ("Tab_Name", "#NAME?"),
        ("Tab_NA", "#N/A"),
        ("Tab_Num", "#NUM!"),
        ("Tab_Spill", "#SPILL!"),
    ]
    for idx, (tname, err_tok) in enumerate(errors):
        ws = wb.active if idx == 0 else wb.create_sheet(tname)
        ws.title = tname
        ws["A1"] = f"Planted {err_tok} test"
        ws["B2"] = err_tok

    # Silent errors sheet: hardcoded override in contiguous formula row + truncated SUM
    ws_s = wb.create_sheet("Silent_Errors")
    ws_s["A5"] = "Rent Roll Forecast"
    ws_s["B5"] = "=100*1.03"
    ws_s["C5"] = "=B5*1.03"
    ws_s["D5"] = "=C5*1.03"
    ws_s["E5"] = 999999  # Hardcoded override sandwiched in formula row!
    ws_s["F5"] = "=E5*1.03"
    ws_s["G5"] = "=F5*1.03"

    # Truncated SUM: rows 10..19 have numbers, row 20 sums C10:C18 (skipping C19!)
    for r in range(10, 20):
        ws_s[f"C{r}"] = 1000 * r
    ws_s["C20"] = "=SUM(C10:C18)"

    # Circular reference loop
    ws_c = wb.create_sheet("Circular_Loop")
    ws_c["A1"] = "=C1*0.05"
    ws_c["B1"] = "=A1+100"
    ws_c["C1"] = "=B1*1.1"

    wb.save(out)
    wb.close()
    return out


def generate_all_fixtures(out_dir: Path = FIXTURES_DIR) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    f2 = generate_f2_200tab_135assets(out_dir)
    f3_a, f3_b = generate_f3_multi_workbook(out_dir)
    f4_base, f4_shift, f4_gt = generate_f4_color_coded_programme(out_dir)
    f5 = generate_f5_land_value_60plots(out_dir)
    f6 = generate_f6_protected_template(out_dir)
    f7_m1, f7_m2 = generate_f7_long_income_monthly(out_dir)
    f8_sched, f8_eml, f8_pdf = generate_f8_external_ingestion_pack(out_dir)
    f_err = generate_audit_errors_planted(out_dir)
    return {
        "F2": f2,
        "F3_A": f3_a,
        "F3_B": f3_b,
        "F4_Base": f4_base,
        "F4_Shifted": f4_shift,
        "F4_GT": f4_gt,
        "F5": f5,
        "F6": f6,
        "F7_M1": f7_m1,
        "F7_M2": f7_m2,
        "F8_Schedule": f8_sched,
        "F8_EML": f8_eml,
        "F8_PDF": f8_pdf,
        "F_Errors": f_err,
    }


if __name__ == "__main__":
    created = generate_all_fixtures()
    for k, v in created.items():
        print(f"{k}: {v}")
