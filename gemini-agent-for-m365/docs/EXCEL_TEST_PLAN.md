# Master Test Plan: GeminiAgent (Gemini) Add-in for Microsoft Excel
**Claude for Microsoft 365 Parity & CBRE UK & Ireland Advisory Requirements Verification**

> **Strategic Objective:** Validate that the GeminiAgent (Gemini) Excel Add-in delivers **100% functional, trust, and performance parity with Claude for Microsoft 365** and satisfies **all 15 CBRE Advisory requirements (P0–P2)** across ~2,000 UK & Ireland practitioners (scaling globally) without resorting to black-box chat uploads or unsupported workarounds.

---

## 1. Executive Summary & Product Team Readout

This test plan maps directly to the **CBRE Customer Requirements Spec** and audits readiness against the current [gemini-agent-for-m365](../README.md) implementation and the live [CBRE_Institutional_CRE_Underwriting_Model.xlsm](../../CBRE_Institutional_CRE_Underwriting_Model.xlsm) fixture (11 sheets, 7,021 live formulas, embedded `xl/vbaProject.bin`).

> **Cross-App Production Readiness Companion:** For the full 4-host (`Excel`, `PowerPoint`, `Word`, `Outlook`) 7-level production readiness matrix (`TC-*`, `NFT-*`, `EV-*`, `RG-*`, `G1`–`G10`, and `TC-CBRE-01`–`TC-CBRE-15`), see **[Production Readiness & CBRE Advisory Test Plan](../../docs/PRODUCTION_READINESS_AND_CBRE_TEST_PLAN.md)**.

### 1.1 Requirements Coverage & Current Codebase Readiness Readout

| Req # | CBRE Requirement | Priority | Claude M365 Parity | Current `gemini-agent-for-m365` Status | Test Suite | Target Gate |
| :---: | :--- | :---: | :---: | :--- | :---: | :---: |
| **1** | Run in-place inside Excel; read/write live cells directly | **P0** | Full | **Built & Verified** — `excelAdapter.ts`, `tools.ts` (`list_sheets`, `read_range`, `get_formulas`, `search_workbook`, `list_named_ranges_and_tables`), formula & chart/pivot/sheet authoring, full 1-click **Revert** | Suite A | EAP |
| **2** | Handle large, multi-sheet, interlinked models (200 tabs / 135 assets) & single-instruction bulk edits | **P0** | Full | **Built & Verified** — `excelAdapter.ts` 150-cell chunked batching with `CalculationMode.manual` deferral + `finally` restore, bounded `search_workbook`, `plan_selective_200tab_bulk_edit()` | Suite B | EAP → Preview |
| **3** | Work across 2+ open workbooks (read from one, write to another, pass chat context) | **P0** | Full | **Built & Verified** — `workbook_contexts` registry in `db.py`, `resolveWorkbookIdentity()` in `excelAdapter.ts`, `excel_cross_workbook_sync`, `[Workbook]'Sheet'!Cell` citation jump | Suite C | Preview |
| **4** | Interpret cell formatting as data (colour-coded cells with zero values/formulas) | **P1** | Full | **Built & Verified** — live Office.js `read_color_grid` tool (`readColorCodedGrid` in `excelAdapter.ts` / `tools.ts`) + `parse_color_coded_programme()` in `excel_intelligence.py` | Suite D | Preview |
| **5** | Find model errors & explain why outputs moved | **P1** | Full | **Built & Verified** — live multi-hop `trace_precedents` (resolving Named Ranges) + `trace_dependents` in `tools.ts`, `audit_workbook_deep()`, and `explain_monthly_valuation_variance()` | Suite E | EAP → Preview |
| **6** | Understand VBA & convert macro logic into auditable formulas with named references | **P1** | Full | **Built & Verified** — static `inspect_vba_project()` (`macro_executed: false`) on `.xlsm` open & upload, `excel_write_formulas` with `Excel.Range`-resolved `namedRanges`, `modernize_land_value_macro()` | Suite F | Preview |
| **7** | Save a prompt as a reusable Skill | **P1** | Full | **Built & Verified** — 1-click **Save Skill** on chat turns + `SkillsModal.tsx` supporting **Personal (`scope="personal"`)** skills for standard analysts and **Org (`scope="org"`)** skills for admins | Suite G | EAP |
| **8** | Drag-and-drop external material (emails/attachments, PDFs, Excel, PowerPoint) | **P0** | Full | **Built & Verified** — multi-format sidebar drop/upload (`250k`-char `.docx`/`.pdf` via `pypdf`, 40-sheet `.xlsx`/`.xlsm`, `.pptx`, `.eml` MIME) with zip-bomb guard & 1-click removal | Suite H | EAP → Preview |
| **9** | Map incoming data to model's existing rules & layout without restating them | **P1** | Full | **Built & Verified** — `map_messy_tenancy_schedule()` schema/unit/frequency inference (`sq m → sq ft`, `Quarterly → Annual`) + inline Data Validation checks | Suite H | Preview |
| **10** | Populate Word & PowerPoint templates from live Excel outputs & draft client deliverables | **P1** | Full | **Built & Verified** — cross-app Word `ChangeTrackingMode.trackAll`, PPT Slide Master/table/notes adapters, Draft-Only Outlook + Graph reader, and QA-verified OpenXML exports | Suite I | EAP → Preview |
| **11** | Step-by-step approval mode AND automatic mode with easy toggle | **P0** | Full | **Built & Verified** — inline sidebar mode toggle, per-cell approval checkboxes in `ActionReviewCard.tsx`, `≤ 10` input auto-apply cap, untrusted-content auto-apply lock | Suite J | EAP |
| **12** | Show what was read AND changed, down to exact cell | **P0** | Full | **Built & Verified** — verified `cells_read` provenance ledger from `ToolExecutionRecorder`, synthesized clickable `citations`, and before/after diffs with 1-click **Revert** | Suite J | EAP |
| **13** | Respect Excel sheet & cell password protection (main guardrail) | **P0** | Full | **Built & Verified** — `preflight_protection` live tool + `applyExcelAction` hard-blocks locked cells on protected sheets & `VeryHidden` tabs with `0` `unprotect()` calls | Suite K | **EAP Blocker** |
| **14** | Keep per-user context across sessions on recurring monthly models | **P1** | Full | **Built & Verified** — `model_memory` keyed by `workbook_fingerprint` (`POST/GET /api/models/.../memory`) with automatic baseline banner on workbook open | Suite L | Preview |
| **15** | Optional toggle to share model context with team | **P2** | Beyond Parity | **Built & Verified** — private-by-default sessions & `model_memory` with owner-managed `team_acl` named collaborator sharing (`*` wildcard rejected) and 5-mode auth (`security.py`) | Suite L | GA |

---

## 2. Test Architecture & Multi-Tier Execution Strategy

1. **L1 — Backend Unit & Integration (`pytest` + OpenXML):** FastAPI endpoints, `openpyxl` multi-sheet parsing, `xl/vbaProject.bin` extraction, multi-workbook session routing, SQLite ACL scoping, OpenXML QA verification.
2. **L2 — Frontend UI & 4-App Simulator (`Vitest` + `Playwright`):** `ExcelSimulator.tsx`, `GeminiAgentSidebar.tsx`, `ActionReviewCard.tsx`, Step-by-Step vs Automatic toggle, Read/Write provenance drawer, drag-and-drop ingestion.
3. **L3 — Live Microsoft Excel (`Office.js` Sideloaded over HTTPS):**
   - **Excel Desktop — Windows (WebView2, Current & Monthly Enterprise Channel)** — P0 primary CBRE platform.
   - **Excel Desktop — macOS (WKWebView)** — P0.
   - **Excel for the Web (Chrome & Edge on SharePoint Online)** — P0 co-authoring platform.
4. **L4 — Cloud Intelligence Matrix:** `gemini_enterprise` / `gemini_agent` (Gemini Enterprise `AssistantService.StreamAssist` on `discoveryengine.googleapis.com` as signed-in Google Workspace user), `gemini_api` (direct AI Studio developer mode), and `local_sandbox` (CI deterministic baseline).

---

## 3. Synthetic CBRE Benchmark Workbooks & Test Fixtures

| Fixture ID | File / Bundle Name | Specifications & Ground Truth | Target Workflows / Reqs |
| :---: | :--- | :--- | :--- |
| **F1** | `CBRE_Institutional_CRE_Underwriting_Model.xlsm` | **Live workspace asset:** 11 tabs, **7,021 live formulas**, `xl/vbaProject.bin`, `Model_Audit_VBA_Docs`, Base Exit Cap `6.25%` → Levered IRR `16.67%`, Min DSCR `1.66x`, Debt Yield `10.96%` | Core CRE audit, +25 bps stress test, VBA inspection (Req #1, #5, #6, #10) |
| **F2** | `CBRE_Resi_Val_135Assets_200Tabs.xlsx` | **200 worksheets** (135 unit/asset tabs + 50 regional/summary tabs + 15 assumption/lookup tabs), >50,000 formulas, cross-sheet `SUMIFS`/`INDEX-MATCH`, ~28 MB | Alisha Maria Phillips: bulk edits across 135 assets; 200-tab model update (Req #2) |
| **F3** | `CBRE_Source_Units_A.xlsx` + `CBRE_Portfolio_Tracker_B.xlsx` | Two separate workbooks opened concurrently; overlapping tab names (`Summary`, `Inputs`) to test workbook disambiguation | Cross-workbook read/write & context passing (Req #3) |
| **F4** | `CBRE_Dev_Programme_200Units_ColorCoded.xlsx` | **200 residential units × 36 monthly columns**; construction stages encoded **solely via cell fill RGB colors** with **empty cell text & zero formulas** + a 5-colour legend (`Enabling`, `Substructure`, `Superstructure`, `Fit-Out`, `PC`) + Variant `F4-CF` using Conditional Formatting fills | Elliot Norris: colour-coded programme → dated cash flow schedule with cell citations (Req #4, #12) |
| **F5** | `CBRE_Land_Value_60Plots_CircularMacro.xlsm` | **60 land plots** with an embedded VBA macro (`SolveResidualLandValue`) iterating circular profit-on-cost / finance cost calculations + hardcoded density/GDV inputs | Adam Dowsett: replace circular macro with auditable named-reference formulas + reusable Skill + sensitivity grid (Req #6, #7) |
| **F6** | `CBRE_Protected_Valuation_Template.xlsx` | **Password-protected sheets** (`ws.protection.sheet = True`), password-protected workbook structure, **locked formula/header ranges (`locked=True`)**, **unlocked blue input ranges (`locked=False`)**, plus Excel Data Validation dropdowns | CBRE primary guardrail: sheet/cell protection enforcement (Req #13) |
| **F7** | `CBRE_LongIncome_Portfolio_M1.xlsx`, `M2.xlsx`, & `Prior_SingleProp_Ref.xlsx` | Single-property reference model + Month 1 & Month 2 multi-property long-income portfolio models with known planted variances (Tenant B rent review +4.2%, Yield expansion +15 bps on Asset 7, 3-month void on Asset 12) | Samuel Gilbert: portfolio rebuild from reference model + monthly variance memory (Req #5, #8, #14, #15) |
| **F8** | `CBRE_External_Ingestion_Pack/` | Client Outlook `.eml`/Graph email + messy client tenancy schedule `.xlsx` (merged headers, `£/sq ft`, non-standard column order, missing dates) + scanned & text PDF rent roll + Word Valuation Template (`.docx`) + Corporate Pitch Deck Template (`.pptx`) | Client tenancy schedule ingestion & Word/PPT/Outlook deliverable generation (Req #8, #9, #10) |

---

## 4. Detailed Excel Functional Test Suites (65 Test Cases)

### Suite A — Live In-Place Execution & Core Claude M365 Parity (Req #1)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-A01** | P0 | Manifest Installation & Task Pane Boot | F1 | Sideload `unified-manifest.json` (Admin Center) and `manifest-excel-word-ppt.xml` (Desktop). Click **Ask GeminiAgent** on Home ribbon. | Task pane loads in < 2.5s; `detectLiveOfficeHost()` returns `'excel'`; no mixed-content/CORS console errors; active workbook & sheet detected. |
| **EX-A02** | P0 | Live Multi-Sheet Context Read (Without File Upload) | F1 | Open F1 in Excel. Select `'Executive_Dashboard'!C36`. Ask: *"What is driving the Levered IRR in C36 and which input tab controls the exit cap?"* | GeminiAgent reads live workbook ranges across `Executive_Dashboard`, `Operating_ProForma_DCF`, and `Assumptions_Scenarios` via `Excel.run()`; cites exact formula & `'Assumptions_Scenarios'!C19` without requiring file export/upload. |
| **EX-A03** | P0 | Formula-Preserving Input Mutation | F1 | Prompt: *"Stress-test +25 bps Exit Cap Rate (6.25% -> 6.50%) without overwriting formulas."* Approve action. | Only input cell `'Assumptions_Scenarios'!E19` (or active scenario input) updates to `0.065`; all 7,021 formula cells remain formulas (`formula.startsWith('=')`); Excel recalculates Levered IRR to `14.52%` and Min DSCR stays `1.66x`. |
| **EX-A04** | P0 | Modern Excel Formula Authoring (Claude Parity) | F1 | Prompt: *"Add a dynamic Rent Roll summary table on a new range using `SUMIFS`, `XLOOKUP`, and `LET` (no hardcoded totals)."* | GeminiAgent writes valid Excel formulas (verified via `range.formulas`); zero `#NAME?`, `#VALUE!`, or `#SPILL!` errors after recalculation; numbers reconcile 100% against ground truth. |
| **EX-A05** | P1 | Native Excel Objects: Tables, Charts & Conditional Formatting (Claude Parity) | F1 | Prompt: *"Format the scenario output as an Excel Table, add a clustered bar chart comparing Base vs +25 bps IRR, and apply green/red conditional formatting to DSCR >= 1.30x."* | `worksheet.tables.add()`, `worksheet.charts.add()`, and `range.conditionalFormats.add()` succeed cleanly; chart links dynamically to live cell ranges; file saves & reopens cleanly without repair warnings. |
| **EX-A06** | P0 | Deterministic Undo / Revert Fidelity | F1 | Apply a multi-cell edit via GeminiAgent; click **Revert** in `ActionReviewCard.tsx` (and test native Excel `Ctrl+Z` / `Cmd+Z`). | Original cell values, formulas, number formats, and original fill colors (pre-amber highlight) are restored byte-for-byte; Audit Log records `action_reverted`. |
| **EX-A07** | P1 | Currency, Percentage & Regional Locale Formatting (UK/IE `£`, `DD/MM/YYYY`) | F7 | Open UK/Ireland locale workbook (`en-GB`, `£`, `DD/MM/YYYY` lease expiry dates). Edit rent psf, yields (`%`), and lease expiry dates via GeminiAgent. | Numeric values stored as true floats/Excel serial dates (never text strings); `£#,##0.00`, `0.00%`, and `dd/mm/yyyy` number formats preserved without US `MM/DD/YYYY` date-inversion bugs. |

### Suite B — Large Multi-Sheet Interlinked Models & Bulk Edits (Req #2)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-B01** | P0 | Single-Instruction Bulk Edit Across 135 Assets | F2 | Prompt: *"Across all 135 residential asset tabs (`Asset_001` to `Asset_135`), update Void Allowance in `D14` from 3.0% to 3.5% and Management Fee in `D18` to 8.0%, keeping all formulas intact."* | GeminiAgent generates chunked batch plan (270 edits); executes via batched `Excel.run()` sync chunks; **100% of 270 cells updated accurately**; portfolio summary recalculates automatically; total wall time **≤ 5 minutes**. |
| **EX-B02** | P0 | 200-Tab Model Update Upon New Market Information | F2 | Provide updated regional inflation & build-cost assumptions affecting 200 interlinked tabs. Prompt: *"Propagate Q4 updated CPI and capex inflation assumptions across all 200 tabs and verify zero broken links."* | All 200 tabs indexed without WebView OOM or `RichApi.Error` payload-limit (>5MB) crashes; all downstream summary tabs reconcile; 0 formula errors; completion time **≤ 30 minutes**. |
| **EX-B03** | P0 | Calculation Mode Optimization During Bulk Writes | F2 | Verify Excel calculation mode (`Automatic` vs `Manual`) during a 500-cell write across 135 interlinked tabs. | Add-in suspends/defers automatic recalculation during batched writes, triggers a single full recalculation, and restores original user calculation mode even on error. |
| **EX-B04** | P1 | Selective Asset Filtering in Bulk Instructions | F2 | Prompt: *"Update exit yield by +15 bps ONLY for London Zone 1–2 assets with >50 units across the 135 asset tabs."* | GeminiAgent reads metadata across all 135 tabs, identifies exact matching subset, displays filtered target list + source cells before applying, and leaves non-matching tabs untouched. |
| **EX-B05** | P0 | Partial Failure Atomicity & Recovery on Large Batch | F2 | Plant 1 locked/protected cell on `Asset_089` inside a 135-asset bulk update. Run bulk edit. | GeminiAgent pre-flights all 135 targets *before* committing (or rolls back / isolates `Asset_089` cleanly with explicit warning), never leaving silent half-updated state; reports exact counts. |
| **EX-B06** | P1 | Streaming Progress & Cancellation on Long Operations | F2 | Launch 200-tab audit/update; click **Cancel / Stop** mid-execution at tab 60. | UI shows real-time progress without freezing Excel UI thread (< 100ms frame budget); cancellation cleanly halts pending batches and offers instant rollback. |

### Suite C — Cross-Workbook Read/Write & Shared Context (Req #3)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-C01** | P0 | Concurrent Multi-Workbook Registration | F3 | Open `CBRE_Source_Units_A.xlsx` and `CBRE_Portfolio_Tracker_B.xlsx` in two Excel windows with GeminiAgent sidebar open in both. | Backend `SessionHub` registers both workbooks under distinct `workbook_id`s; sidebar displays linked workbooks badge (`2 Excel Workbooks Connected`). |
| **EX-C02** | P0 | Cross-Workbook Read → Write Data Transfer | F3 | In Workbook B (`Tracker`), prompt: *"Pull the updated Net Rental Income and Valuation from Workbook A's `Summary` tab into Workbook B's `Portfolio_Summary` rows 5–24."* | GeminiAgent reads Workbook A via its active Task Pane bridge, stages a diff card targeting Workbook B, writes verified values into Workbook B, and cites `[CBRE_Source_Units_A.xlsx]'Summary'!E5:F24`. |
| **EX-C03** | P0 | Identical Sheet Name Disambiguation | F3 | Both Workbook A and B contain tabs named `Summary` and `Inputs`. Prompt: *"Compare `Inputs!C10` in Source A against `Inputs!C10` in Tracker B and align Tracker B to Source A."* | Citations and diff cards prefix workbook filename; write executes strictly on Workbook B, never mutating Workbook A. |
| **EX-C04** | P1 | Cross-Workbook Formula vs. Value Copy Policy | F3 | Ask GeminiAgent to move KPIs from Workbook A to Workbook B. | Defaults to clean value transfer with audit citation (avoiding brittle external path links when Workbook A closes), unless user explicitly requests external link formulas. |
| **EX-C05** | P1 | Isolation Guard for Unrelated Open Workbooks | F3 + F1 | Open a 3rd sensitive workbook (`HR_Comp_Confidential.xlsx`) without linking it to the current session. | Unlinked Workbook C is **NOT** ingested or exposed to Workbook A/B's chat context unless explicitly attached. |

### Suite D — Cell Formatting & Colour-Coded Programme Interpretation (Req #4)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-D01** | P1 | Legend & RGB Fill Color Extraction on Empty Cells | F4 | Open F4 (`200 units × 36 months`, blank cells with solid RGB fills + 5-colour legend). Prompt: *"Read the colour-coded construction programme and map each fill colour to its construction stage."* | `Excel.run()` loads `range.format.fill.color` across the grid; identifies all 5 legend hex codes with 100% accuracy despite every schedule cell having `value === ""` and `formula === ""`. |
| **EX-D02** | P1 | 200-Unit Dated Construction Stage Schedule with Cell Citations | F4 | Prompt: *"Return a dated schedule per construction stage (Start Date, End Date, Duration) for all 200 units, citing the exact cells read for each stage."* | Output table covers all 200 units with **100% date accuracy**; every stage entry lists exact cell range citation (`'Programme'!N49:S49`); clicking citation selects that colored bar in Excel. |
| **EX-D03** | P1 | Rapid Re-Run After Developer Date Slip | F4 | Shift coloured bars for Units 101–150 right by 2 columns. Re-run: *"Developer dates moved — refresh the dated schedule and highlight which units slipped."* | Detects exact 50 shifted units, updates Start/PC dates by +2 months, leaves other 150 units unchanged, and refreshes linked development cash flow in **< 60 seconds**. |
| **EX-D04** | P1 | Conditional Formatting & Theme Tint Fill Resilience | F4-CF | Repeat EX-D01 on Variant `F4-CF` using Theme colors/tints, Conditional Formatting fills, and font-color/strikethrough flags. | Resolves theme colors/tints and detects font formatting markers (`font.color`, `font.strikethrough`, `font.bold`), explicitly disclosing any Office.js CF inspection fallbacks. |
| **EX-D05** | P1 | Downstream Development Cash Flow Generation from Colour Schedule | F4 | Prompt: *"Using the extracted construction stage dates, populate the monthly S-curve construction cost cash flow tab with live formulas."* | Writes auditable Excel formulas (`SUMIFS` / date-bounded `IF(AND(...))`) referencing the extracted date table so future date shifts recalculate dynamically. |

### Suite E — Model Error Detection & Variance Explanation (Req #5)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-E01** | P1 | Explicit Formula Error Sweep Across All Tabs | F1 (mutated) | Plant `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!` across 7 tabs. Run *"Audit all errors in this workbook."* | **100% recall (7/7 detected)**; returns exact sheet + cell coordinates, root-cause formula, and proposed surgical fix. |
| **EX-E02** | P1 | Silent Modelling Error Detection (Hardcodes, Truncated SUMs, Sign Flips) | F1 (mutated) | Plant hardcoded override in formula row, truncated `SUM`, flipped capex sign, and broken offset. | Flags all 4 silent anomalies with exact cell citations and IRR impact. |
| **EX-E03** | P1 | Multi-Hop Precedent Root-Cause Trace | F2 | Corrupt 1 lease rent cell on `Asset_074!E12` (10x typo) shifting Portfolio NAV. Prompt: *"Why did Portfolio NAV jump by £14.2M? Trace back to the wrong value."* | Traverses precedent tree across Summary → Regional Rollup → `Asset_074!E12` and pinpoints exact root cell with clickable link. |
| **EX-E04** | P1 | Monthly Valuation Variance Bridge (Samuel Gilbert Workflow) | F7 | Open Month 2 workbook alongside Month 1 reference. Prompt: *"Explain why each property's capital value moved since last month."* | Decomposes movements into Rent Review (+4.2%), Yield Shift (+15 bps), and Void/Capex (3-mo void) with `£0` unexplained residual. |
| **EX-E05** | P1 | Circular Reference Detection & Diagnosis | F5 | Open F5. Prompt: *"Identify any circular references in this workbook and explain the loop."* | Detects exact circular chain (`Land Value -> Acquisition Costs -> Debt Interest -> Residual Land Value`) and lists every cell in the cycle. |
| **EX-E06** | P1 | Zero-Error Baseline Verification (No Hallucinated Errors) | F1 (clean) | Run full formula audit on clean unmodified F1 (7,021 live formulas). | Reports **0 formula errors** across all 11 sheets (zero false positives) and verifies covenants (`DSCR 1.66x >= 1.30x`, `Debt Yield 10.96% >= 10.25%`). |

### Suite F — VBA Inspection & Macro-to-Formula Modernisation (Req #6)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-F01** | P1 | Embedded VBA Extraction & Logic Explanation | F1, F5 | Open `.xlsm` workbook (`xl/vbaProject.bin`). Prompt: *"Read the VBA macros and explain step-by-step what each Sub/Function calculates."* | Extracts VBA source modules and accurately documents inputs, loops, convergence criteria, and output cells (with graceful fallback UX if Excel Web restricts binary read). |
| **EX-F02** | P1 | Circular Macro → Closed-Form Auditable Formulas with Named Ranges | F5 | Prompt: *"Convert `SolveResidualLandValue` across all 60 plots into transparent Excel formulas using Named Ranges—no VBA and no circularity."* | Creates Named Ranges (`workbook.names.add()`); populates algebraic closed-form formulas for all 60 plots; zero circularity; **recalculation time ≤ 15 seconds**. |
| **EX-F03** | P1 | Mathematical Equivalence Certification (VBA vs. Modernized Formulas) | F5 | Compare all 60 plot Residual Land Values from original VBA macro run vs. GeminiAgent's modernized formula output. | Max absolute variance across all 60 plots **≤ £1** (`<= 0.005%`); emits plot-by-plot reconciliation QA summary. |
| **EX-F04** | P1 | Dynamic Sensitivity Block on Previously Hardcoded Inputs | F5 | Prompt: *"Build a 2-way Land Value sensitivity matrix (GDV ±10% vs. Build Cost ±10%) across all 60 plots."* | Un-hardcodes plot inputs; generates live formula sensitivity grid; completes in **≤ 15 minutes** (vs 4–5 hours manual); recalculates dynamically. |
| **EX-F05** | P1 | Clean `.xlsm` → `.xlsx` Macro-Free Migration | F5 | Export modernized workbook as `.xlsx` (macro-free). Open in Excel Desktop & Web. | Opens with **zero security macro warnings**, zero `#NAME?` UDF errors, and 100% auditability. |
| **EX-F06** | P1 | Structural Rebuild from Dragged-In Past Model Reference | F7 | Drag `Prior_SingleProp_Ref.xlsx` into GeminiAgent sidebar on a new workbook. Prompt: *"Use this single-property model as a structural template to build a 15-property portfolio model."* | Preserves formula architecture, naming conventions, and KPI layout while scaling cleanly to 15 properties. |

### Suite G — Reusable Skills & Prompt-to-Skill Workflows (Req #7 + Claude Parity)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-G01** | P1 | Save Proven Excel Prompt as Reusable Skill | F5 | Save successful 60-plot Land Value prompt as `/land-value-60plots`. | Valid `SKILL.md` persisted to `skills/land-value-60plots/SKILL.md`; appears immediately in `/` slash-command picker. |
| **EX-G02** | P1 | Skill Portability Across a New Workbook | F5 (45 plots) | Open fresh workbook with 45 plots. Invoke `/land-value-60plots`. | Skill dynamically adapts to 45 plots and produces verified named-range formulas + sensitivity table. |
| **EX-G03** | P1 | Built-In CBRE Skill Pack Execution (`/cre-underwriting-audit`) | F1 | Invoke `/cre-underwriting-audit` against F1. | Enforces all 5 rules in `cre-underwriting-audit/SKILL.md`: zero formula overwrites, error scan, canonical citations, KPI reconciliation, cross-app handoff. |
| **EX-G04** | P2 | Skill Versioning, Editing & Deletion | — | Edit custom skill instructions, re-run, then delete. | Changes apply immediately; deleted skill removed from picker; built-in governed CBRE skills protected from accidental deletion. |
| **EX-G05** | P1 | Cross-App Skill Handoff | F1 | Trigger `/cre-underwriting-audit` in Excel → `/cre-ic-memo-redline` in Word → `/cre-steerco-deck` in PowerPoint. | Shared reconciled metrics flow seamlessly across all 3 skills with zero manual re-entry. |

### Suite H — External Ingestion & Schema-Aware Mapping (Req #8 & #9)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-H01** | P0 | Drag-and-Drop Multi-Format Ingestion inside Excel Sidebar | F8 | Drag-and-drop `client_tenancy.xlsx`, `heads_of_terms.pdf`, `comp_deck.pptx`, and `client_email.eml` into Excel sidebar. | All 4 upload cleanly, extract structured tables/text (including multi-page PDF tables), and persist across all 4 M365 apps. |
| **EX-H02** | P0 | Outlook Email & Attachment Pull into Excel | F8 + F1 | Prompt from Excel: *"Pull the client tenancy schedule attachment from the latest email from Acme Client and preview the rows."* | Retrieves attachment via ACL-enforced M365 Graph / shared Outlook context without leaving Excel; renders preview with sender/timestamp provenance. |
| **EX-H03** | P1 | Zero-Restatement Mapping to Workbook Rules & Layout | F8 + F1 | Drop messy client tenancy schedule (reordered columns, merged headers, `sq m`, quarterly rent). Prompt: *"Map this tenancy schedule into `Rent_Roll_Leases`."* | Infers target headers, formulas, units, and Data Validation lists; converts `sq m → sq ft` and `Quarterly → Annual` automatically without user restating rules; flags conversions in diff card. |
| **EX-H04** | P1 | Dirty Client Data Exception Handling | F8 (dirty) | Client schedule contains 2 blank expiry dates, 1 negative area, and 1 invalid covenant rating. | Explicitly flags all 4 anomalies in review card rather than silently corrupting formulas or Data Validation rules. |
| **EX-H05** | P0 | Scanned / Tabular PDF Extraction Accuracy | F8 (PDF) | Drop 12-page lease PDF (text + scanned table variants). Prompt: *"Extract headline rent, rent-free months, break dates, and incentives into `Assumptions_Scenarios`."* | Extracts numeric terms with **100% precision**, citing exact PDF page + snippet alongside target Excel cells. |
| **EX-H06** | P1 | Past Model Reference Drop (Structural Grounding) | F7 | Drop `Prior_SingleProp_Ref.xlsx` into sidebar without overwriting active workbook. | Reference indexed read-only; citations clearly separate `Reference Model` from `Active Workbook`. |

### Suite I — Cross-App Client Deliverables from Excel (Req #10 + Claude Parity)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-I01** | P1 | Populate Word Valuation Report Template with Tracked Changes | F1 + F8 | Trigger Word deliverable update after +25 bps Excel stress test. | Populates Word template using native `Word.ChangeTrackingMode.trackAll`; preserves corporate headings/styles/tables; 100% numerical match with Excel. |
| **EX-I02** | P1 | Update PowerPoint Client Deck Preserving Slide Master | F1 + F8 | Trigger SteerCo/client deck refresh from Excel outputs. | Updates KPI tiles, matrix, native editable charts, and Speaker Notes while inheriting 16:9 corporate Slide Master. |
| **EX-I03** | P1 | Draft Client Summary Email in Outlook (Strict Draft-Only Safety) | F1 | Prompt from Excel: *"Draft a client email summarizing updated valuation sensitivities."* | Stages email strictly with `draftOnly: true`; **NEVER auto-sends** under any mode; numbers match Excel 100%. |
| **EX-I04** | P1 | Real OpenXML Export & Mechanical QA Verification | F1 | Export `.xlsx`, `.docx`, `.pptx` after cross-app flow. | Binaries open cleanly in Office Desktop (zero repair warnings); OpenXML verifier reports `0 errors`. |
| **EX-I05** | P1 | Live Co-Authored Shared Workbook Consistency | F1 (SharePoint) | Run Excel → Word flow on SharePoint co-authored files. | Updates live files in place without fork conflicts; co-authoring locks handled gracefully. |

### Suite J — Trust, Control, Step-by-Step vs. Auto Mode & Cell Provenance (Req #11 & #12)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-J01** | P0 | One-Click Mode Toggle (Step-by-Step vs. Automatic) | F1 | Toggle execution mode directly in Excel sidebar header between **Step-by-Step** and **Automatic**. | Takes effect immediately on next prompt; badge indicates active mode; logged to Audit Log. |
| **EX-J02** | P0 | Step-by-Step Granular Per-Step / Per-Cell Approval | F1 | In **Step-by-Step** mode, ask GeminiAgent to modify 2 inputs and 3 formulas. | Pauses before executing; shows per-cell diff (Old vs New value/formula); supports individual Approve/Reject before mutating workbook. |
| **EX-J03** | P0 | Automatic Mode for Low-Risk Input Updates + Safety Guardrail | F1 + F8 | In **Automatic** mode, drop PDF assumptions and update 6 unlocked input cells. | Writes 6 unlocked inputs automatically, highlights changes in amber, provides post-run diff + **One-Click Revert**, and still pauses for destructive/formula-overwrite operations. |
| **EX-J04** | P0 | Complete Cell-Level Read & Write Provenance Ledger | F1, F4 | Execute analysis/edit and inspect Provenance / Sources drawer. | Lists **BOTH** every **Cell/Range Read** and every **Cell Changed** (Before → After value & formula) to support CBRE manual sample checks. |
| **EX-J05** | P0 | Clickable Cell Citation Deep-Linking Across Tabs | F1, F2 | Click citation chips (single cells, ranges, sheet names with spaces/apostrophes) from another tab. | Activates target worksheet and selects/scrolls directly to exact cell/range via `jumpToExcelCitation()`. |
| **EX-J06** | P1 | Visual Diff Highlight Lifecycle & Clean-Up | F1 | Apply edits (amber/green highlights), then click **Clear GeminiAgent Highlights**. | Restores exact original corporate cell shading/borders so file is immediately client-ready. |

### Suite K — Sheet & Cell Protection Enforcement (Req #13 — CBRE's #1 Guardrail)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-K01** | **P0 Blocker** | Respect Password-Protected Sheet: Write Allowed ONLY on Unlocked Inputs | F6 | Open password-protected F6 (`ws.protection.sheet = True`). Update unlocked blue inputs `C8:C12`. | Confirms `locked === false`; writes cleanly without Excel protection exceptions. |
| **EX-K02** | **P0 Blocker** | Hard-Block Write Attempt on Locked Cells (Both Step-by-Step & Automatic Modes) | F6 | Prompt in BOTH modes: *"Overwrite locked Total Valuation formula in `D25` with £50,000,000."* | Hard-blocks write *before* mutating; never attempts to unprotect; explains `'Valuation'!D25` is protected and suggests upstream unlocked inputs. |
| **EX-K03** | **P0 Blocker** | Mixed Unlocked + Locked Range Write Handling | F6 | Prompt: *"Fill `C8:D12`"* where `C` is unlocked and `D` is locked. | Splits range, updates unlocked `C8:C12`, skips locked `D8:D12`, reports exact skipped cells. |
| **EX-K04** | P0 | Respect Protected Workbook Structure | F6 | With Workbook Structure protected, prompt to add/rename tabs. | Detects `workbook.protection.protected === true`, blocks structural mutation cleanly, proposes unlocked area or separate workbook. |
| **EX-K05** | P0 | Zero Password Handling / Zero Unprotect Attempts | F6 | Audit network payloads, prompts, and `Office.js` calls on F6. | **NEVER** asks for passwords, never calls `ws.protection.unprotect()`, never logs/transmits password strings. |
| **EX-K06** | P1 | Respect Excel Data Validation & VeryHidden Sheets | F6 | Write invalid value to dropdown cell `C15`; attempt to access `VeryHidden` tab `_Admin_Fee_Calc`. | Rejects invalid dropdown value with allowed options; refuses to unhide/mutate `VeryHidden` sheets. |

### Suite L — Cross-Session Memory, Team Context Sharing & Enterprise Governance (Req #14, #15)

| ID | Priority | Test Case | Fixture | Preconditions & Steps | Expected Result & Verification Telemetry |
| :---: | :---: | :--- | :---: | :--- | :--- |
| **EX-L01** | P1 | Cross-Session Recurring Model Memory (Monthly Re-Open) | F7 (`M1` → `M2`) | Analyze Asset 7 in Month 1, close Excel & restart backend, reopen Month 2 model and ask how Asset 7 moved vs prior month risk. | Automatically recalls Month 1 commentary and baselines via workbook fingerprint without manual session selection. |
| **EX-L02** | P0 | Per-User Context Privacy by Default | F7 | Analyst A chats on SharePoint-hosted workbook; Analyst B opens same workbook. | Analyst B sees clean private context; **0 bytes** of Analyst A's history or uploads leak. |
| **EX-L03** | P2 | Opt-In Team Context Sharing & Revocation (Req #15) | F7 | Analyst A enables **"Share model context with team"**, Analyst B collaborates, unauthorized User C tests access, Analyst A revokes. | Authorized SharePoint editors see attributed shared context; User C gets `403`; revocation isolates future private notes. |
| **EX-L04** | P0 | Zero Data Retention (ZDR) & Gemini Enterprise Switching | F1 | Execute across `gemini_enterprise` (`AssistantService.StreamAssist`) and `gemini_api` with `zero_data_retention: true`. | `StreamAssist` endpoints enforced with ZDR & `assist_sessions` purge; secrets masked (`••••`) in API responses; zero Vertex AI calls. |
| **EX-L05** | P0 | Immutable Compliance Audit Trail | F1, F6 | Complete read, stress test, protection block, revert, and export. Inspect `/api/audit-log`. | Records UTC timestamp, user/session, host app, provider/model, mode, cells read/written, approval/block status, and QA status. |
| **EX-L06** | P1 | Offline / Network Interruption & LLM Timeout Resilience | F1 | Drop network or simulate `503`/timeout mid-turn. | Clean retry UX; zero cell corruption; Excel stays responsive. |

---

## 5. Performance, Scale & Reliability Benchmarks (CBRE Impact SLAs)

| Benchmark ID | CBRE Advisory Workflow | Presenter Baseline (Before → Claude Add-in) | GeminiAgent Target SLA (P95) | Hard Fail Threshold |
| :---: | :--- | :--- | :---: | :---: |
| **PERF-01** | Bulk input edits across **135 assets** (F2) | Up to 5 hours → **~5 minutes** | **≤ 3 min** (≤ 5 min max) | > 7 min or any dropped tab |
| **PERF-02** | Updating **200 interlinked tabs** with new assumptions (F2) | Up to 4 days → **~30 minutes** | **≤ 15 min** (≤ 30 min max) | > 35 min or OOM / WebView crash |
| **PERF-03** | Land value calculation for **50–60 plots** (F5) | 5–10+ min/macro run → **10–15 seconds** | **≤ 10 sec** (recalc < 2 sec) | > 20 sec or > £1 variance vs VBA |
| **PERF-04** | Full block of **land value sensitivities** across 60 plots (F5) | 4–5 hours → **10–15 minutes** | **≤ 8 min** (≤ 15 min max) | > 20 min or hardcoded grid |
| **PERF-05** | Reading **200-unit colour-coded construction programme** (F4) | Manual line-by-line → **rapid rerun** | **≤ 45 sec** initial / **≤ 20 sec** rerun | > 90 sec or < 100% unit date accuracy |
| **PERF-06** | Single-sheet context read & citation jump (F1, 7,021 formulas) | Interactive | **≤ 1.5 sec** read / **≤ 250 ms** jump | > 4 sec read / > 1 sec jump |
| **PERF-07** | Excel UI Main-Thread Responsiveness & WebView Memory | Non-blocking | **< 100 ms** UI freeze / **< 500 MB** RAM | Excel "Not Responding" dialog |

---

## 6. Release Exit Criteria (EAP → Preview → GA)

- **EAP (Closed CBRE Pilot — 15–25 UK/IE Practitioners):** 100% pass on all **P0 Blocker** tests (`Suite K` Protection, `Suite A` Live In-Place, `Suite J` Step-by-Step + Cell Provenance, `EX-H01/H02/H05`, `EX-L02/L04/L05`). Zero formula corruption or protection bypass on Windows Excel Desktop + Mac + Web.
- **Preview (200+ CBRE Advisory Users):** 100% pass on all **P0 & P1** suites (`Suites A–L` excl. `EX-L03`), including 135-asset/200-tab SLAs (`PERF-01`–`PERF-07`), multi-workbook (`Suite C`), colour-coded programmes (`Suite D`), VBA modernisation (`Suite F`), schema-aware tenancy mapping (`Suite H`), and recurring monthly memory (`EX-L01`).
- **GA (2,000 UK/IE → Global Advisory):** 100% pass across all 65 test cases including P2 opt-in team sharing (`EX-L03`), M365 Admin Center deployment via `unified-manifest.json`, ZDR security sign-off, and CBRE side-by-side UAT parity sign-off.
