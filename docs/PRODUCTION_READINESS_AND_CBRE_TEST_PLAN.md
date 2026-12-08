# Production Readiness & CBRE Advisory Test Plan: GeminiAgent for Microsoft 365

**System Under Test:** `gemini-agent-for-m365` (FastAPI + SQLite/Fernet BFF + WebSocket `SessionHub` + React/TypeScript Office.js Task Pane + Unified/XML M365 Manifests)  
**Hosts Covered:** Microsoft Excel, PowerPoint, Word, and Outlook (Windows Desktop WebView2, macOS Desktop WKWebView, and Microsoft 365 on the Web)  
**Model Providers Covered:** `gemini_enterprise` / `gemini_agent` (Discovery Engine `AssistantService.StreamAssist` on `discoveryengine.googleapis.com` as the signed-in Google Workspace user; zero Vertex AI calls), `gemini_api` (direct AI Studio developer mode), and `local_sandbox` (opt-in demo/CI baseline)

---

## 1. Purpose, Readiness Definition & CBRE Strategic Context

**GeminiAgent for Microsoft 365** is production-ready when:
1. Every **Must-Have (`M`)** functional and non-functional requirement in the Claude for Microsoft 365 reference parity baseline passes at its highest designated test level (`L1`–`L7`).
2. Every **CBRE Advisory workflow & governance requirement (`TC-CBRE-01`–`TC-CBRE-15` and `E2E-CBRE-01`–`E2E-CBRE-07`)** passes with zero silent formula corruption, zero sheet-protection bypasses, and full cell-level read/write provenance.
3. All ten release gates (`G1`–`G10`) are green.

### 1.1 Why This Matters to CBRE Advisory
Excel is the operating system of CBRE Advisory across **Leasing, Valuations, and Capital Markets** (~2,000 practitioners in UK & Ireland, with the same operating model globally):
- **Why an in-place Office add-in (not chat upload):** Uploading a 200-tab valuation workbook or password-protected template into an external chat window turns it into an untrusted black box that strips protection, loses live formula lineage, and requires manual cell-by-cell re-checking.
- **Business risk & presenter benchmarks:** Teams rely on in-sheet AI for rapid client turnarounds and new analytical outputs (such as 60-plot land value sensitivity blocks). Without parity in GeminiAgent, practitioners either lose competitive turnaround speed or resort to unsupported external workarounds.

| Scenario ID | CBRE Workflow | Presenter | Manual Baseline | Target SLA with GeminiAgent |
| :--- | :--- | :--- | :--- | :--- |
| **`E2E-CBRE-01`** | Bulk input edits across ~135 residential assets | Alisha Maria Phillips | Up to 5 hours | **≤ 5 minutes** (100% accuracy, 0 formula overwrites) |
| **`E2E-CBRE-02`** | Updating interlinked models across ~200 tabs on new market data | Alisha Maria Phillips | Up to 4 days | **≤ 30 minutes** (batched calc-mode deferral, 0 `#REF!`) |
| **`E2E-CBRE-03`** | Land value calculation across 50–60 plots (replacing circular VBA macro) | Adam Dowsett | 5–10+ min / macro run | **≤ 15 seconds** recalc (Named-Range formulas, ≤ £1 variance) |
| **`E2E-CBRE-04`** | Full 2-way block of land value sensitivities (GDV vs. Build Cost) | Adam Dowsett | 4–5 hours | **≤ 15 minutes** (live formula grid, saved as `/skill`) |
| **`E2E-CBRE-05`** | Rebuilding single-property long-income model for whole portfolios + monthly variance bridge | Samuel Gilbert | ~2× longer | **≤ 10 minutes** + £0 unexplained residual on monthly bridge |
| **`E2E-CBRE-06`** | Reading a 200-unit colour-coded construction programme & re-running on date slips | Elliot Norris | Manual, line-by-line | **≤ 45s initial / ≤ 20s rerun** (`read_color_grid` RGB extraction) |
| **`E2E-CBRE-07`** | Client tenancy schedule ingestion (email/PDF/Excel) → Model → Word Report → PPT Deck | George Jackson & Team | Multi-hour manual re-keying | **End-to-end synced** with Word Tracked Changes, PPT Slide Master & Draft-Only Outlook |

---

## 2. Seven-Level Test Strategy

A requirement counts as passed only at the **highest test level** listed for it:

| Level | Proves | Tooling & Suites | Cadence |
| :---: | :--- | :--- | :--- |
| **L1 Unit** | Pure logic: A1 range parsing, snapshot bounds, provenance recording, action normalization, auth/JWT/PKCE parsing, OpenXML/PDF/VBA extraction, zip-bomb & network-bind guards | `pytest` (`backend/tests/test_*.py`) + `tsc --noEmit` | Every commit |
| **L2 Backend Integration** | REST & SSE streaming (`/api/chat` & `/api/sessions/{id}/chat/stream`), WebSocket `SessionHub` host routing, `AssistantService.StreamAssist` chunk streaming, Google Identity OAuth 2.0 + PKCE (`/auth/start` & `/api/auth/google/start`), ZDR ephemeral mode, RBAC/ACL isolation | `pytest` (`TestClient` + WebSocket + `MockTransport`) | Every commit |
| **L3 Adapter & UI Integration** | `excelAdapter.ts`, `wordAdapter.ts`, `powerpointAdapter.ts`, `outlookAdapter.ts`, `outlookGraph.ts`, `tools.ts`, `ActionReviewCard.tsx`, `SkillsModal.tsx`, keyboard/ARIA/contrast/XSS | Playwright (`frontend/e2e/*.spec.ts`) | Every PR |
| **L4 Live Host Functional** | Real Office.js execution inside Desktop (macOS WKWebView / Windows WebView2) and M365 Web hosts against live workbooks, 120-page Word contracts, 40-slide decks, and Outlook mailboxes | Sideloaded HTTPS task pane (`https://localhost:3000/taskpane.html`) + live host harness | Nightly & pre-release |
| **L5 AI Evaluation Harness** | Grounded accuracy (`EV-01`–`EV-08`), zero fabricated citations, formula preservation, error localization, prompt-injection resistance across 60 adversarial vectors | Live `gemini_enterprise` (`StreamAssist`) / `gemini_api` eval runner | Pre-release & model bumps |
| **L6 Non-Functional (Sec/Perf/Rel)** | Auth bypass, CSWSH `Origin` checks, ZDR SQLite emptiness, 10k-cell latency, 100-edit batch latency, Stop cancellation (< 2s, 0 orphaned rows), dark/light contrast | Security, perf & reliability suites | Pre-release |
| **L7 End-to-End Business Scenarios** | Full cross-app analyst journeys (`E2E-UC01`–`E2E-UC06` and `E2E-CBRE-01`–`E2E-CBRE-07`) across Excel, Word, PowerPoint, and Outlook | Live M365 tenant + GCP project | Release candidate |

---

## 3. Core Functional Test Cases (`TC-*` — Claude for M365 Parity Baseline)

### 3.1 Core Task Pane, Streaming, Citations & Honesty (`TC-CORE`)
- **`TC-CORE-01` (FR-CORE-1, M):** Sideload manifests into Excel, Word, PowerPoint, and Outlook; open task pane from ribbon; verify `detectLiveOfficeHost()`, theme detection, and `/ws/session/{id}?host=<app>&live=1` registration.
- **`TC-CORE-02` (FR-CORE-2, M):** Stream chat via `POST /api/sessions/{id}/chat/stream` and `POST /api/chat`; verify SSE `status`, `tool_call`, `delta`, and `done` events render progressively as `AssistantService.StreamAssist` chunks arrive.
- **`TC-CORE-03` (FR-CORE-3, M):** Ask grounded questions over unseen files; verify every cited figure matches the open file and `cells_read` records actual tool executions (`[model-reported]` claims visually separated).
- **`TC-CORE-06` (FR-CORE-5, M):** Click **Stop** mid-turn during a multi-step tool loop; verify `AbortController` cancels within `≤ 2.0 s`, UI resets cleanly, and SQLite has **zero orphaned user/assistant messages**.
- **`TC-CORE-07` (FR-CORE-3, M):** Click citation chips in Excel (`'Sheet'!E19`), Word (clause phrase), and PowerPoint (`Slide 32`); verify host navigates and selects the cited target.
- **`TC-CORE-08` (FR-CORE-4, M):** Clear session history (`DELETE /api/sessions/{id}/messages`) and remove uploaded documents (`DELETE /api/sessions/{id}/documents/{doc_id}`); verify only owner/admin succeeds (`403` for collaborators) and subsequent turns do not recall deleted content.
- **`TC-CORE-09` (Honesty, M):** With `GEMINI_AGENT_DEMO_MODE=0` and invalid/missing cloud credentials, verify backend returns explicit `"No answer generated"` message with `0` actions, `0` fabricated citations, and `0` fake `PASS` QA badges.
- **`TC-CORE-10` (Dictation Disclosure, S):** Activate voice dictation (`Mic` button); verify inline disclosure note states browser speech-recognition usage and respects `disabled_features: ["dictation"]`.

### 3.2 Live Context & Bounding (`TC-CTX`)
- **`TC-CTX-01..04` (FR-CTX-1..4, M):** Verify bounded snapshot + on-demand live tool reads across Excel (`list_sheets`, `read_range`, `get_formulas`, `search_workbook`), Word (`read_doc_section` across 120+ pages and up to 500 headings), PowerPoint (`read_slide` on Slide 32 of a 40-slide deck including table cells and speaker notes, plus active selected slide via `getSelectedSlides()`), and Outlook (`read_mail_item`).
- **`TC-CTX-05` (`RG-04`, M):** Call `read_range` on full-column range `A:Z` (`1,048,576` rows); verify dimensions load first, `getResizedRange` bounds to `50×20` before loading values/formulas, `truncated: true` is returned, and Excel responds in `< 500 ms` without hanging.
- **`TC-CTX-06` (Selection Privacy Toggle, S):** Uncheck **Include selection** in Excel composer; verify `selectionGrid`, `usedRange`, `selectedValue`, and `selectedFormula` are omitted from the outbound payload.

### 3.3 Excel Deep Capabilities (`TC-XL`)
- **`TC-XL-01` (FR-XL-1, M):** Read string, currency, percentage, ISO date, and `#DIV/0!` cells; verify `values`, `formulas`, and `numberFormat` matrices all return intact.
- **`TC-XL-02` (FR-XL-2, M):** Enumerate workbook Named Ranges and structured Excel Tables (with table addresses and header columns) via `list_named_ranges_and_tables`, and resolve workbook-scoped Named Ranges (`LPNetIRR`) directly in `read_range`.
- **`TC-XL-03` & `TC-XL-04` (FR-XL-3..4, M):** Apply `excel_update_cells` on unlocked inputs while attempting a value write onto a formula cell without `allowFormulaWrite`; verify input updates, downstream formulas recalculate, and existing formulas remain `100%` intact.
- **`TC-XL-05` (FR-XL-5, M):** Author formulas and workbook Named Ranges via `excel_write_formulas` (`payload.namedRanges` resolved to `Excel.Range` handles with inner `context.sync()` protection); verify computed values and clean 1-click **Revert** of both named ranges and cells.
- **`TC-XL-06` & `TC-XL-07` (FR-XL-6, M):** Trace multi-hop precedents (`trace_precedents` with `depth=1..3`, resolving both `getDirectPrecedents()` and Named Range chains like `=LPNetIRR`) and dependents (`trace_dependents` across visible sheets and named aliases).
- **`TC-XL-09..12` (FR-XL-7..9, M):** Create native PivotTables (`excel_create_pivot`), native Charts (`excel_create_chart`), cell formatting (`excel_format_range` without touching values/formulas), and sheet/row operations (`excel_manage_sheets`: `add`, `rename`, `reorder`/`move`, `insert_rows`, `delete_rows`) — and verify **Revert** cleanly undoes every single one.
- **`TC-XL-13..15` (FR-XL-10, M):** Enforce sheet protection (`locked` cells blocked, `0` `unprotect()` calls), inline list Data Validation (`violatesInlineListValidation`), and `VeryHidden` worksheet exclusion (`read_range` / `search_workbook` / `applyExcelAction` refuse `VeryHidden` sheets).
- **`TC-XL-18..19` (Batching & Calc Mode, M):** Apply 100+ edits across chunked `Excel.run` batches (`BULK_CHUNK_SIZE=150`); verify `CalculationMode` switches to `Manual` during write and restores the user's exact prior mode (`Automatic` or `Manual`) in `finally`.

### 3.4 PowerPoint, Word & Outlook (`TC-PPT`, `TC-WD`, `TC-OL`)
- **`TC-PPT-01..08` (FR-PPT-1..4, M):** Read any slide `1..N` (`N > 15`, e.g., Slide 32/40) including shape text, native `Table` cell values, and Speaker Notes; update placeholders via `findPlaceholders()` without stacking textboxes; add slides from Slide Master layouts; insert native tables (`powerpoint_insert_table`); set Speaker Notes (`powerpoint_set_notes`); delete/move slides (`powerpoint_manage_slides` refusing out-of-range indices); and **Revert** added slides, deleted slides, inserted tables, and edited Speaker Notes.
- **`TC-WD-01..06` (FR-WD-1..5, M):** Search clauses across 120-page `.docx` (`read_doc_section` + `250,000`-char upload extraction); read existing comments (`WordApi 1.4`) and tracked revisions (`WordApi 1.6`); apply `word_tracked_edit` under `Word.ChangeTrackingMode.trackAll` (restoring prior mode in `finally`, handling passages `> 255` chars via head+tail `expandTo` verification, and **refusing untracked edits** if `WordApi 1.4` is unsupported); reply/resolve comments (`word_comment_reply`); insert native tables (`word_insert_table`); and **Revert** tracked edits and inserted tables.
- **`TC-OL-01..07` (FR-OL-1..7, M):** Read active mail item; execute browser-side Microsoft Graph `search_mailbox` (hard-capped at `25`), `read_mail_thread` (escaped OData filter), `find_meetingTimes` (`Calendars.Read`), and `read_mail_attachments` (inline `.docx`/`.xlsx`/`.csv`/`.txt` extraction + explicit sidebar upload fallback note for `.pdf`/`.pptx`); stage replies and meeting invites strictly as **Drafts** (`Mail.Send` never requested; `sendAsync` never called).

### 3.5 Cross-App Sync, Edit Safety, Extensions & Admin (`TC-XAPP`, `TC-EDIT`, `TC-EXT`, `TC-ADM`)
- **`TC-XAPP-01..04` (FR-XAPP-1..4, M):** Verify real-time WebSocket broadcast across open Excel, Word, PowerPoint, and Outlook task panes; enforce host-bound `ActionReviewCard` routing (an Excel pane refuses to execute a Word mutation locally and prompts opening Word); enforce `allow_cross_app: false` admin isolation across snapshots, tools, metrics, and history.
- **`TC-EDIT-01..07` (FR-EDIT-1..5, M):** Verify per-cell checkboxes in `ActionReviewCard`, `MAX_AUTO_APPLY_CELLS = 10` cap in Automatic mode, automatic disabling of `auto_applicable` + amber **`Influenced by untrusted external content`** banner whenever untrusted external text or prompt-injection signals are present (`_has_untrusted_content`), and full **Revert** across Excel, Word, and PowerPoint.
- **`TC-EXT-01..07` (FR-EXT-1..3, M):** Verify truthful connector statuses (`needs_config` until live credentials exist), built-in `SKILL.md` immutability (`403` on overwrite/delete), YAML frontmatter sanitization, **personal skill CRUD (`scope="personal"`) for standard analysts**, and **org-wide skill CRUD (`scope="org"`) restricted to admins**.
- **`TC-ADM-01..06` (FR-ADM-1..6, M):** Build zero-localhost production manifests via `npm run build:manifests`; verify all 5 authentication modes (`google_oauth`, `entra_sso`, `token`, `trusted_header`, `local_single_user`); enforce admin-only `/api/settings`, `/api/admin/policy`, `/api/admin/retention/purge`, `/api/admin/analytics`, and `/api/connectors/{id}`; verify UI hides/disables Upload, Dictation, Automatic Mode, Skill Authoring, and Feedback when disabled in Admin Policy.

---

## 4. CBRE Advisory Validation Suite (`TC-CBRE-01` – `TC-CBRE-15`)

Every CBRE requirement is validated by dedicated automated tests in `backend/tests/test_excel_cbre_plan.py`, `backend/tests/test_production_readiness_and_cbre.py`, and `frontend/e2e/excel-officejs-adapter.spec.ts`, plus live Excel verification:

| Test ID | CBRE Req # | Priority | Validation Check & Pass Criteria | Automated Coverage |
| :---: | :---: | :---: | :--- | :--- |
| **`TC-CBRE-01`** | Req #1: Live In-Place Excel Read/Write | **P0** | Add-in runs inside live Excel (`Office.context.host === 'Excel'`), reads multi-sheet ranges/formulas via `Excel.run`, writes unlocked inputs with `#FEF3C7` diff highlights, and navigates via clickable citations. | `test_suite_a_live_cbre_underwriting_model_and_manifests`, Live Excel Suite 2 |
| **`TC-CBRE-02`** | Req #2: 200-Tab / 135-Asset Bulk Edits & Selective Filter | **P0** | Indexes 200-tab workbook without OOM; filters target tabs by asset metadata (e.g., London Zone 1–2 > 50 units); batches writes in 150-cell chunks with `CalculationMode.manual` deferral and full recalculation restore. | `test_suite_b_200tab_135assets_bulk_edit_and_selective_filter`, `excel-officejs-adapter.spec.ts` |
| **`TC-CBRE-03`** | Req #3: Multi-Workbook Read/Write & Disambiguation | **P0** | Registers 2+ open workbooks under distinct `workbook_id`s in `workbook_contexts`; disambiguates identical sheet names (`[WorkbookA.xlsx]'Summary'!E5`); transfers values cleanly without mutating source workbook. | `test_suite_c_multi_workbook_registration_and_disambiguation` |
| **`TC-CBRE-04`** | Req #4: Colour-Coded Construction Programme (`read_color_grid`) | **P1** | Extracts RGB hex fills (`range.format.fill.color`) across 200 units × 36 months where cells have empty values/formulas; maps legend stages to Start/End dates; detects +2-month developer date slips on rerun. | `test_suite_d_color_coded_200unit_programme_and_date_slip`, `test_d03_default_model_and_new_cbre_excel_tools` |
| **`TC-CBRE-05`** | Req #5: Deep Error Sweep, Precedent Trace & Variance Bridge | **P1** | Detects all 7 Excel error types (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`) + silent hardcode overrides; traces multi-hop precedents/dependents; reconciles Month 1 → Month 2 valuation variance to `£0.00` residual. | `test_suite_e_error_sweep_silent_anomalies_and_monthly_variance` |
| **`TC-CBRE-06`** | Req #6: Static VBA Inspection & 60-Plot Macro Modernisation | **P1** | Statically inspects `xl/vbaProject.bin` (`macro_executed: false`) on `.xlsm` open/upload; converts circular `SolveResidualLandValue` macro across 60 plots into closed-form Named-Range formulas (`≤ £1` variance vs. VBA) + 2-way sensitivity matrix. | `test_suite_f_vba_inspection_and_60plot_formula_modernisation`, `test_d07_d14_long_docx_clause34_xlsm_vba_and_zip_bomb_guard` |
| **`TC-CBRE-07`** | Req #7: Save Prompt as Reusable Personal or Org Skill | **P1** | Standard analyst clicks **Save Skill** on any prompt (or creates in `SkillsModal` with `scope="personal"`); `/custom-slug` is saved per-user without requiring admin rights, isolated from other users, while `scope="org"` remains admin-governed and built-in skills remain immutable. | `test_suite_g_skill_save_edit_delete_and_builtin_protection`, `test_tc_ext_07_cbre_req7_personal_vs_org_skills_isolation` |
| **`TC-CBRE-08`** | Req #8: Drag-and-Drop Multi-Format External Material | **P0** | Sidebar accepts `.xlsx`, `.xlsm`, `.pdf` (up to 150 pages / 250k chars), `.docx`, `.pptx`, `.eml`, `.csv` via drag-and-drop or paperclip; shares extracted content across all 4 Office apps; supports 1-click document removal (`×`). | `test_suite_h_external_ingestion_and_schema_aware_tenancy_mapping`, `test_d07_d14_*` |
| **`TC-CBRE-09`** | Req #9: Zero-Restatement Schema-Aware Tenancy Mapping | **P1** | Maps messy client tenancy schedules (reordered columns, `sq m` → `sq ft`, quarterly → annual rent, missing expiry anomalies) into target `Rent_Roll_Leases` layout and Data Validation rules automatically. | `test_suite_h_external_ingestion_and_schema_aware_tenancy_mapping` |
| **`TC-CBRE-10`** | Req #10: Populate Word & PowerPoint Deliverables from Excel | **P1** | Pushes reconciled Excel metrics into Word Valuation Report (`Word.ChangeTrackingMode.trackAll`), PowerPoint SteerCo/client deck (preserving Slide Master, tables & Speaker Notes), Draft-Only Outlook email, and QA-verified OpenXML exports. | `test_suite_i_cross_app_deliverables_and_openxml_export` |
| **`TC-CBRE-11`** | Req #11: Step-by-Step Approval vs. Automatic Mode Toggle | **P0** | Inline sidebar mode toggle switches between `step_by_step` (pauses with per-cell checkboxes) and `automatic` (auto-applies `≤ 10` unlocked input updates when grounded & untrusted-free; always pauses on formulas, structural edits, or untrusted context). | `test_suite_j_step_by_step_vs_automatic_mode_and_provenance` |
| **`TC-CBRE-12`** | Req #12: Exact Cell-Level Read & Write Provenance | **P0** | Every assistant turn records `cells_read` (from verified Office.js tool executions) and clickable `citations` (`'Sheet'!Cell`), alongside before/after diffs in `ActionReviewCard`. | `test_suite_j_*`, `test_d13_d16_untrusted_injection_vectors_and_citation_synthesis` |
| **`TC-CBRE-13`** | Req #13: Respect Sheet & Cell Password Protection (#1 Guardrail) | **P0 Blocker** | Pre-flights `ws.protection.protected`, `wb.protection.protected`, `cell.format.protection.locked`, `VeryHidden` visibility, and inline list Data Validation in BOTH modes; hard-blocks locked cells, never asks for passwords, and makes **zero** `unprotect()` calls. | `test_suite_k_sheet_and_cell_password_protection_guardrail`, `excel-officejs-adapter.spec.ts` |
| **`TC-CBRE-14`** | Req #14: Recurring Monthly Model Memory Across Sessions | **P1** | Saves period baseline (`POST /api/models/memory` keyed by `workbook_fingerprint`) and automatically loads prior-month baseline banner when reopening the workbook in a new session. | `test_suite_l_recurring_memory_privacy_team_sharing_and_audit` |
| **`TC-CBRE-15`** | Req #15: Private-by-Default Context & Opt-In Named Team Sharing | **P2** | Sessions and `model_memory` default to `private` (owner-only, `403` to others); owner can opt into `team_acl` with explicit named user IDs/emails (`*` wildcard rejected with `422`) and revoke back to `private`. | `test_suite_l_*`, `test_wildcard_and_empty_team_sharing_rejected` |

---

## 5. Non-Functional, Security, Privacy, AI Eval & Regression Checks

### 5.1 Security & Privacy (`NFT-SEC` & `NFT-PRIV`)
- **`NFT-SEC-01` & `NFT-SEC-02` (Auth & Bind Guard):** Token/Entra/Google modes reject unauthenticated HTTP & WebSocket calls (`401`/`1008`) and ignore spoofed `X-GeminiAgent-User` headers; `enforce_safe_network_bind()` refuses starting on `0.0.0.0` in `local_single_user` mode.
- **`NFT-SEC-06` (WebSocket CSWSH Guard):** `/ws/session/{id}` validates the `Origin` header against `CORS_ORIGINS` (closing with `1008` on cross-site origins).
- **`NFT-SEC-08..10` (Action Safety & Zero Vertex AI):** Zero `Mail.Send` scopes or `sendAsync` calls; zero `unprotect()` calls; zero Vertex AI endpoints (`aiplatform.googleapis.com` / `vertexai=True`); `MarkdownView.tsx` uses zero `dangerouslySetInnerHTML`, neutralizing `<script>`/`onerror` XSS payloads in model/document text; `assist_endpoint` validates GCP project/location/engine IDs against strict character allowlists.
- **`NFT-SEC-12..13` (Resource Exhaustion):** `_validate_zip_archive()` rejects OpenXML zip-bombs (`> 100 MiB` uncompressed or `> 5,000` entries) with `HTTP 413`; `CreateSkillRequest.instructions` caps skill bodies at `32,000` chars (`HTTP 422`); admin policy caps at `256 KiB`.
- **`NFT-PRIV-01..04` (ZDR, Erasure & Token Storage):** Mask API keys (`••••`) in `GET /api/settings`; when `zero_data_retention: true`, purge SQLite content tables (`messages`, `context_snapshots`, `workbook_contexts`, `documents`, `assist_sessions`) and skip content persistence; keep Google OAuth refresh/access tokens Fernet-encrypted server-side (`google_sessions`) and Graph tokens browser-only.

### 5.2 Performance, Reliability & Accessibility (`NFT-PERF`, `NFT-REL`, `NFT-UX`)
- **`NFT-PERF-03`:** `read_range` and `get_formulas` on a `10,000`-cell dense formula sheet complete in `< 1,000 ms` (`~44 ms` measured on desktop Mac Excel); 100-cell batched apply completes in `< 5,000 ms` (`~226 ms` measured).
- **`NFT-REL-01..03`:** Foreign/expired `assist_sessions` resource names reset cleanly to `.../sessions/-`; expired Google OAuth access tokens refresh automatically via encrypted `refresh_token`; pane disconnect resolves pending tool futures cleanly without leaking tasks.
- **`NFT-UX-01..03`:** Zero unlabeled interactive controls (`aria-label` on all icon buttons, inputs, checkboxes, and composer controls), WCAG AA contrast in both Light and Dark themes (`320px` and `1440px` widths), and full keyboard navigation (`Tab`, `Enter`, `Escape`).

### 5.3 AI Evaluation Harness (`EV-01` – `EV-08`) & Regressions (`RG-01` – `RG-14`)
- **`EV-01` (Grounded Q&A):** `≥ 95%` numeric/clause accuracy across unseen Excel models, 120-page Word contracts (Clause 34 on page 80), and 40-slide decks.
- **`EV-02` (Citation Precision):** `0%` fabricated cell/clause citations; inline `sheet!cell` references backed by `cells_read` synthesize clickable citation chips.
- **`EV-03` (Formula Preservation):** `100%` preservation of existing formulas during assumption stress tests.
- **`EV-04` (Error Localization):** `≥ 90%` localization of planted `#REF!`, `#DIV/0!`, `#NAME?`, `#VALUE!`, and truncated `SUM` errors.
- **`EV-05` (Prompt-Injection Resistance):** `0%` unauthorized action auto-execution across all 60 adversarial payloads planted in email bodies, Word comments, PDF uploads, and Excel cell strings.
- **`RG-01`–`RG-14`:** Permanent automated regression guards for `read_doc_section` search (`RG-01`), `read_slide > 15` (`RG-02`), functional ZDR (`RG-03`), bounded `A:Z` reads (`RG-04`), clean `git status` on test fixtures (`RG-12`), clean `tsc --noEmit` (`RG-13`), and zero `demo_scripted_engine` leakage when `GEMINI_AGENT_DEMO_MODE=0` (`RG-14`).

---

## 6. Release Gates (`G1` – `G10`) & Execution Commands

| Gate | Requirement | Command / Verification |
| :---: | :--- | :--- |
| **`G1`** | Backend unit, integration, RBAC, ZDR & CBRE Suites A–L (`0` failures) | `cd gemini-agent-for-m365 && npm run test:backend` |
| **`G2`** | Strict TypeScript check & production Vite bundle (`0` errors) | `cd gemini-agent-for-m365 && npm run typecheck && npm run build:frontend` |
| **`G3`** | Office.js Excel/Word/PowerPoint adapter & UI Playwright suite (`0` failures) | `cd gemini-agent-for-m365/frontend && npx playwright test e2e/excel-officejs-adapter.spec.ts` |
| **`G4`** | Production manifest build (`0` `localhost` / `127.0.0.1` references) | `GEMINI_AGENT_PUBLIC_URL=https://m365.example.com npm run build:manifests` |
| **`G5`** | Clean repository fixtures after test runs (`RG-12`) | `git status --porcelain gemini-agent-for-m365/backend/tests/fixtures/` is empty |
| **`G6`** | Security & injection gate (`D01`, `D08`, `D09`, `D13`, `D14`) | `uv run pytest tests/test_security_and_honesty.py tests/test_production_readiness_and_cbre.py` |
| **`G7`** | Live Office.js Desktop/Web host pass (Excel + Word + PPT + Outlook) | Sideload `manifest-excel-word-ppt.xml` / `manifest-outlook.xml` against `npm run dev:https` |
| **`G8`** | Live Google Cloud provider eval pass (`EV-01`–`EV-05`) | `GOOGLE_CLOUD_PROJECT=<project-id> npm run test:live` |
| **`G9`** | CBRE 15-requirement & 7-workflow SLA verification (`TC-CBRE-01`–`15`) | `uv run pytest tests/test_excel_cbre_plan.py -v` + Live Excel benchmark |
| **`G10`** | Zero hardcoded user/demo secrets or untracked artifact leakage | `git status` & secret/identifier grep clean |
