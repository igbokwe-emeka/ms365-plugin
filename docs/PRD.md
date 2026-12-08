# Product Requirements Document (PRD): GeminiAgent for Microsoft 365

- **Document Version:** 1.0
- **Status:** Implemented · Pilot & Enterprise Tenant Ready
- **Target Hosts:** Microsoft Excel, PowerPoint, Word, and Outlook (Windows Desktop WebView2, macOS Desktop WKWebView, Microsoft 365 on the Web, plus 4-App Interactive Browser Simulator)
- **Cloud Intelligence & Identity:** Google Identity OAuth 2.0 + PKCE → Thin FastAPI / Cloud Run BFF → **Gemini Enterprise `AssistantService.StreamAssist`** (`discoveryengine.googleapis.com`) — zero Vertex AI model endpoints

---

## 1. Purpose, Vision & Strategic Context

### 1.1 Problem Statement
Knowledge workers in commercial real estate (CRE) advisory, corporate finance, strategy consulting, and legal practice spend hours every day moving a single analytical thread across an **Excel financial model**, a **Word Investment Committee (IC) memo or contract**, a **PowerPoint client presentation**, and **Outlook email/calendar threads**.

Standalone browser chat tools sit outside those live Office files and introduce four unacceptable failure modes for enterprise teams:
1. **Black-Box File Uploads:** Uploading a 200-tab `.xlsm` valuation model or password-protected client template into a chat window strips worksheet protection, loses live formula lineage, and forces manual cell-by-cell re-checking.
2. **Silent Formula & Template Corruption:** Unchecked spreadsheet edits overwrite live formulas with hardcoded numbers, violate Excel Data Validation dropdowns, or attempt to unprotect locked corporate templates.
3. **Cross-Application Drift:** Updating an Exit Cap Rate or rent assumption in Excel leaves downstream Word memos, PowerPoint steering-committee decks, and stakeholder email drafts out of sync.
4. **Identity & Data Governance Gaps:** Calling raw model APIs under a shared service account bypasses per-user Gemini Enterprise licences, enterprise connector ACLs, and zero-data-retention (ZDR) controls.

### 1.2 Product Vision
**GeminiAgent for Microsoft 365** embeds a single, stateful, human-in-the-loop AI collaborator directly inside **Excel, PowerPoint, Word, and Outlook**. It reads live documents the way a senior analyst does, cites every cell/slide/clause it inspected, stages every proposed change as an attributable and 1-click reversible review card, carries context seamlessly across all four Office applications, and invokes the organization's **Gemini Enterprise** agent directly as the signed-in Google Workspace user via `AssistantService.StreamAssist`.

### 1.3 Goals & Success Metrics

| Goal | Target Metric / Acceptance Threshold |
| :--- | :--- |
| **In-Place Native Office Execution** | Read and author native Excel cells, Named-Range formulas, Charts, PivotTables, formatting, Word Tracked Changes, PowerPoint Slide Master shapes/tables/notes, and Outlook drafts without leaving the open file. |
| **Grounded Accuracy & Citation Integrity** | `≥ 95%` numeric/clause Q&A accuracy on unseen multi-sheet workbooks, 120-page Word contracts, and 40-slide decks; `0%` fabricated cell/clause citations; explicit `cells_read` provenance ledger. |
| **Zero Silent Destruction** | `100%` formula preservation during input stress tests; `0` `unprotect()` calls or password prompts on protected sheets; `100%` Word edits recorded under `Track Changes`; `0` auto-sent emails or calendar invites (`Mail.Send` never requested). |
| **Enterprise Identity & Zero Vertex AI** | `100%` of cloud turns routed to **Gemini Enterprise `AssistantService.StreamAssist`** (`discoveryengine.googleapis.com`) using the signed-in user's Google OAuth 2.0 token (`discoveryengine.assist.readwrite`); `0` calls to Vertex AI (`aiplatform.googleapis.com`). |
| **Advisory Productivity Impact** | Compress multi-hour spreadsheet & cross-app workflows (135-asset bulk edits, 200-tab updates, 60-plot circular VBA modernisation, 200-unit colour-coded construction schedules) from hours/days to seconds/minutes. |

### 1.4 Non-Goals (Out of Scope)
- Native Office mobile add-ins (iOS / Android) and perpetual legacy Office 2016/2019 desktop clients.
- On-premises Exchange Server without Microsoft Graph or Mailbox `1.8+` support.
- Direct calls to raw Vertex AI endpoints (`aiplatform.googleapis.com` / `vertexai=True`).
- Server-side execution of untrusted VBA macros (`.xlsm` VBA binaries are inspected statically only).
- Autonomous sending of emails or meeting invitations without human click-to-send in Outlook.

---

## 2. Target Personas & Core Use Cases

### 2.1 Personas
1. **Institutional Financial / CRE Advisory Analyst (Leasing, Valuations, Capital Markets):** Works in 50–200+ tab `.xlsx`/`.xlsm` models, runs cap-rate and land-value sensitivities, reconciles monthly portfolio valuations, and drafts IC memos and client decks.
2. **Transaction / Legal Counsel:** Reviews 80–150 page `.docx` agreements, searches specific indemnity/covenant clauses, applies native Word Tracked Changes, and resolves reviewer comment threads.
3. **Managing Director / Deal Lead:** Triages Outlook deal threads, checks attendee free/busy availability, reviews executive KPI slides, and requires strict attribution before approving edits.
4. **Enterprise IT & Security Administrator:** Deploys add-in manifests via M365 Admin Center, configures Google Workspace OAuth + Gemini Enterprise engine IDs, enforces feature gates and retention TTLs, and audits OpenTelemetry / compliance logs.

### 2.2 Cross-Application & Advisory Use Cases (`UC-01` – `UC-13`)

| ID | Use Case | Host(s) | Summary & Expected Outcome |
| :--- | :--- | :---: | :--- |
| **`UC-01`** | **Underwriting Stress Test → IC Memo → SteerCo Deck → Investor Reply** | Excel → Word → PPT → Outlook | Run a `+25 bps` Exit Cap sensitivity on unlocked Excel inputs, propagate reconciled DSCR/IRR metrics via `SessionHub` to redline the Word IC Memo with Tracked Changes, update PowerPoint KPI slides, and stage an Outlook draft reply. |
| **`UC-02`** | **Formula Error Audit & Multi-Hop Precedent Trace** | Excel | Scan all visible sheets for `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`, and hardcoded overrides; trace precedent/dependent chains up to 3 hops across sheets and Named Ranges. |
| **`UC-03`** | **Long-Form Contract Review & Clause Redlining** | Word | Upload or open a 120-page agreement (`≤ 250,000` extracted chars), locate specific clauses (e.g., Clause 34 Liability Cap on page 80), propose native Tracked Changes preserving heading styles, and reply to reviewer comments. |
| **`UC-04`** | **Executive Presentation Refresh & Native Table Authoring** | PowerPoint | Read all slides (`1..N`, including tables and Speaker Notes), populate corporate Slide Master placeholders (`≤ 5` concise bullets), insert native tables, and draft Speaker Notes with 1-click Revert. |
| **`UC-05`** | **Inbox Triage, Attachment Grounding & Meeting Scheduling** | Outlook | Search mailbox threads and extract `.docx`/`.xlsx`/`.csv`/`.txt` attachments client-side via Microsoft Graph, check attendee free/busy slots (`findMeetingTimes`), and open pre-populated Outlook draft replies/invites. |
| **`UC-06`** | **Reusable Team & Personal `/skill` Automation** | All 4 | Save repeatable analytical prompts and output schemas as personal skills (`scope="personal"`) or admin-governed org skills (`scope="org"` `SKILL.md` files) invoked via `/slash-command`. |
| **`UC-07`** | **Bulk Input Edits Across ~135 Assets** *(CBRE Workflow 1)* | Excel | Apply structured assumption updates across ~135 asset tabs in chunks of 150 edits under `CalculationMode.manual` deferral (`≤ 5 min` vs. 5 hours manual) with `0` formula overwrites. |
| **`UC-08`** | **Selective Updates Across ~200-Tab Interlinked Workbooks** *(CBRE Workflow 2)* | Excel | Filter target asset tabs (leaving summary/rollup tabs untouched), batch updates cleanly, restore `CalculationMode.automatic` + `calculate(Full)`, and verify `0` new `#REF!` errors. |
| **`UC-09`** | **Circular VBA Macro Modernisation for 50–60 Land Plots** *(CBRE Workflow 3)* | Excel | Statically inspect `xl/vbaProject.bin` (`macro_executed=False`), extract solver parameters, author workbook `NamedItem` ranges (`Excel.Range`), and replace slow circular VBA loops with closed-form auditable Excel formulas (`≤ 15s` recalc). |
| **`UC-10`** | **Two-Way Land Value Sensitivity Matrix** *(CBRE Workflow 4)* | Excel | Generate a live formula-driven GDV × Build Cost sensitivity matrix citing plot/parameter ranges and save the workflow as a reusable `/skill`. |
| **`UC-11`** | **Single-Asset to Whole-Portfolio Rebuild & Monthly Variance Bridge** *(CBRE Workflow 5)* | Excel | Expand a single-property long-income template into a multi-asset portfolio rollup and reconcile Month-1 vs. Month-2 valuation movements via `model_memory` (`workbook_fingerprint`) with zero unexplained residual. |
| **`UC-12`** | **200-Unit Colour-Coded Construction Programme Parsing** *(CBRE Workflow 6)* | Excel | Read cell RGB fill colours (`read_color_grid` / `parse_color_coded_programme`) where schedule stages are encoded purely by cell background fill with empty values, and recalculate cash-flow timing on date slips. |
| **`UC-13`** | **Messy Client Tenancy Ingestion → Model → Report → Deck** *(CBRE Workflow 7)* | All 4 | Ingest `.eml`, `.pdf`, or messy client rent-roll spreadsheets, map columns deterministically into valuation schema inputs, and synchronize narrative outputs into Word and PowerPoint. |

---

## 3. System Architecture

```mermaid
flowchart TB
    subgraph Office["Microsoft 365 Host Applications (Desktop Mac/Win & Web)"]
        XL["Excel Task Pane<br/>(Office.js Excel.run · Bounded Selection & Revert)"]
        PPT["PowerPoint Task Pane<br/>(Office.js PowerPoint.run · Slide Master & Tables)"]
        WD["Word Task Pane<br/>(Office.js Word.run · Tracked Changes & Comments)"]
        OL["Outlook Task Pane<br/>(Mailbox 1.8 + Browser-Only MSAL Graph)"]
    end

    subgraph Frontend["Unified React 18 + TypeScript + Vite Add-in"]
        AG["AuthGate.tsx<br/>(Office.context.ui.displayDialogAsync)"]
        SB["GeminiAgentSidebar.tsx<br/>Streaming Markdown · ActionReviewCard · SkillsModal · SettingsModal"]
        BR["Dual-Mode Office Bridge (bridge.ts & tools.ts)<br/>Live Office.js Host Adapters + 4-App Browser Simulator"]
    end

    subgraph BFF["Thin BFF / Orchestration Server (FastAPI · Cloud Run)"]
        AUTH["Google Identity OAuth 2.0 + PKCE<br/>(/auth/start · /auth/callback · Fernet google_sessions)"]
        HUB["REST / SSE (/api/chat · /chat/stream)<br/>+ Origin-Checked WebSocket SessionHub"]
        ENG["GeminiAgent Engine & StreamAssist Client<br/>(gemini_agent_engine.py · gemini_enterprise.py)"]
        XLI["Deterministic Excel & OpenXML Engine<br/>(excel_intelligence.py · sandbox_bridge.py)"]
        DB[("SQLite + Fernet Store<br/>(Sessions · ACLs · Skills · Audit Log)")]
    end

    subgraph Google["Google Cloud"]
        GOAUTH["Google Identity<br/>(OAuth 2.0 · Internal Consent)"]
        GE["Gemini Enterprise<br/>AssistantService.StreamAssist<br/>(discoveryengine.googleapis.com)"]
    end

    XL & PPT & WD & OL --> BR --> SB
    SB --> AG
    AG <-->|"1. Office Dialog OAuth"| AUTH
    AUTH <-->|"Code + PKCE + Refresh"| GOAUTH
    SB <-->|"2. HTTPS + SSE + WS (Bearer <app_session_token>)"| HUB
    HUB --> ENG & XLI & DB
    ENG -->|"3. POST :streamAssist<br/>Bearer <user_google_access_token><br/>X-Goog-User-Project"| GE
```

### 3.1 Architectural Principles
1. **Why a Thin Cloud Run / FastAPI BFF with Google Identity:**
   - Keeps the OAuth `client_secret` and long-lived Google `refresh_token` encrypted at rest (`Fernet` in `google_sessions`) so analysts do not have to re-authenticate every hour inside Office WebViews.
   - Normalizes `StreamAssist`'s chunked JSON-array HTTP response (`[{...},\n{...}]`) into clean Server-Sent Events (`SSE`) (`status`, `tool_call`, `delta`, `done`) without browser CORS or partial-JSON framing issues.
2. **Strict Per-User Cloud Invocation (Zero Service-Account Impersonation):**
   - In Google Identity mode (`auth_mode == "google_oauth"`), every `StreamAssist` request carries the signed-in user's own `Authorization: Bearer <user_google_access_token>` (scoped strictly to `openid email profile https://www.googleapis.com/auth/discoveryengine.assist.readwrite`). If no user session is attached, the backend refuses the call rather than falling back to server credentials.
3. **Zero Vertex AI:**
   - Cloud turns route exclusively to `https://{location-}discoveryengine.googleapis.com/v1/projects/{project}/locations/{location}/collections/default_collection/engines/{engine}/assistants/default_assistant:streamAssist` (omitting `{location}-` when `location == "global"`). An automated codebase guard test (`test_zero_vertex_ai_references_across_application_codebase`) blocks any `aiplatform.googleapis.com` or `vertexai=True` code from landing.

---

## 4. Functional Requirements (`FR-*`)

Requirement priority uses MoSCoW: **`M`** = Must-have (GA blocker), **`S`** = Should-have, **`C`** = Could-have. Every requirement below is implemented in the current codebase.

### 4.1 Core Task Pane, Streaming, Citations & Honesty (`FR-CORE`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-CORE-01`** | **M** | Single responsive task pane (`320px`–`1440px`) running inside Excel, PowerPoint, Word, and Outlook on Windows, macOS, and Web, auto-detecting `Office.context.host` and Office Light/Dark/Colorful/Gray themes. | `main-taskpane.tsx`, `bridge.ts`, `GeminiAgentSidebar.tsx` |
| **`FR-CORE-02`** | **M** | Progressive SSE streaming (`POST /api/sessions/{id}/chat/stream` and `POST /api/chat`) rendering `answer.replies` text deltas, `"Thinking…"` indicators, and `"Working… · <tool/skill>"` pills in real time. | `gemini_enterprise.py`, `main.py`, `client.ts` |
| **`FR-CORE-03`** | **M** | Clickable inline citations (`'Sheet'!A1`, `[Workbook.xlsx]'Sheet'!A1`, `Slide N`, clause phrase, connector URI) that navigate/select the target location in the host app, paired with a collapsible **`Cells Read`** provenance drawer separating verified tool reads from `[model-reported]` references. | `GeminiAgentSidebar.tsx`, `office_tools.py`, `bridge.ts` |
| **`FR-CORE-04`** | **M** | Multi-turn conversation threads with **New Thread (`+`)** and **Clear History** (`DELETE /api/sessions/{id}/messages`), resetting both local messages and server-side `assist_sessions`. | `main.py`, `db.py`, `GeminiAgentSidebar.tsx` |
| **`FR-CORE-05`** | **M** | Instant **Stop** button during generation (`AbortController` + FastAPI disconnect check) cancelling in-flight turns within `≤ 2.0s` without leaving orphaned user or assistant messages in SQLite. | `main.py`, `client.ts`, `GeminiAgentSidebar.tsx` |
| **`FR-CORE-06`** | **M** | Strict **Non-Fabrication / Honesty Mode** (`GEMINI_AGENT_DEMO_MODE=0` default in HTTPS Office mode): if cloud credentials are missing or upstream fails, return an explicit error explanation with `0` fabricated figures, `0` fake `PASS` QA badges, and `0` scripted actions. | `config.py`, `gemini_agent_engine.py`, `connectors.py` |
| **`FR-CORE-07`** | **S** | Browser voice dictation (`Web Speech API` microphone toggle) with an explicit inline privacy disclosure banner and admin policy gate (`disabled_features: ["dictation"]`). | `GeminiAgentSidebar.tsx` |
| **`FR-CORE-08`** | **S** | Thumbs-up / thumbs-down message feedback (`POST /api/sessions/{id}/feedback`) persisted to audit/telemetry when `allow_feedback` is enabled. | `main.py`, `GeminiAgentSidebar.tsx` |

### 4.2 Context Capture, Uploads & Session Grounding (`FR-CTX`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-CTX-01`** | **M** | Bounded automatic host context snapshot (`readContext()`) with an **"Include selection"** toggle in Excel; `selectedRange` is resized via `getResizedRange` (`≤ 50 × 20` in Office.js, `≤ 2,000` cells in TSV prompt, `≤ 30,000` total query chars) **before** calling `.load('values,formulas,numberFormat')` so whole-sheet selections (`Ctrl+A`) never throw `PayloadSizeLimitExceeded`. | `excelAdapter.ts`, `gemini_enterprise.py`, `GeminiAgentSidebar.tsx` |
| **`FR-CTX-02`** | **M** | Reference document upload (`POST /api/sessions/{id}/upload`, drag-and-drop or file picker, `≤ 25 MB` compressed) supporting `.pdf` (`pypdf`, up to 150 pages), `.docx`, `.xlsx`, `.xlsm` (including static `vbaProject.bin` summary), `.pptx`, `.eml` (MIME body + attachment list), `.csv`, `.md`, `.txt`, and `.json` up to `250,000` extracted characters. | `main.py`, `excel_intelligence.py` |
| **`FR-CTX-03`** | **M** | Overlapping `1,000`-character chunk retrieval (`_select_relevant_doc_chunks`) across full `250,000`-character uploads with clause-number and numeric phrase boosting so deep clauses (e.g., Clause 34 on page 80) are reliably retrieved into prompt context. | `gemini_agent_engine.py` |
| **`FR-CTX-04`** | **M** | Individual and bulk uploaded document deletion (`DELETE /api/sessions/{id}/documents/{doc_id}` and `(×)` UI chip button) restricted to session owner or admin. | `main.py`, `db.py`, `GeminiAgentSidebar.tsx` |

### 4.3 Microsoft Excel Native Capabilities & Deterministic Intelligence (`FR-XL`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-XL-01`** | **M** | **9 Live Read-Only Excel Tools:** `list_sheets` (including `Hidden`/`VeryHidden` & protection state), `read_range` (`getResizedRange`-bounded + Named Range resolution), `get_formulas`, `preflight_protection` (sheet protection, cell lock, Data Validation rules), `search_workbook` (bounded block scanner across visible sheets), `list_named_ranges_and_tables`, `trace_precedents` (1–3 hops + Named Range formula resolution), `trace_dependents`, and `read_color_grid` (RGB cell fill hex extraction). | `office_tools.py`, `tools.ts`, `excelAdapter.ts` |
| **`FR-XL-02`** | **M** | **Unlocked Input Cell Updates (`excel_update_cells`):** Write scalar values (`rawValue`) with `#FEF3C7` diff highlights, blocking formula overwrites unless `allowFormulaWrite: true` and validating against inline Excel Data Validation lists. | `excelAdapter.ts`, `ActionReviewCard.tsx` |
| **`FR-XL-03`** | **M** | **Explicit `"Insert into selected cells"` Write-Back:** Markdown tables and fenced Excel formulas (` ```excel\n=...\n``` `) returned by `StreamAssist` automatically compile into reviewable `ActionReviewCard` proposals (`review_badge: "Insert into selected cells"`, `auto_applicable: false`) anchored at the user's active selection; formula strings in value tables are escaped as literal text (`'=...`) so `excel_update_cells` never injects unintended formulas. | `gemini_enterprise.py`, `ActionReviewCard.tsx` |
| **`FR-XL-04`** | **M** | **Formula & Named-Range Authoring (`excel_write_formulas`):** Create workbook `NamedItem` definitions resolved to live `Excel.Range` objects (`wb.names.add(name, range)`) and write live Excel formulas, always gated for manual human approval (`auto_applicable: false`) even in Automatic mode. | `excelAdapter.ts`, `gemini_agent_engine.py` |
| **`FR-XL-05`** | **M** | **Sheet & Cell Protection Hard Guardrail:** Pre-flight inspect `wb.protection`, `ws.protection.protected`, `cell.format.protection.locked`, and `VeryHidden` sheets; emit `blockedEdits` callouts in red and **never** call `worksheet.protection.unprotect()` or ask the user for sheet passwords. | `excelAdapter.ts`, `excel_intelligence.py`, `ActionReviewCard.tsx` |
| **`FR-XL-06`** | **M** | **High-Scale Multi-Tab Batching (`135–200+` Tabs):** Chunk writes in batches of `150` edits, switch `workbook.application.calculationMode = Excel.CalculationMode.manual` when `edits.length > 20`, and restore `CalculationMode.automatic` + `calculate(Excel.CalculationType.full)` in a `finally` block. | `excelAdapter.ts` |
| **`FR-XL-07`** | **M** | **Native Charts (`excel_create_chart`) & PivotTables (`excel_create_pivot`):** Create bound Office.js charts (`ColumnClustered`, `Line`, `BarClustered`, `Pie`, `Area`, `XYScatter`) and native `PivotTable` objects (`rowHierarchies`, `columnHierarchies`, `dataHierarchies`). | `excelAdapter.ts`, `models.py` |
| **`FR-XL-08`** | **M** | **Range Formatting (`excel_format_range`) & Sheet/Row Operations (`excel_manage_sheets`):** Apply `numberFormat`, font weight/style/color, and fill color; support `add`, `rename`, `reorder` (`ws.position`), `insert_rows`, and `delete_rows` (snapshotting deleted row formulas/formats for undo). | `excelAdapter.ts` |
| **`FR-XL-09`** | **M** | **Multi-Workbook Tracking & Cross-Workbook Transfer (`excel_cross_workbook_sync`):** Register multiple open workbooks per session in `workbook_contexts`, disambiguate `[Workbook.xlsx]'Sheet'!A1` citations, and stage cross-workbook data transfers. | `db.py`, `main.py`, `excelAdapter.ts` |
| **`FR-XL-10`** | **M** | **Deterministic `openpyxl` / ZIP Intelligence (`excel_intelligence.py`):** Provide deterministic formula/error sweeps, RGB/theme colour-coded programme parsing (`parse_color_coded_programme`), static `.xlsm` `vbaProject.bin` inspection (`inspect_vba_project`) & closed-form land-value modernisation (`modernize_land_value_macro`), monthly valuation variance bridges, and messy tenancy schedule column mapping. | `excel_intelligence.py` |
| **`FR-XL-11`** | **M** | **Full 1-Click Revert & Clear Highlights:** Persist pre-edit cell formulas/values/fills/numberFormats (both in-memory and in `Office.context.document.settings` up to `64 KB`) plus structural undo tokens (`added_chart`, `added_pivot`, `formatted_range`, `added_sheet`, `reordered_sheet`, `inserted_rows`, `deleted_rows`, `added_name`) so `revertExcelAction` restores exact prior workbook state. | `excelAdapter.ts` |

### 4.4 Microsoft PowerPoint Native Capabilities (`FR-PPT`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-PPT-01`** | **M** | **Full-Deck Slide Reading (`read_slide`, `1..N`):** Read any slide in decks of arbitrary length (no 15-slide cap), extracting text-capable shape text, native `Table` cell matrices, Speaker Notes (`slide.notesSlide`), and active slide selection (`context.presentation.getSelectedSlides()`). | `powerpointAdapter.ts`, `tools.ts` |
| **`FR-PPT-02`** | **M** | **Slide Master-Preserving Updates & Slide Creation (`powerpoint_update_slide`, `powerpoint_add_slide`):** Populate title and body placeholders via locale-independent `placeholderFormat.type` (`PowerPointApi 1.8`) with name/geometric fallback, enforcing `≤ 5` concise bullets per slide and inheriting corporate Slide Master layouts (`slideMasters.getItemAt(0)`). | `powerpointAdapter.ts` |
| **`FR-PPT-03`** | **M** | **Native Slide Tables, Speaker Notes & Slide Management:** Support `powerpoint_insert_table` (`shapes.addTable`), `powerpoint_set_notes`, and `powerpoint_manage_slides` (`move` / `delete` backed by `exportAsBase64` / `insertSlidesFromBase64` undo snapshots) plus full `revertPowerPointAction`. | `powerpointAdapter.ts`, `models.py` |

### 4.5 Microsoft Word Native Capabilities (`FR-WD`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-WD-01`** | **M** | **Query-Driven Clause Search & Revision Reading (`read_doc_section`):** Search document paragraphs by heading or phrase across long contracts, list up to `500` structural headings, read reviewer comments (`body.getComments()`), and inspect existing tracked revisions (`getTrackedChanges()`, `WordApi 1.6`). | `wordAdapter.ts`, `tools.ts` |
| **`FR-WD-02`** | **M** | **Mandatory Native Tracked Changes (`word_tracked_edit`):** Require `WordApi 1.4` and set `document.changeTrackingMode = Word.ChangeTrackingMode.trackAll` before any body replacement/insertion; **fail closed** (refuse untracked modification) if the host does not support Tracked Changes; handle target passages `> 255` chars via head/tail range expansion (`expandTo`) with exact text verification while preserving heading styles and numbering. | `wordAdapter.ts` |
| **`FR-WD-03`** | **M** | **Comment Replies, Native Tables & Revert:** Support `word_comment_reply` (replying to and optionally resolving `Word.Comment` threads), `word_insert_table` (`insertTable`), and `revertWordAction`. | `wordAdapter.ts`, `models.py` |

### 4.6 Microsoft Outlook & Browser-Side Graph Capabilities (`FR-OL`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-OL-01`** | **M** | **Active Mail Context (`read_mail_item`) & Browser-Side Microsoft Graph Tools:** Read the open message/appointment via `Office.context.mailbox.item` and execute `search_mailbox` (capped at 25 messages), `read_mail_thread`, `find_meeting_times` (`me/findMeetingTimes` free/busy), and `read_mail_attachments` (extracting `.docx`, `.xlsx`, `.csv`, and `.txt` attachments inline in the browser) using MSAL Nested App Auth (`graphAuth.ts`). | `outlookAdapter.ts`, `outlookGraph.ts`, `graphAuth.ts`, `tools.ts` |
| **`FR-OL-02`** | **M** | **Browser-Only Graph Token Residency & Least-Privilege Scopes:** Microsoft Graph tokens (`User.Read`, `Mail.ReadWrite`, `Calendars.Read`) stay strictly in browser memory and are never sent to the GeminiAgent backend; **`Mail.Send` is never requested**. | `graphAuth.ts`, `outlookGraph.ts` |
| **`FR-OL-03`** | **M** | **Hard Draft-Only Guardrail (`outlook_draft_reply`, `outlook_schedule_meeting`):** Stage replies and calendar invites via `displayReplyAllForm` / `displayNewMessageForm` / `displayNewAppointmentForm` or Graph `createReply` / `me/messages` draft creation (`draftOnly: true`); architecturally never call `sendMail` or `item.sendAsync`. | `outlookAdapter.ts`, `outlookGraph.ts` |

### 4.7 Cross-App Orchestration & Recurring Model Memory (`FR-XAPP`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-XAPP-01`** | **M** | **Real-Time WebSocket `SessionHub` & Stateful `StreamAssist` Continuity:** Synchronize `new_messages`, `context_updated`, `action_status`, and `shared_metrics` across open Excel, Word, PowerPoint, and Outlook task panes in real time (`/ws/session/{id}`), while chaining `sessionInfo.session` per `(session_id, user_id)` in `assist_sessions`. | `main.py`, `db.py`, `gemini_enterprise.py` |
| **`FR-XAPP-02`** | **S** | **Recurring Workbook Baseline Memory (`model_memory`):** Persist approved period summaries and key metrics keyed by `workbook_fingerprint` (`POST /api/models/memory`, `GET /api/models/{fp}/memory`) and surface prior-period baseline recall banners when reopening a recurring monthly/quarterly model. | `db.py`, `main.py`, `GeminiAgentSidebar.tsx` |
| **`FR-XAPP-03`** | **M** | **Private-by-Default Access Control & Named-Collaborator Sharing:** Default every session and `model_memory` record to `sharing_scope = "private"` (owner-only; non-owners get `HTTP 403`), allowing owners to share with explicitly named collaborator emails (`sharing_scope = "team_acl"`, rejecting `"*"` wildcards with `HTTP 422`). | `db.py`, `main.py`, `GeminiAgentSidebar.tsx` |

### 4.8 Human-in-the-Loop Review, Execution Modes & Prompt-Injection Guardrails (`FR-EDIT`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-EDIT-01`** | **M** | **Granular `ActionReviewCard` Diff Preview:** Display target app badge, safety badge (`Insert into selected cells`, `Highlighted Cell Diffs`, `Native Tracked Changes`, `Draft Only — Never Auto-Sent`), per-cell approve/exclude checkboxes in Excel, clickable cell chips, protection-blocked cell callouts, and **Apply / Revert** controls. | `ActionReviewCard.tsx` |
| **`FR-EDIT-02`** | **M** | **Step-by-Step vs. Automatic Execution Mode:** Default to `step_by_step` (`require_human_approval: true`). Even when the user selects `automatic` (when permitted by `AdminPolicy.allow_automatic_mode`), auto-apply is strictly restricted to `≤ 10` unlocked Excel input updates or read-only audit highlights that are grounded in live tool reads; `StreamAssist` table/formula proposals, formula authoring, structural sheet/row ops, Word/PPT/Outlook actions, and turns with untrusted content **never** auto-apply (`auto_applicable = False`). | `gemini_agent_engine.py`, `gemini_enterprise.py`, `GeminiAgentSidebar.tsx` |
| **`FR-EDIT-03`** | **M** | **Untrusted External Content & Prompt-Injection Shield (`_has_untrusted_content`):** Detect untrusted external inputs (uploaded documents, Outlook emails, document comments/notes, connector snippets, and adversarial injection patterns in cell strings), force `auto_applicable = False`, stamp `payload.untrusted_source = True`, and render an amber provenance warning banner on `ActionReviewCard`. | `gemini_agent_engine.py`, `ActionReviewCard.tsx` |

### 4.9 Extensibility: Skills, Connectors & OpenXML Deliverable Export (`FR-EXT`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-EXT-01`** | **M** | **Personal & Organization `SKILL.md` Registry:** Ship 5 immutable governed skills (`/cre-underwriting-audit`, `/cre-ic-memo-redline`, `/cre-steerco-deck`, `/executive-inbox-triage`, `/m365-cross-app-briefing`, protected with `HTTP 403` against overwrite/delete); allow every authenticated user to create/edit/delete isolated **Personal Skills (`scope="personal"`)** in `user_skills` and allow admins to manage **Org Skills (`scope="org"`)** serialized safely via `yaml.safe_dump` (`≤ 32,000` chars). | `skills_registry.py`, `db.py`, `SkillsModal.tsx` |
| **`FR-EXT-02`** | **M** | **Gemini Enterprise Connector Grounding & Consent Prompts:** Surface grounded enterprise citations (`textGroundingMetadata.references`), emit live `"Working… · <tool>"` status pills for `invokedSkills` / `invocationTools`, and display actionable user OAuth consent prompts whenever `StreamAssist` returns `connectorAuthErrors`. | `gemini_enterprise.py` |
| **`FR-EXT-03`** | **S** | **Standalone QA-Verified OpenXML Deliverable Export:** Compile and download standalone `.xlsx` (live formulas), `.docx` (annotated redlines/comments), and `.pptx` (widescreen 16:9 KPI & table slides with Speaker Notes) via `POST /api/export/{xlsx|docx|pptx}`. | `sandbox_bridge.py`, `main.py` |

### 4.10 Enterprise Identity, Deployment & Admin Governance (`FR-ADM`)

| ID | Priority | Requirement | Codebase Implementation |
| :--- | :---: | :--- | :--- |
| **`FR-ADM-01`** | **M** | **Google Identity OAuth 2.0 + PKCE via Office Dialog API:** Gate the task pane with `AuthGate.tsx` when `GEMINI_AGENT_GOOGLE_CLIENT_ID` + `SECRET` are configured; open `/auth/start` (or `/api/auth/google/start`) via `Office.context.ui.displayDialogAsync`, verify ID token `iss`/`aud`/`exp`/`email_verified` and optional `GEMINI_AGENT_GOOGLE_ALLOWED_DOMAINS` (`hd` claim), require `discoveryengine.assist.readwrite`, encrypt refresh/access tokens with `Fernet`, store only SHA-256 hashes of opaque app session tokens, refresh automatically on expiry, and revoke at Google on sign-out. | `google_identity.py`, `AuthGate.tsx`, `client.ts`, `main.py` |
| **`FR-ADM-02`** | **M** | **Multi-Mode Enterprise Auth & Loopback Safety:** Support `google_oauth`, `entra_sso` (RS256 JWKS validation), `token` (`GEMINI_AGENT_API_TOKENS`), `trusted_header` (reverse-proxy only), and `local_single_user` (enforcing `enforce_safe_network_bind()` to refuse binding to `0.0.0.0` without auth). | `security.py`, `main.py` |
| **`FR-ADM-03`** | **M** | **Centralized M365 Manifests & Production Builder:** Provide `unified-manifest.json` (Teams/M365 v1.19), `manifest-excel-word-ppt.xml`, and `manifest-outlook.xml` (each whitelisting the app domain + `https://accounts.google.com` in `<AppDomains>` / `validDomains`), plus `scripts/build-production-manifests.mjs` (`npm run build:manifests`) rewriting `localhost` to the production HTTPS origin with zero residual loopback references. | `manifests/*`, `scripts/build-production-manifests.mjs` |
| **`FR-ADM-04`** | **M** | **Organization Admin Policy, Functional ZDR & Retention Scheduler:** Provide admin-only `GET/PUT /api/admin/policy` (`allow_uploads`, `allow_automatic_mode`, `allow_skill_authoring`, `allow_cross_app`, `allow_feedback`, `disabled_features`, `retention_days`, `audit_retention_days`), functional `zero_data_retention_enabled()` (purging SQLite content tables and skipping persistence while keeping ephemeral action status updates working), daily startup/background TTL purges (`_retention_loop`), usage analytics (`/api/admin/analytics`), ACL-filtered audit logs (`/api/audit-log`), and OpenTelemetry export (`telemetry.py`). | `db.py`, `main.py`, `telemetry.py`, `SettingsModal.tsx` |

---

## 5. Non-Functional Requirements (`NFR-*`)

| ID | Category | Requirement & Acceptance Threshold |
| :--- | :--- | :--- |
| **`NFR-SEC-01`** | **Authentication & RBAC** | Every `/api/*` (except `/api/health`, `/api/auth/config`, and OAuth start/callback) and `/ws/session/*` endpoint enforces `Principal` resolution; admin mutations (`PUT /api/settings`, `PUT /api/admin/policy`, org skills, connectors, retention purge) require `is_admin == True` (`HTTP 403` otherwise); spoofed `X-GeminiAgent-User` headers are ignored in `google_oauth`, `entra_sso`, and `token` modes. |
| **`NFR-SEC-02`** | **Transport, CORS & CSWSH** | Office task panes run over HTTPS (`TLS 1.2+`); CORS defaults to explicit origin allowlists (never `*`); `/ws/session/{id}` validates the `Origin` header against `CORS_ORIGINS` (`1008` policy close on mismatch). |
| **`NFR-SEC-03`** | **XSS, Injection & Archive Safety** | `MarkdownView.tsx` uses zero `dangerouslySetInnerHTML`; `dialog_result_page` escapes `<`, `>`, `&`, `\u2028`, `\u2029` and sets `Cache-Control: no-store`; `assist_endpoint` validates GCP project/location/engine/quota-project identifiers via strict regexes; `_validate_zip_archive` rejects OpenXML zip-bombs exceeding `100 MiB` uncompressed or `5,000` entries (`HTTP 413`). |
| **`NFR-PRIV-01`** | **Secret & Token Protection** | Google OAuth refresh/access tokens are encrypted at rest with `Fernet` (`GEMINI_AGENT_TOKEN_ENC_KEY`); raw app session tokens are never stored (SHA-256 hash only); `GET /api/settings` masks `gemini_api_key` (`••••`); Microsoft Graph tokens never leave browser memory. |
| **`NFR-PRIV-02`** | **Zero Data Retention & Dual-Clock Purge** | Enabling `zero_data_retention: true` immediately purges `messages`, `context_snapshots`, `workbook_contexts`, `documents`, and `assist_sessions` and skips future writes; when retention is enabled, user content purges after `retention_days` (default `30`) while compliance audit metadata follows `audit_retention_days` (default `365`). |
| **`NFR-PERF-01`** | **Spreadsheet Scale & Responsiveness** | `read_range` and `get_formulas` on a `10,000`-cell formula sheet complete in `< 1,000 ms` (`~44 ms` measured on desktop Excel); applying `100` unlocked cell edits completes in `< 5,000 ms` (`~226 ms` measured via chunked manual-calculation batching); whole-sheet selections (`1,048,576 × 16,384`) are bounded via `getResizedRange` before `.load()`. |
| **`NFR-REL-01`** | **Streaming, Reconnect & Cancellation** | WebSocket client reconnects automatically with exponential backoff; clicking **Stop** aborts SSE within `≤ 2.0s` with zero orphaned DB rows; foreign/expired `StreamAssist` session names reset cleanly to `.../sessions/-`; failed Google token refreshes revoke the expired session and prompt clean re-authentication (`401` → `AuthGate`). |
| **`NFR-UX-01`** | **Accessibility (WCAG 2.1 AA)** | All icon buttons, form controls, per-cell checkboxes, and composer inputs carry explicit `aria-label` attributes; dialogs use native `<dialog>` keyboard focus management (`Escape` to close, `Tab` order); Light and Dark themes maintain WCAG AA contrast down to `320px` task-pane width. |

---

## 6. API, Tool & Action Inventory

### 6.1 Key Backend Endpoints (`backend/app/main.py`)
- **Auth & Identity:** `GET /api/auth/config`, `GET /auth/start`, `GET /auth/callback`, `GET /api/auth/google/start`, `GET /api/auth/google/callback`, `GET /api/auth/me`, `POST /api/auth/logout`
- **Cloud Status & Settings:** `GET /api/health`, `GET /api/gemini-agent/status`, `GET/PUT /api/settings`, `GET/PUT /api/admin/policy`, `POST /api/admin/retention/purge`, `GET /api/admin/analytics`, `GET /api/audit-log`
- **Chat, Sessions & Context:** `POST /api/chat` (SSE), `POST /api/sessions/{id}/chat/stream` (SSE), `POST /api/sessions/{id}/chat` (JSON), `GET/POST /api/sessions`, `GET /api/sessions/{id}`, `PUT /api/sessions/{id}/sharing`, `DELETE /api/sessions/{id}/messages`, `POST /api/sessions/{id}/context`, `GET /api/sessions/{id}/workbooks`, `WS /ws/session/{id}`
- **Actions, Uploads, Memory, Skills & Exports:** `POST /api/sessions/{id}/actions/{action_id}/status`, `POST /api/sessions/{id}/upload`, `DELETE /api/sessions/{id}/documents[/{doc_id}]`, `POST /api/sessions/{id}/feedback`, `POST /api/models/memory`, `GET /api/models/{fingerprint}/memory`, `GET/POST/PUT/DELETE /api/skills[/{name}]`, `GET/PUT /api/connectors[/{id}]`, `POST /api/export/{xlsx|docx|pptx}`, `GET /api/manifests/{filename}`

### 6.2 Live Read-Only Office.js & Graph Tools (`16` Total)
- **Excel (`9`):** `list_sheets`, `read_range`, `get_formulas`, `preflight_protection`, `search_workbook`, `list_named_ranges_and_tables`, `trace_precedents`, `trace_dependents`, `read_color_grid`
- **PowerPoint (`1`):** `read_slide`
- **Word (`1`):** `read_doc_section`
- **Outlook (`5`):** `read_mail_item`, `search_mailbox`, `read_mail_thread`, `find_meeting_times`, `read_mail_attachments`

### 6.3 Reviewable `ProposedAction` Types (`19` Total)
- **Excel (`8`):** `excel_update_cells`, `excel_write_formulas`, `excel_audit_formulas`, `excel_cross_workbook_sync`, `excel_create_chart`, `excel_create_pivot`, `excel_format_range`, `excel_manage_sheets`
- **Word (`3`):** `word_tracked_edit`, `word_comment_reply`, `word_insert_table`
- **PowerPoint (`5`):** `powerpoint_update_slide`, `powerpoint_add_slide`, `powerpoint_insert_table`, `powerpoint_manage_slides`, `powerpoint_set_notes`
- **Outlook (`2`):** `outlook_draft_reply`, `outlook_schedule_meeting`
- **Cross-App (`1`):** `cross_app_sync`

---

## 7. Verification & Release Readiness Traceability

| Verification Layer | Suite / Command | Coverage |
| :--- | :--- | :--- |
| **Backend Unit, Security, StreamAssist & CBRE Suites** | `npm run test:backend` (`backend/tests/test_*.py`) | `89` automated tests covering `StreamAssist` JSON-array chunking, Google OAuth + PKCE + Fernet encryption, `/auth/start` + `/api/chat` SSE, zero-Vertex-AI codebase guard, RBAC/ACL isolation, ZDR ephemeral mode, zip-bomb & network-bind guards, and CBRE Suites A–L. |
| **Static Type Safety & Production Bundle** | `npm run typecheck && npm run build:frontend` | Strict TypeScript (`tsc --noEmit`, `0` errors) and Vite multi-entry bundle (`index.html`, `taskpane.html`, `commands.html`). |
| **Playwright UI & Office.js Host Adapters** | `npm run test:e2e` (`frontend/e2e/*.spec.ts`) | `10` end-to-end browser & adapter tests covering Excel protection blocking, 135-asset manual-calculation deferral, Named-Range authoring, RGB fill reading, Word `TrackAll` fail-closed enforcement, PowerPoint Slide 32 table/notes & Revert, and Gemini Enterprise Settings configuration. |
| **Production Manifest Validation** | `GEMINI_AGENT_PUBLIC_URL=https://<domain> npm run build:manifests` | Generates production `unified-manifest.json`, `manifest-excel-word-ppt.xml`, and `manifest-outlook.xml` with `accounts.google.com` whitelisted and `0` residual `localhost` references. |
| **Comprehensive Test Plans** | [PRODUCTION_READINESS_AND_CBRE_TEST_PLAN.md](PRODUCTION_READINESS_AND_CBRE_TEST_PLAN.md) & [EXCEL_TEST_PLAN.md](../gemini-agent-for-m365/docs/EXCEL_TEST_PLAN.md) | Full L1–L7 production readiness gates (`G1`–`G10`), CBRE 15-requirement matrix (`TC-CBRE-01`–`15`), and 7 presenter workflows (`E2E-CBRE-01`–`07`). |
