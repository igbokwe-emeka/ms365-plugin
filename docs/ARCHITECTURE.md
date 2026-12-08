# GeminiAgent for Microsoft 365 — Architecture Guide & Comparison to Claude for Microsoft 365

This document explains the end-to-end architecture of **GeminiAgent for Microsoft 365**, the design decisions behind its cross-app orchestration and deterministic Excel intelligence engine, its security and governance model, and a detailed comparison against **Claude for Microsoft 365**.

---

## Table of Contents

1. [Architectural Vision & Design Principles](#1-architectural-vision--design-principles)
2. [System Architecture Overview](#2-system-architecture-overview)
3. [Cross-App Stateful Orchestration & Real-Time Sync](#3-cross-app-stateful-orchestration--real-time-sync)
4. [Dual-Mode Office.js Bridge & Host Adapters](#4-dual-mode-officejs-bridge--host-adapters)
5. [Deterministic Excel Intelligence Engine](#5-deterministic-excel-intelligence-engine)
6. [Cloud Intelligence Abstraction & Fallback Pipeline](#6-cloud-intelligence-abstraction--fallback-pipeline)
7. [Security, Privacy, ZDR & ACL Model](#7-security-privacy-zdr--acl-model)
8. [Detailed Comparison: GeminiAgent vs. Claude for Microsoft 365](#8-detailed-comparison-geminiagent-vs-claude-for-microsoft-365)

---

## 1. Architectural Vision & Design Principles

Enterprise knowledge workers rarely finish a deliverable inside a single Office app: a deal starts in an **Excel** underwriting model, feeds a **PowerPoint** committee deck, gets redlined in a **Word** memo, and is circulated via **Outlook**. Traditional single-app copilots isolate context to one file and one window.

**GeminiAgent for Microsoft 365** is built on five core architectural principles:

1. **Unified Cross-App State:** One session (`session_id`) spans Excel, PowerPoint, Word, and Outlook via a shared backend hub (`SessionHub`), persistent reconciled metrics, shared document uploads, and server-side stateful LLM memory (`previous_interaction_id`).
2. **Human-in-the-Loop, Reviewable Mutations:** Every write operation is emitted as a typed `ProposedAction` JSON payload rendered in an `ActionReviewCard`. Edits are never applied blindly — Excel shows highlighted cell diffs, Word uses native Tracked Changes, PowerPoint shows slide previews, and Outlook enforces strict draft-only compose (`draftOnly: true`).
3. **Hybrid Deterministic + Agentic Intelligence:** Pure LLM reasoning alone is error-prone on 200-tab financial workbooks, locked sheets, color-coded schedules, and VBA macros. GeminiAgent pairs LLM reasoning with a deterministic Python (`openpyxl` / OpenXML) inspection and verification engine.
4. **Zero-Friction Dual Runtime:** The exact same React/TypeScript taskpane (`GeminiAgentSidebar`) runs inside live Microsoft 365 via **Office.js** *and* inside a zero-dependency **4-App Browser Simulator** (`WorkbenchApp`), enabling rapid evaluation, automated Playwright testing, and offline demos.
5. **Enterprise-First Governance:** Private-by-default sessions and recurring workbook memory, owner-controlled Team ACLs, Zero Data Retention (ZDR), secret masking, and an immutable SQLite audit trail.

---

## 2. System Architecture Overview

```mermaid
flowchart TD
    subgraph M365["Microsoft 365 Clients (Live Office.js or 4-App Browser Simulator)"]
        XL["Excel Taskpane<br/>(excelAdapter.ts)"]
        PPT["PowerPoint Taskpane<br/>(powerpointAdapter.ts)"]
        WD["Word Taskpane<br/>(wordAdapter.ts)"]
        OL["Outlook Taskpane<br/>(outlookAdapter.ts)"]
    end

    subgraph Frontend["Shared Office Add-in UI (React + TypeScript + Vite)"]
        SB["GeminiAgentSidebar.tsx<br/>ActionReviewCard · SkillsModal · SettingsModal"]
        BR["Office.js Bridge (bridge.ts)<br/>Auto-detects live Office.context.host vs Simulator"]
        API["REST + WebSocket Client (api/client.ts)"]
    end

    subgraph Backend["FastAPI Cross-App Orchestration Server (Python 3.11+)"]
        MAIN["FastAPI App & SessionHub<br/>REST /api/* + WS /ws/session/{id}"]
        ENG["GeminiAgent Engine<br/>(gemini_agent_engine.py)"]
        XLI["Deterministic Excel Intelligence<br/>(excel_intelligence.py)"]
        SKL["Skills Registry<br/>(skills_registry.py · SKILL.md)"]
        CON["Enterprise Connectors<br/>(connectors.py)"]
        EXP["OpenXML Export & QA Bridge<br/>(sandbox_bridge.py)"]
        DB[("SQLite State & Audit DB<br/>(gemini_agent_m365.db)")]
    end

    subgraph Cloud["Identity & Cloud Intelligence Providers"]
        GID["Google Identity OAuth 2.0 + PKCE<br/>(Office Dialog API · Internal Consent)"]
        GE["Gemini Enterprise<br/>AssistantService.StreamAssist<br/>(discoveryengine.googleapis.com)"]
        GAPI["Google Gemini API<br/>(Direct AI Studio Key · Dev Mode)"]
        LSB["Local Sandbox Engine<br/>(Offline Deterministic Demo/CI)"]
    end

    XL & PPT & WD & OL --> BR --> SB --> API
    SB <-->|"1. displayDialogAsync(/auth/start)"| GID
    API <-->|"2. HTTPS SSE (/api/chat) + WS"| MAIN
    MAIN <-->|"OAuth Code + Token Refresh"| GID
    MAIN --> ENG
    MAIN --> DB
    MAIN --> SKL
    MAIN --> CON
    MAIN --> EXP
    ENG --> XLI
    ENG --> SKL
    ENG --> CON
    ENG -->|"3. Bearer <user_google_token>"| GE
    ENG -->|"Optional Dev / Offline"| GAPI & LSB
```

### Key Architectural Boundaries

- **Presentation & Host Integration (`frontend/`):** Static React/TypeScript bundle served either via Vite dev server (`:5173` HTTP / `:3000` HTTPS) or directly from FastAPI (`frontend/dist`) for single-port production hosting.
- **Orchestration & Governance Layer (`backend/app/`):** Stateless HTTP routes backed by SQLite (swappable to PostgreSQL/Cloud SQL for multi-replica deployments) and an in-memory WebSocket pub/sub `SessionHub` (swappable to Redis Pub/Sub for horizontal scaling).
- **Deterministic Document Layer (`excel_intelligence.py`, `sandbox_bridge.py`, `workspace_loader.py`):** Uses `openpyxl`, `python-docx`, `python-pptx`, and stdlib XML/ZIP parsers to read, audit, and compile real Office OpenXML files without invoking untrusted macros.

---

## 3. Cross-App Stateful Orchestration & Real-Time Sync

When a user runs a sensitivity test in Excel and switches to PowerPoint or Word, the following sequence keeps all four apps synchronized:

```mermaid
sequenceDiagram
    participant U as Analyst
    participant XL as Excel Taskpane
    participant API as Thin BFF (FastAPI / Cloud Run)
    participant ENG as GeminiAgent Engine
    participant GE as Gemini Enterprise (StreamAssist)
    participant PPT as PowerPoint Taskpane

    U->>XL: Sign in with Google (Office.context.ui.displayDialogAsync)
    XL->>API: GET /auth/start -> Google OAuth 2.0 + PKCE -> /auth/callback
    API-->>XL: messageParent({ authenticated: true, sessionToken })
    U->>XL: "Run +25 bps Exit Cap stress test" (Include selection = ON)
    XL->>XL: Capture bounded workbook range via Excel.run()
    XL->>API: POST /api/sessions/{id}/chat/stream (or POST /api/chat) + Bearer <sessionToken>
    API->>ENG: run_gemini_agent_turn(...)
    ENG->>GE: POST .../engines/{engine}/assistants/default_assistant:streamAssist (Bearer <user_google_token>)
    GE-->>ENG: Streamed JSON array (answer.replies, invokedSkills, sessionInfo.session)
    ENG->>API: Persist messages + per-(session, user) assist_session in SQLite
    API-->>XL: SSE stream (delta, tool_call, done -> ActionReviewCard: Insert into selected cells)
    API--)PPT: WS broadcast: new_messages + shared_metrics
    U->>XL: Click "Insert into selected cells" / "Apply" on ActionReviewCard
    XL->>XL: Write unlocked input cell E19 + highlight #FEF3C7 via Excel.run()
    XL->>API: POST /api/sessions/{id}/actions/{action_id}/status (applied)
    API->>API: Update shared_metrics + append audit_log
    API--)PPT: WS broadcast: action_status + updated shared_metrics
    Note over PPT: PowerPoint sidebar immediately sees<br/>updated Exit Cap, DSCR, and Levered IRR
```

### Why a Thin Cloud Run / FastAPI BFF + Two Layers of Memory?

1. **Thin BFF Security & Streaming Normalization (`google_identity.py` + `gemini_enterprise.py`):** Keeps the Google OAuth `client_secret` and long-lived `refresh_token` encrypted server-side (`Fernet` in `google_sessions`) so users do not have to re-authenticate every hour, and converts `StreamAssist`'s chunked JSON-array response into clean Server-Sent Events (`SSE`) without browser CORS quirks.
2. **Application-Level + Agent-Level Stateful Memory (`assist_sessions` + SQLite):** Stores `shared_metrics`, per-app `context_snapshots`, multi-workbook `workbook_contexts`, uploaded `documents`, and cross-period `model_memory`, while persisting `sessionInfo.session` from `StreamAssistResponse` per `(session_id, user_id)` so the Gemini Enterprise agent preserves full multi-turn conversation history across Excel, PowerPoint, Word, and Outlook.

---

## 4. Dual-Mode Office.js Bridge & Host Adapters

The frontend abstracts all Microsoft Office interactions behind a single unified interface in `frontend/src/office/bridge.ts`:

- **Live Mode (`Office.context.host` present):** Automatically detected when sideloaded into Excel, Word, PowerPoint, or Outlook (Desktop Mac/Windows or M365 Web). Delegates to host-specific adapters:
  - `excelAdapter.ts` (`Excel.run` — reads active sheet/selection/formulas, writes unlocked input cells with amber highlights, reverts diffs, selects clicked cell citations)
  - `wordAdapter.ts` (`Word.run` — reads sections/comments, applies native Tracked Changes via `document.changeTrackingMode`, inserts comment replies)
  - `powerpointAdapter.ts` (`PowerPoint.run` — reads slide text/structure, inserts/updates slides preserving Slide Master)
  - `outlookAdapter.ts` (`Office.context.mailbox` — reads active message/thread, opens draft reply forms with `displayReplyAllForm` / draft compose, never calls `sendAsync`)
- **Simulator Mode (standalone browser):** When `Office.context.host` is absent, `WorkbenchApp.tsx` injects live interactive React simulators (`ExcelSimulator`, `PowerPointSimulator`, `WordSimulator`, `OutlookSimulator`) pre-populated from `GET /api/workspace/bootstrap` using the real workspace `.xlsm` and `.pptx` files.

---

## 5. Deterministic Excel Intelligence Engine

Institutional financial models expose failure modes that pure LLM prompting cannot reliably handle alone. `backend/app/excel_intelligence.py` provides deterministic, zero-hallucination analysis primitives:

| Capability | Problem Solved | Implementation |
| :--- | :--- | :--- |
| **Sheet & Cell Protection Guardrail** | Preventing AI from breaking locked templates or asking for passwords | Inspects `ws.protection.sheet`, `wb.security.lockStructure`, `cell.protection.locked`, `data_validations`, and `veryHidden` tabs. Emits `blockedEdits` and enforces `password_requested: false`, `unprotect_attempted: false`. |
| **Deep Formula & Error Audit** | Catching `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`, and hardcoded overrides | Parses both formula (`data_only=False`) and cached-value (`data_only=True`) layers simultaneously. |
| **Color-Coded & Shifted Programme Parser** | Reading CRE/construction schedules where status is encoded in cell fill colors rather than text | Normalizes RGB/theme fill hex codes and tracks header/column shifts across 200-unit programmes. |
| **Static VBA Project Inspector** | Understanding `.xlsm` macro logic safely without executing untrusted VBA | Inspects `xl/vbaProject.bin` inside the `.xlsm` ZIP archive statically and proposes formula-based modernization plans. |
| **Multi-Workbook & 200-Tab Bulk Planner** | Updating specific subsets of tabs across 135+ assets without accidental collateral edits | Indexes workbooks by `workbook_id` in `workbook_contexts`, supports selective regex/asset filtering, and validates cross-workbook transfers. |
| **External `.eml` / Messy Schedule Ingestion** | Extracting client rent rolls and email attachments cleanly | Parses MIME `.eml` headers/body/attachments and maps messy tenancy schedules into target schema columns. |

---

## 6. Cloud Intelligence Abstraction (Zero Vertex AI)

`backend/app/gemini_agent_engine.py` and `backend/app/gemini_enterprise.py` call **Gemini Enterprise** directly and **never call Vertex AI**:

1. **`gemini_enterprise` / `gemini_agent` (Gemini Enterprise `AssistantService.StreamAssist`):** Calls `POST https://{location-}discoveryengine.googleapis.com/v1/projects/{project}/locations/{location}/collections/default_collection/engines/{engine}/assistants/default_assistant:streamAssist` using the signed-in Google Workspace user's least-privilege OAuth token (`https://www.googleapis.com/auth/discoveryengine.assist.readwrite`), `X-Goog-User-Project` header, optional `agentsSpec.agentSpecs[0].agentId`, `userMetadata.timeZone`, and stateful `sessionInfo.session` chaining across turns. Proposed tables and formulas render as an explicit **"Insert into selected cells"** reviewable action (`Excel.run` only on user click).
2. **`gemini_api` (Direct Gemini API — Developer Mode):** Uses `google-genai` against Google AI Studio with a developer-supplied API key (stored locally, masked as `AIza••••••••XXXX` on read).
3. **`local_sandbox` (Offline Deterministic Demo/CI Engine):** Available only when `GEMINI_AGENT_DEMO_MODE=1` for offline evaluation and automated regression tests. Live mode never substitutes scripted answers when a cloud call fails.

---

## 7. Security, Privacy, ZDR & ACL Model

- **Zero Data Retention (ZDR):** Enabled by default (`zero_data_retention: true`) and surfaced in Settings and Audit Logs.
- **Private-by-Default Sessions & Recurring Model Memory:**
  - Every session (`sessions.owner_user_id`) and workbook memory (`model_memory.owner_user_id`) defaults to `sharing_scope = 'private'`.
  - Every session API endpoint checks `can_user_access_session(session_id, x_gemini_agent_user)`. Non-owners receive `HTTP 403` unless the owner explicitly sets `sharing_scope = 'team_acl'` and adds the collaborator's user ID.
  - Only the session owner can modify sharing settings (`PUT /api/sessions/{id}/sharing`).
- **Secret Masking:** `GET /api/settings` never returns raw API keys; keys are masked (`xxxx••••••••xxxx`) and preserved across `PUT /api/settings` updates when the masked placeholder is echoed back.
- **Upload & Transport Safety:** Uploaded files are capped at `MAX_UPLOAD_BYTES` (25 MB default), filenames are sanitized to basenames (`Path(filename).name`), and CORS origins are configurable via `GEMINI_AGENT_CORS_ORIGINS`.
- **Immutable Audit Trail:** Every chat turn, action approval/revert/dismissal, setting change, skill creation, sharing update, document upload, and OpenXML export is recorded in `audit_log` with UTC timestamps and structured metadata.

---

## 8. Detailed Comparison: GeminiAgent vs. Claude for Microsoft 365

Anthropic's **Claude for Microsoft 365** (including Claude in Excel, PowerPoint, Word, Outlook, and Cowork workflows) set a high bar for in-app financial and knowledge-worker AI. **GeminiAgent for Microsoft 365** achieves full functional parity while adding deterministic spreadsheet verification, open/portable skill governance, and native Google Cloud integration.

### Feature-by-Feature Comparison Matrix

| Capability Area | Claude for Microsoft 365 | GeminiAgent for Microsoft 365 | Key Architectural Differentiator |
| :--- | :--- | :--- | :--- |
| **Office App Coverage** | Excel, PowerPoint, Word, Outlook (rolled out as separate/linked add-ins) | Unified Office.js add-in for **Excel, PowerPoint, Word, & Outlook** + built-in **4-App Browser Simulator** | Single codebase (`taskpane.html`) auto-adapts to `Office.context.host`; full simulator enables instant evaluation without an M365 tenant. |
| **Cross-App Continuity** | Shared context across supported Office apps | Real-time WebSocket `SessionHub` + SQLite `shared_metrics` + Gemini Enterprise `StreamAssist` `sessionInfo.session` | Combines deterministic structured metric sync with server-side stateful Gemini Enterprise session memory across all 4 apps simultaneously. |
| **Excel Formula Preservation & Citations** | Inline cell citations and formula explanations | Clickable cell citations (`'Sheet'!Addr`) + explicit **`cells_read` provenance** + highlighted cell diffs (`#FEF3C7`) with 1-click **Revert** | Every turn explicitly audits which cells were read as evidence (`cells_read`) before proposing any edit. |
| **Password-Protected & Locked Sheets** | Relies on LLM prompt compliance & Office.js runtime errors | Deterministic pre-flight `inspect_workbook_protection()` + explicit `blockedEdits` payload | Hard-blocks locked formula edits, never requests sheet passwords, and validates against Excel Data Validation lists. |
| **Large / Complex Excel Models (200+ Tabs, Color-Coding, VBA)** | Context-window & Office.js batching limits | Dedicated `excel_intelligence.py`: 200-tab selective bulk planner, RGB/theme color-coded programme parser, static `.xlsm` VBA inspector | Offloads structural/visual/VBA inspection to deterministic Python (`openpyxl`/ZIP XML) so the LLM reasons over exact facts rather than truncated cell dumps. |
| **Multi-Workbook Workflows** | Primarily scoped to active workbook | `workbook_contexts` table keyed by `workbook_id` with cross-workbook disambiguation & sync (`excel_cross_workbook_sync`) | Simultaneously tracks multiple open workbooks within a single cross-app session. |
| **Word Redlining** | Native Tracked Changes & comment drafting | Native **Tracked Changes** (`word_tracked_edit`) preserving heading styles/numbering + inline `word_comment_reply` | Syncs directly with reconciled Excel metrics so Word IC memos never drift from the underlying model. |
| **PowerPoint Deck Authoring** | Branded slide updates & native shapes | Slide Master preservation + native editable tables/KPIs + **≤ 5-bullet density guardrails** + Speaker Notes | Also compiles standalone QA-verified `.pptx` exports via `python-pptx` OpenXML bridge. |
| **Outlook Safety** | Inbox triage & draft replies | Inbox triage + calendar free/busy conflict checks + hard **`draftOnly: true`** guardrail | Architecturally prevents auto-sending emails or meeting invites; every Outlook action is staged as a reviewable draft. |
| **Reusable Workflows / Skills** | Claude Skills / Cowork instructions | Open, Git-versionable **`SKILL.md`** files with YAML frontmatter, slash commands, CRUD API, and built-in protection for governed org skills | Skills live as plain Markdown in `skills/<name>/SKILL.md` — easy to code-review, version in Git, and deploy across teams. |
| **Recurring Model Memory & Team Privacy** | Workspace-level memory controls | `model_memory` keyed by `workbook_fingerprint`; **private-by-default** with explicit owner-managed Team ACLs (`private` vs `team_acl`) | Analysts retain strict ownership of deal memory until they explicitly share it with named collaborators. |
| **Cloud Backend, ZDR & Data Residency** | Managed SaaS / Multi-Cloud | **Gemini Enterprise (`AssistantService.StreamAssist`)** called as the signed-in Google Workspace user (`discoveryengine.assist.readwrite`) + ZDR + GCP IAM/VPC-SC | Calls Gemini Enterprise directly with per-user Google Identity OAuth 2.0 + PKCE (never calls raw model endpoints on behalf of a shared service account). |
| **Deployment & Customization** | Managed SaaS add-in (closed source) | **Open, self-hostable FastAPI + React codebase** with both Unified M365 JSON Manifest and XML manifests | Enterprises can audit every line of code, add custom internal MCP connectors (BigQuery, SharePoint, internal ERPs), and host inside their own cloud perimeter. |

### Summary: Implemented Enterprise Parity Capabilities

All core cross-app, spreadsheet authoring, document redlining, presentation native-object, Graph-backed Outlook, streaming, identity, and governance capabilities are implemented in the current codebase:

- **Cloud & Local Intelligence Providers (Zero Vertex AI):**
  1. **`gemini_enterprise` / `gemini_agent` (`gemini_enterprise.py`):** Calls Discovery Engine `AssistantService.StreamAssist` (`discoveryengine.googleapis.com`) with the signed-in user's Google OAuth token (`google_identity.py`), real-time token streaming (`JsonArrayStream`), `invokedSkills` / `invocationTools` status pills, `connectorAuthErrors` prompts, per-(session, user) `assist_sessions` continuity, and explicit **"Insert into selected cells"** reviewable table/formula actions.
  2. **`gemini_api` (`gemini_agent_engine.py`):** Direct Google AI Studio API-key developer mode with multi-step `google-genai` tool loop offloaded via `asyncio.to_thread`.
  3. **`local_sandbox`:** Opt-in offline demo/CI engine (`GEMINI_AGENT_DEMO_MODE=1` only; live mode never fabricates fallback answers).
- **16 Live Read-Only Office.js & Browser-Side Microsoft Graph Tools (`office_tools.py` + `frontend/src/office/tools.ts`):**
  - **Excel (9 tools):** `list_sheets`, `read_range` (with `getResizedRange` bounding + workbook Named Range resolution), `get_formulas`, `preflight_protection`, `search_workbook` (bounded block scanner), `list_named_ranges_and_tables`, `trace_precedents` (1–3 hops + Named Range resolution), `trace_dependents`, and `read_color_grid` (RGB cell fill extraction for colour-coded schedules).
  - **PowerPoint (1 tool):** `read_slide` (reads any slide `1..N`, shape text, `Table` cell values, and Speaker Notes).
  - **Word (1 tool):** `read_doc_section` (clause search + up to 500 headings).
  - **Outlook (5 tools):** `read_mail_item` + browser-side Microsoft Graph `search_mailbox` (capped at 25), `read_mail_thread`, `find_meeting_times`, and `read_mail_attachments` (`.docx`/`.xlsx`/`.csv`/`.txt` inline extraction; Graph tokens never leave the browser; `Mail.Send` never requested).
- **Full Native Object Authoring & 1-Click Revert:**
  - **Excel (`excelAdapter.ts`):** Unlocked cell updates, `Excel.Range`-resolved Named-Range formula authoring, native Charts (`excel_create_chart`), native PivotTables (`excel_create_pivot`), range formatting (`excel_format_range`), and sheet/row management (`add`, `rename`, `reorder`, `insert_rows`, `delete_rows`) — all backed by persistent/session undo snapshots in `revertExcelAction`.
  - **Word (`wordAdapter.ts`):** Native `Word.ChangeTrackingMode.trackAll` edits (failing closed if `WordApi 1.4` is absent), >255-char passage matching, comment replies/resolution, native table insertion, and `revertWordAction`.
  - **PowerPoint (`powerpointAdapter.ts`):** Selected-slide detection (`getSelectedSlides`), locale-independent placeholder population (`PowerPointApi 1.8`), Slide Master slide creation, native table insertion, Speaker Notes editing, safe slide move/delete (`exportAsBase64`), and `revertPowerPointAction`.
- **5 Authentication Modes & Enterprise Governance (`security.py`, `google_identity.py`, `db.py`):**
  - **Google Identity OAuth 2.0 + PKCE** (Fernet-encrypted tokens at rest), **Microsoft Entra ID RS256 JWKS SSO**, **Bearer Tokens**, **Trusted Header**, and **Local Single-User** (with `enforce_safe_network_bind()` refusing `0.0.0.0` binds).
  - Functional **Zero Data Retention**, OpenXML zip-bomb protection (`100 MiB` / `5,000` entries), WebSocket `Origin` CSWSH defense, untrusted prompt-injection detection (`_has_untrusted_content`), personal vs. org `SKILL.md` isolation, and OpenTelemetry instrumentation (`telemetry.py`).
