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

    subgraph Cloud["Cloud & Local Intelligence Providers"]
        GA["Google Cloud GeminiAgent<br/>Vertex AI v1beta1 Interactions API"]
        VAI["Google Cloud Vertex AI<br/>(ADC · Zero Data Retention)"]
        GAPI["Google Gemini API<br/>(Direct API Key)"]
        LSB["Local Sandbox Engine<br/>(Offline Deterministic)"]
    end

    XL & PPT & WD & OL --> BR --> SB --> API
    API <-->|"HTTPS REST + WebSocket"| MAIN
    MAIN --> ENG
    MAIN --> DB
    MAIN --> SKL
    MAIN --> CON
    MAIN --> EXP
    ENG --> XLI
    ENG --> SKL
    ENG --> CON
    ENG -->|"Primary / Configurable"| GA & VAI & GAPI
    ENG -->|"Offline / Graceful Fallback"| LSB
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
    participant API as FastAPI + SessionHub
    participant ENG as GeminiAgent Engine
    participant VAI as Vertex AI Interactions API
    participant PPT as PowerPoint Taskpane

    U->>XL: "Run +25 bps Exit Cap stress test"
    XL->>XL: Capture live workbook snapshot via Office.js
    XL->>API: POST /api/sessions/{id}/chat (context + prompt)
    API->>ENG: run_gemini_agent_turn(...)
    ENG->>VAI: POST /v1beta1/.../interactions (store=true, previous_interaction_id)
    VAI-->>ENG: Structured JSON (content, citations, cells_read, actions, metrics)
    ENG->>API: Persist messages + new interaction_id in SQLite
    API-->>XL: ChatResponse (ActionReviewCard: Highlighted Cell Diffs)
    API--)PPT: WS broadcast: new_messages + shared_metrics
    U->>XL: Click "Apply" on ActionReviewCard
    XL->>XL: Write unlocked input cell E19 + highlight #FEF3C7
    XL->>API: POST /api/sessions/{id}/actions/{action_id}/status (applied)
    API->>API: Update shared_metrics + append audit_log
    API--)PPT: WS broadcast: action_status + updated shared_metrics
    Note over PPT: PowerPoint sidebar immediately sees<br/>updated Exit Cap, DSCR, and Levered IRR
```

### Why Two Layers of Memory?

1. **Application-Level Structured Memory (SQLite):** Stores `shared_metrics`, per-app `context_snapshots`, multi-workbook `workbook_contexts`, uploaded `documents`, and cross-period `model_memory` keyed by `workbook_fingerprint`. This ensures deterministic numbers are always available to every app and never drift.
2. **Model-Level Stateful Memory (`previous_interaction_id`):** When running on the Vertex AI `v1beta1` Interactions API (`store: true`), GeminiAgent chains `previous_interaction_id` across turns and across Office apps, preserving nuanced reasoning context without re-sending the entire transcript on every turn. If an interaction ID expires (`400`/`404`), the engine transparently retries fresh without failing the user's turn.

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

## 6. Cloud Intelligence Abstraction & Fallback Pipeline

`backend/app/gemini_agent_engine.py` decouples the Office Add-in from any single model endpoint:

1. **`gemini_agent` (Vertex AI Stateful Interactions API):** Calls `https://{host}/v1beta1/projects/{project}/locations/{location}/interactions` using GCP OAuth2 tokens resolved via Application Default Credentials (ADC) with fallback to `gcloud auth print-access-token`. Supports `store: true` and `previous_interaction_id` chaining.
2. **`vertex_ai` (Google Cloud Vertex AI SDK):** Uses `google-genai` (`genai.Client(vertexai=True, ...)`) with ADC and Zero Data Retention.
3. **`gemini_api` (Direct Gemini API):** Uses `google-genai` with a user-supplied API key (stored locally, masked as `AIza••••••••XXXX` on read).
4. **`local_sandbox` (Offline Deterministic Engine):** Executes structured domain workflows, formula audits, and cross-app action generation locally with zero network calls. Also acts as a **graceful fallback** if a cloud provider is unconfigured or temporarily unreachable, annotating `provider_used` transparently so the user always knows which engine answered.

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
| **Cross-App Continuity** | Shared context across supported Office apps | Real-time WebSocket `SessionHub` + SQLite `shared_metrics` + Vertex AI `previous_interaction_id` | Combines deterministic structured metric sync with server-side stateful LLM memory across all 4 apps simultaneously. |
| **Excel Formula Preservation & Citations** | Inline cell citations and formula explanations | Clickable cell citations (`'Sheet'!Addr`) + explicit **`cells_read` provenance** + highlighted cell diffs (`#FEF3C7`) with 1-click **Revert** | Every turn explicitly audits which cells were read as evidence (`cells_read`) before proposing any edit. |
| **Password-Protected & Locked Sheets** | Relies on LLM prompt compliance & Office.js runtime errors | Deterministic pre-flight `inspect_workbook_protection()` + explicit `blockedEdits` payload | Hard-blocks locked formula edits, never requests sheet passwords, and validates against Excel Data Validation lists. |
| **Large / Complex Excel Models (200+ Tabs, Color-Coding, VBA)** | Context-window & Office.js batching limits | Dedicated `excel_intelligence.py`: 200-tab selective bulk planner, RGB/theme color-coded programme parser, static `.xlsm` VBA inspector | Offloads structural/visual/VBA inspection to deterministic Python (`openpyxl`/ZIP XML) so the LLM reasons over exact facts rather than truncated cell dumps. |
| **Multi-Workbook Workflows** | Primarily scoped to active workbook | `workbook_contexts` table keyed by `workbook_id` with cross-workbook disambiguation & sync (`excel_cross_workbook_sync`) | Simultaneously tracks multiple open workbooks within a single cross-app session. |
| **Word Redlining** | Native Tracked Changes & comment drafting | Native **Tracked Changes** (`word_tracked_edit`) preserving heading styles/numbering + inline `word_comment_reply` | Syncs directly with reconciled Excel metrics so Word IC memos never drift from the underlying model. |
| **PowerPoint Deck Authoring** | Branded slide updates & native shapes | Slide Master preservation + native editable tables/KPIs + **≤ 5-bullet density guardrails** + Speaker Notes | Also compiles standalone QA-verified `.pptx` exports via `python-pptx` OpenXML bridge. |
| **Outlook Safety** | Inbox triage & draft replies | Inbox triage + calendar free/busy conflict checks + hard **`draftOnly: true`** guardrail | Architecturally prevents auto-sending emails or meeting invites; every Outlook action is staged as a reviewable draft. |
| **Reusable Workflows / Skills** | Claude Skills / Cowork instructions | Open, Git-versionable **`SKILL.md`** files with YAML frontmatter, slash commands, CRUD API, and built-in protection for governed org skills | Skills live as plain Markdown in `skills/<name>/SKILL.md` — easy to code-review, version in Git, and deploy across teams. |
| **Recurring Model Memory & Team Privacy** | Workspace-level memory controls | `model_memory` keyed by `workbook_fingerprint`; **private-by-default** with explicit owner-managed Team ACLs (`private` vs `team_acl`) | Analysts retain strict ownership of deal memory until they explicitly share it with named collaborators. |
| **Cloud Backend, ZDR & Data Residency** | Anthropic API / AWS Bedrock / Vertex AI / Azure Foundry | **Google Cloud Native** (Vertex AI stateful Interactions API, ADC, ZDR, GCP VPC/IAM) + Gemini API + offline **Local Sandbox** | Organizations standardized on Google Cloud keep all inference, IAM, VPC Service Controls, and billing inside their own GCP project. |
| **Deployment & Customization** | Managed SaaS add-in (closed source) | **Open, self-hostable FastAPI + React codebase** with both Unified M365 JSON Manifest and XML manifests | Enterprises can audit every line of code, add custom internal MCP connectors (BigQuery, SharePoint, internal ERPs), and host inside their own cloud perimeter. |

### Summary: Current Capabilities vs. Roadmap to Full Parity

**Implemented today:**
- Unified cross-app WebSocket + SQLite state hub and Vertex AI `v1beta1` stateful Interactions API (`previous_interaction_id`).
- Bounded live document context reading across Excel (selection + used-range grids/formulas), Word (body text + comments), PowerPoint (slide shape text), and Outlook (active email body/metadata), plus `pypdf` PDF extraction and prompt-ranked document chunk retrieval.
- Batched, protection-aware Office.js Excel edits with persistent undo backups; Word Tracked Changes with automatic mode restoration and ID/content comment matching; PowerPoint Slide Master layout/placeholder updates; and strict Draft-Only Outlook compose with payload timestamp parsing.
- Opt-in demo mode (`GEMINI_AGENT_DEMO_MODE`), explicit cloud error reporting (zero silent fallback), honest `cells_read` & QA badges, bearer-token / trusted-header / local-single-user auth (`security.py`), admin-only config/skills, and ACL-enforced exports, audit logs, and WebSockets.

**Remaining roadmap items for full enterprise parity with Claude for Microsoft 365:**
- **Multi-step Gemini function-calling loop** exposing live Office.js read tools (`read_range`, `list_sheets`, `get_formulas`, `read_slide`, `read_doc_section`) for arbitrary on-demand queries on very large workbooks.
- **Microsoft Entra ID SSO** (`WebApplicationInfo` in Office manifests + `Office.auth.getAccessToken()` JWT verification) replacing static bearer tokens.
- **Live external connector clients** (Microsoft Graph OBO for Mail/Calendar/SharePoint and BigQuery MCP/client) replacing `needs_config` placeholder connectors.
- **Native PowerPoint chart/table creation** and Excel pivot/conditional-formatting authoring via Office.js.
