# GeminiAgent for Microsoft 365

**Work across Excel, PowerPoint, Word, and Outlook without the window shuffle — powered by Google Cloud GeminiAgent.**

GeminiAgent for Microsoft 365 is a unified Microsoft Office Add-in suite and cross-app orchestration server built on Google Cloud GeminiAgent. It embeds a single stateful AI assistant into **Excel**, **PowerPoint**, **Word**, and **Outlook** with shared cross-app memory, reviewable human-in-the-loop edits, portable `SKILL.md` workflows, role-based access control, and opt-in demo mode.

It includes an interactive **4-App Browser Simulator** (`GEMINI_AGENT_DEMO_MODE=1`) for zero-credential evaluation alongside a strict live Office mode (`GEMINI_AGENT_DEMO_MODE=0`) that never fabricates answers when a cloud provider is unconfigured or unreachable.

---

## Documentation Suite

| Document | Audience | What You Will Learn |
| :--- | :--- | :--- |
| **[Product Requirements Document (PRD)](docs/PRD.md)** | Product, Engineering, Security & Executive Reviewers | Authoritative product scope, personas, cross-app & CBRE Advisory use cases (`UC-01`–`13`), Google Identity + Gemini Enterprise `StreamAssist` architecture, functional (`FR-*`) & non-functional (`NFR-*`) requirements, and codebase traceability. |
| **[User Guide](docs/USER_GUIDE.md)** | End Users, Analysts, M365 Admins | Quick start, 4-app simulator, sideloading into Excel/Word/PowerPoint/Outlook, Gemini Enterprise Google Sign-In & cloud provider setup, app-by-app workflows, personal/org skills, ZDR/ACL controls, and troubleshooting. |
| **[Architecture Guide & Claude Comparison](docs/ARCHITECTURE.md)** | Architects, Engineering Leads, Evaluators | System architecture diagrams, SSE + WebSocket live tool loop, Gemini Enterprise `StreamAssist`, Office.js + Microsoft Graph bridge, deterministic Excel intelligence, 5-mode auth & ZDR model, and comparison to **Claude for Microsoft 365**. |
| **[Implementation Details Guide](docs/IMPLEMENTATION_DETAILS.md)** | Software Engineers, Code Reviewers | Complete module map, REST/SSE/WebSocket API reference, SQLite & Fernet schema, 16 live Office.js/Graph tools, 19 structured `ProposedAction` types, OpenXML export pipeline, and production deployment checklist. |
| **[Production Readiness & CBRE Test Plan](docs/PRODUCTION_READINESS_AND_CBRE_TEST_PLAN.md)** | QA, Security, CBRE Advisory Leads | Complete 7-level production readiness test plan (`TC-*`, `NFT-*`, `EV-*`, `RG-*`, `G1`–`G10`) plus CBRE's 15 requirements (`TC-CBRE-01`–`15`) and 7 presenter workflows (`E2E-CBRE-01`–`07`). |
| **[Excel Enterprise Test Plan](gemini-agent-for-m365/docs/EXCEL_TEST_PLAN.md)** | Financial Modeling Leads, Spreadsheet QA | Deep 65-case Excel verification matrix (`Suites A–L`, `PERF-01`–`07`) mapped to CBRE Advisory workflows. |

---

## Key Capabilities

- **One Shared Conversation Across All 4 M365 Apps:** Start an underwriting sensitivity in Excel, switch to PowerPoint to update the executive deck, redline the Investment Committee memo in Word, and stage a stakeholder reply in Outlook — synced in real time via WebSockets, SSE streaming (`/api/chat` & `/chat/stream` + instant **Stop**), and stateful Gemini Enterprise `StreamAssist` sessions (`assist_sessions`).
- **16 Live Office.js & Browser-Side Microsoft Graph Read Tools:** Bounded multi-step tool loop (`MAX_TOOL_STEPS = 12`) executing live inside the active task pane (`list_sheets`, `read_range`, `get_formulas`, `preflight_protection`, `search_workbook`, `list_named_ranges_and_tables`, `trace_precedents`, `trace_dependents`, `read_color_grid`, `read_slide`, `read_doc_section`, `read_mail_item`, `search_mailbox`, `read_mail_thread`, `find_meeting_times`, `read_mail_attachments`).
- **Reviewable, Non-Destructive Edits & 1-Click Revert Across Hosts:**
  - **Excel:** Highlighted cell diffs with per-cell checkboxes, clickable citations (`'Assumptions_Scenarios'!E19`), verified `cells_read` provenance, Named-Range formula authoring, native Charts & PivotTables, formatting, sheet/row operations (`add`, `rename`, `reorder`, `insert_rows`, `delete_rows`), strict sheet/cell protection & inline Data Validation enforcement, and full **Revert** across cells, formulas, formatting, charts, pivots, and sheets.
  - **Word:** Native **Tracked Changes** (`Word.ChangeTrackingMode.trackAll`, refusing untracked body edits if `WordApi 1.4` is absent), >255-char passage matching, native table insertion, reviewer comment replies, and **Revert**.
  - **PowerPoint:** Slide Master placeholder population (`PowerPointApi 1.8`), >15-slide reading (including native `Table` cells and Speaker Notes), native table insertion, slide delete/move, Speaker Notes editing, and **Revert**.
  - **Outlook:** Browser-side Microsoft Graph (`Mail.ReadWrite`, `Calendars.Read` — tokens stay in the browser; `Mail.Send` is never requested) + **Draft-Only** compose safety (`draftOnly: true`).
- **Deterministic Excel Intelligence Engine (`excel_intelligence.py`):** Pairs LLM reasoning with deterministic `openpyxl`/ZIP inspection for sheet/cell protection pre-flight, deep formula/error sweeps, 200-unit RGB colour-coded construction programmes, static `.xlsm` `vbaProject.bin` inspection & 60-plot circular-macro modernisation, 200-tab selective bulk planning, and messy tenancy schedule mapping.
- **Portable Personal & Org `SKILL.md` Registry:** Ships 5 immutable governed skills (`/cre-underwriting-audit`, `/cre-ic-memo-redline`, `/cre-steerco-deck`, `/executive-inbox-triage`, `/m365-cross-app-briefing`), plus per-user **Personal Skills (`scope="personal"`)** for every analyst and admin-governed **Org Skills (`scope="org"`)**.
- **5 Enterprise Authentication Modes & True ZDR (`security.py`, `google_identity.py`, `db.py`):** Supports **Google Identity OAuth 2.0 + PKCE** (calling **Gemini Enterprise `StreamAssist`** as the signed-in Google Workspace user), **Microsoft Entra ID RS256 JWKS SSO**, **Bearer Tokens**, **Trusted Header**, and **Local Single-User** (with non-loopback bind refusal), plus functional **Zero Data Retention** (`zero_data_retention: true` purges SQLite content & skips persistence), WebSocket `Origin` validation, OpenXML zip-bomb protection, and untrusted prompt-injection warnings.

---

## Quick Start (60 Seconds)

### Prerequisites
- **Python 3.11+** and [`uv`](https://docs.astral.sh/uv/)
- **Node.js 18+** and `npm`

### 1. Install Dependencies

```bash
cd gemini-agent-for-m365
(cd backend && uv sync)
(cd frontend && npm install)
```

### 2. Launch the Backend + 4-App Interactive Simulator

```bash
npm run dev
```

Open **http://127.0.0.1:5173/** in your browser to explore the interactive 4-app workbench (pre-loaded with the sample `.xlsm` financial model and `.pptx` deck), or open **http://127.0.0.1:5173/taskpane.html?host=excel** to preview the standalone Office taskpane.

### 3. (Optional) Connect Google Cloud GeminiAgent or Gemini API

Copy `gemini-agent-for-m365/.env.example` to `gemini-agent-for-m365/.env` and set your credentials, **or** click the **Settings (⚙)** icon inside the taskpane UI:

```bash
cp gemini-agent-for-m365/.env.example gemini-agent-for-m365/.env
# Edit .env to set GOOGLE_CLOUD_PROJECT + DISCOVERY_ENGINE_ID (+ Google OAuth client for StreamAssist)
```

### 4. (Optional) Sideload into Live Microsoft Excel / Word / PowerPoint / Outlook

```bash
# macOS Desktop Excel one-command TLS + manifest sideload
npm run setup:macos-excel

# Start HTTPS taskpane server (https://localhost:3000/taskpane.html)
npm run dev:https
```

See the **[User Guide](docs/USER_GUIDE.md)** for full Windows, macOS, Office for the Web, and M365 Admin Center deployment instructions.

---

## At a Glance: GeminiAgent vs. Claude for Microsoft 365

| Dimension | Claude for Microsoft 365 | GeminiAgent for Microsoft 365 |
| :--- | :--- | :--- |
| **Supported M365 Apps** | Excel, PowerPoint, Word, Outlook (beta/staged) | Unified Office.js add-in for **Excel, PowerPoint, Word, & Outlook** + 4-App Browser Simulator |
| **Cross-App Memory** | Shared session across Office apps | Real-time WebSocket `SessionHub` + SQLite shared metrics + Gemini Enterprise `StreamAssist` `sessionInfo.session` |
| **Excel Safety & Auditing** | Cell citations, formula explanations, step-by-step review | Clickable cell citations + **`cells_read` provenance** + **deterministic `openpyxl` formula/protection/VBA/color-coding engine** + hard block on locked/protected cells |
| **Word Editing** | Inline edits & Tracked Changes | Native **Tracked Changes** + style/numbering preservation + inline comment replies |
| **PowerPoint Editing** | Native slide edits & templates | Slide Master preservation + native editable tables/KPIs + ≤ 5-bullet density guardrails + Speaker Notes |
| **Outlook Safety** | Draft replies & inbox triage | Inbox triage + calendar free/busy conflict checks + strict **Draft-Only** compose (`draftOnly: true`) |
| **Reusable Workflows** | Custom prompts / Cowork skills | Portable, Git-versionable **`SKILL.md`** registry with slash commands + custom team skill CRUD |
| **Cloud & Data Residency** | Managed SaaS / Multi-Cloud | **Gemini Enterprise (`AssistantService.StreamAssist`)** called as the signed-in Google Workspace user (`discoveryengine.assist.readwrite`) + ZDR + offline **Local Sandbox** |
| **Privacy & Team Sharing** | Workspace / org controls | **Private-by-default** sessions & recurring model memory with explicit owner-managed Team ACLs + full Audit Log |

For an in-depth architectural and capability comparison, read **[docs/ARCHITECTURE.md](docs/ARCHITECTURE.md)**.

---

## Repository Structure

```text
.
├── README.md                                          # Repository overview & quick start
├── docs/
│   ├── PRD.md                                         # Product Requirements Document (FR/NFR & CBRE scope)
│   ├── USER_GUIDE.md                                  # End-user & admin guide
│   ├── ARCHITECTURE.md                                # Architecture & Claude M365 comparison
│   ├── IMPLEMENTATION_DETAILS.md                      # Developer & code review reference
│   └── PRODUCTION_READINESS_AND_CBRE_TEST_PLAN.md     # 7-level production readiness & CBRE test plan
├── CBRE_Institutional_CRE_Underwriting_Model.xlsm     # Sample institutional Excel model
├── CBRE_Claude_to_GeminiAgent_Capability_Mapping.pptx # Sample executive capability deck
└── gemini-agent-for-m365/                             # Application root
    ├── .env.example                                   # Environment variable template
    ├── package.json                                   # Workspace scripts (dev, build, test)
    ├── start.sh                                       # Dual-service launcher (HTTP / HTTPS)
    ├── backend/                                       # Python FastAPI orchestration & Excel engine
    │   ├── app/                                       # API, DB, GeminiAgent engine, Excel intelligence
    │   └── tests/                                     # Pytest unit, Excel suite & live cloud tests
    ├── frontend/                                      # React + TypeScript + Vite Office Add-in
    │   ├── src/                                       # Sidebar, modals, Office.js adapters, 4-app simulator
    │   └── e2e/                                       # Playwright E2E specs & walkthrough scripts
    ├── manifests/                                     # Unified JSON & XML Office Add-in manifests
    ├── scripts/                                       # macOS TLS & Excel sideload automation
    ├── skills/                                        # Portable SKILL.md workflow definitions
    └── docs/                                          # Excel test plan & walkthrough recordings
```

---

## Verification & Testing

```bash
cd gemini-agent-for-m365

# Run backend unit & 15-requirement Excel intelligence test suites
npm run test:backend

# Type-check and build the production frontend bundle
npm run typecheck
npm run build:frontend

# Run Playwright E2E UI & Office.js adapter tests
npm run test:e2e

# Build production M365 Admin Center manifests (zero localhost URLs)
GEMINI_AGENT_PUBLIC_URL=https://m365.example.com npm run build:manifests

# (Optional) Run live Google Cloud GeminiAgent integration tests
GOOGLE_CLOUD_PROJECT=<your-project> npm run test:live
```
