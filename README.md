# GeminiAgent for Microsoft 365

**Work across Excel, PowerPoint, Word, and Outlook without the window shuffle — powered by Google Cloud GeminiAgent.**

GeminiAgent for Microsoft 365 is a unified Microsoft Office Add-in suite and cross-app orchestration server built on Google Cloud GeminiAgent. It embeds a single stateful AI assistant into **Excel**, **PowerPoint**, **Word**, and **Outlook** with shared cross-app memory, reviewable human-in-the-loop edits, portable `SKILL.md` workflows, role-based access control, and opt-in demo mode.

It includes an interactive **4-App Browser Simulator** (`GEMINI_AGENT_DEMO_MODE=1`) for zero-credential evaluation alongside a strict live Office mode (`GEMINI_AGENT_DEMO_MODE=0`) that never fabricates answers when a cloud provider is unconfigured or unreachable.

---

## Documentation Suite

| Document | Audience | What You Will Learn |
| :--- | :--- | :--- |
| **[User Guide](docs/USER_GUIDE.md)** | End Users, Analysts, M365 Admins | Quick start, 4-app simulator, sideloading into Excel/Word/PowerPoint/Outlook, cloud provider setup, app-by-app workflows, skills, privacy/ACL controls, and troubleshooting. |
| **[Architecture Guide & Claude Comparison](docs/ARCHITECTURE.md)** | Architects, Engineering Leads, Evaluators | System architecture diagrams, cross-app stateful sync, Office.js bridge, deterministic Excel intelligence, ZDR/ACL security model, and a detailed feature-by-feature comparison to **Claude for Microsoft 365**. |
| **[Implementation Details Guide](docs/IMPLEMENTATION_DETAILS.md)** | Software Engineers, Code Reviewers | Complete module map, REST/WebSocket API reference, SQLite schema, structured JSON action protocol, Office.js adapter internals, OpenXML export pipeline, testing pyramid, and production deployment checklist. |
| **[Excel Enterprise Test Plan](gemini-agent-for-m365/docs/EXCEL_TEST_PLAN.md)** | QA Engineers, Financial Modeling Leads | 15 institutional financial modeling & governance requirements, test fixtures, and automated verification matrices. |

---

## Key Capabilities

- **One Shared Conversation Across All 4 M365 Apps:** Start a sensitivity analysis in Excel, switch to PowerPoint to update the executive deck, redline the Investment Committee memo in Word, and draft a stakeholder email in Outlook — all synced in real time via WebSockets and stateful server memory (`previous_interaction_id`).
- **Reviewable, Non-Destructive Edits by Default:**
  - **Excel:** Highlighted cell diffs, clickable cell citations (`'Assumptions_Scenarios'!E19`), explicit `cells_read` provenance, strict formula preservation, and hard enforcement of password-protected / locked sheets.
  - **Word:** Native **Tracked Changes** preserving document heading styles and numbering, plus inline reviewer comment replies.
  - **PowerPoint:** Slide previews preserving corporate Slide Master layouts, ≤ 5-bullet density guardrails, native editable tables/KPIs, and Speaker Notes.
  - **Outlook:** **Draft-Only** compose safety (`draftOnly: true`) — GeminiAgent never auto-sends emails or meeting invites.
- **Deterministic Excel Intelligence Engine:** Beyond pure LLM reasoning, the backend includes a deterministic `openpyxl`/OpenXML engine for deep formula auditing, circular-reference and VBA inspection, color-coded/shifted template parsing, 200-tab bulk operations, and multi-workbook reconciliation.
- **Portable `SKILL.md` Registry:** Pre-loaded with reusable cross-app slash commands (`/cre-underwriting-audit`, `/cre-ic-memo-redline`, `/cre-steerco-deck`, `/executive-inbox-triage`, `/m365-cross-app-briefing`), plus UI and API support for custom team skills.
- **Honest Demo vs. Live Mode:** Scripted demo responses and placeholder connector notes run **only** when `GEMINI_AGENT_DEMO_MODE=1` is set (`npm run dev`). In live Office mode (`npm run dev:https`), missing credentials or failed cloud calls return an explicit `"No answer generated"` error with zero fabricated edits, provenance, or QA badges.
- **Authentication & Access Control (`security.py`):** Supports **Bearer Token** auth (`GEMINI_AGENT_API_TOKENS=token:user[:admin]`), **Trusted Header** proxy auth (`GEMINI_AGENT_TRUST_USER_HEADER=1`), or **Local Single-User** mode. Enforces admin-only settings/connectors/skills, full 128-bit session IDs, named-collaborator Team ACLs (rejecting `*` wildcards), and ACL checks on export, audit log, and WebSockets.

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
# Edit .env to set GOOGLE_CLOUD_PROJECT (for GeminiAgent / Vertex AI) or GEMINI_API_KEY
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
| **Cross-App Memory** | Shared session across Office apps | Real-time WebSocket `SessionHub` + SQLite shared metrics + Vertex AI stateful `previous_interaction_id` |
| **Excel Safety & Auditing** | Cell citations, formula explanations, step-by-step review | Clickable cell citations + **`cells_read` provenance** + **deterministic `openpyxl` formula/protection/VBA/color-coding engine** + hard block on locked/protected cells |
| **Word Editing** | Inline edits & Tracked Changes | Native **Tracked Changes** + style/numbering preservation + inline comment replies |
| **PowerPoint Editing** | Native slide edits & templates | Slide Master preservation + native editable tables/KPIs + ≤ 5-bullet density guardrails + Speaker Notes |
| **Outlook Safety** | Draft replies & inbox triage | Inbox triage + calendar free/busy conflict checks + strict **Draft-Only** compose (`draftOnly: true`) |
| **Reusable Workflows** | Custom prompts / Cowork skills | Portable, Git-versionable **`SKILL.md`** registry with slash commands + custom team skill CRUD |
| **Cloud & Data Residency** | Anthropic API / AWS Bedrock / Vertex AI / Foundry | **Google Cloud Native** (Vertex AI stateful Interactions API, ADC, ZDR, GCP VPC/IAM) + Gemini API + offline **Local Sandbox** |
| **Privacy & Team Sharing** | Workspace / org controls | **Private-by-default** sessions & recurring model memory with explicit owner-managed Team ACLs + full Audit Log |

For an in-depth architectural and capability comparison, read **[docs/ARCHITECTURE.md](docs/ARCHITECTURE.md)**.

---

## Repository Structure

```text
.
├── README.md                                          # Repository overview & quick start
├── docs/
│   ├── USER_GUIDE.md                                  # End-user & admin guide
│   ├── ARCHITECTURE.md                                # Architecture & Claude M365 comparison
│   └── IMPLEMENTATION_DETAILS.md                      # Developer & code review reference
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

# (Optional) Run live Google Cloud GeminiAgent integration tests
GOOGLE_CLOUD_PROJECT=<your-project> npm run test:live
```
