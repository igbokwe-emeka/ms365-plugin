# GeminiAgent for Microsoft 365 — Comprehensive User Guide

This guide walks end users, analysts, and Microsoft 365 administrators through installing, configuring, and using **GeminiAgent for Microsoft 365** across **Excel**, **PowerPoint**, **Word**, and **Outlook** — both in the built-in **4-App Browser Simulator** and inside live **Microsoft 365 Desktop & Web** applications.

---

## Table of Contents

1. [Overview & Core Concepts](#1-overview--core-concepts)
2. [Installation & Quick Start](#2-installation--quick-start)
3. [Configuring AI Providers](#3-configuring-ai-providers)
4. [Running in Live Microsoft 365 (Sideloading & Admin Deployment)](#4-running-in-live-microsoft-365-sideloading--admin-deployment)
5. [App-by-App Workflows](#5-app-by-app-workflows)
   - [Excel: Underwriting, Formula Auditing & Protected Sheets](#51-excel-underwriting-formula-auditing--protected-sheets)
   - [PowerPoint: Branded Slide Creation & Excel Sync](#52-powerpoint-branded-slide-creation--excel-sync)
   - [Word: Native Tracked Changes & Comment Replies](#53-word-native-tracked-changes--comment-replies)
   - [Outlook: Inbox Triage & Draft-Only Compose Safety](#54-outlook-inbox-triage--draft-only-compose-safety)
6. [Cross-App Workflows & Shared Document Uploads](#6-cross-app-workflows--shared-document-uploads)
7. [Using & Creating Reusable Skills (`SKILL.md`)](#7-using--creating-reusable-skills-skillmd)
8. [Enterprise Connectors & Grounding](#8-enterprise-connectors--grounding)
9. [Execution Modes, Privacy, Team ACLs & Audit Log](#9-execution-modes-privacy-team-acls--audit-log)
10. [Exporting QA-Verified Deliverables](#10-exporting-qa-verified-deliverables)
11. [Troubleshooting & FAQ](#11-troubleshooting--faq)

---

## 1. Overview & Core Concepts

**GeminiAgent for Microsoft 365** embeds a single, stateful AI sidebar across Excel, PowerPoint, Word, and Outlook. Rather than copying data between chat windows and Office apps, you work in one continuous session:

- **Unified Cross-App Session:** A single session ID (`default-deal-session` or any newly created thread) links all open Office taskpanes over WebSockets. Metrics updated in Excel immediately appear in PowerPoint, Word, and Outlook.
- **Human-in-the-Loop Action Cards:** GeminiAgent never silently overwrites critical spreadsheets, memos, decks, or sends emails without your review. Every proposed change renders as an **Action Review Card** with an explicit badge (`Highlighted Cell Diffs`, `Native Tracked Changes`, `Slide Master Preview`, `Draft Only — Never Auto-Sent`) and **Apply / Revert / Dismiss** controls.
- **Zero-Credential Sandbox vs. Live Gemini Enterprise:** Out of the box (`npm run dev`), GeminiAgent runs on the deterministic **Local Sandbox Engine** so you can evaluate every workflow offline. In live cloud mode, the add-in signs users in with **Google Identity OAuth 2.0** (`Office.context.ui.displayDialogAsync`) and calls your **Gemini Enterprise** agent via `AssistantService.StreamAssist` (`discoveryengine.googleapis.com`) — never calling Vertex AI.

---

## 2. Installation & Quick Start

### Prerequisites

| Requirement | Minimum Version | Notes |
| :--- | :--- | :--- |
| **Python** | 3.11+ | Managed automatically via `uv` |
| **`uv`** | Latest | Install from [docs.astral.sh/uv](https://docs.astral.sh/uv/) |
| **Node.js & npm** | Node 18+ | Required for the React/Vite Office Add-in frontend |
| **Gemini Enterprise + Google OAuth Client** *(for cloud)* | Latest | Web application OAuth 2.0 Client ID (`Internal` consent, scope `discoveryengine.assist.readwrite`) |

### Step 1: Clone & Install Dependencies

```bash
git clone https://github.com/<your-org>/ms365-plugin.git
cd ms365-plugin/gemini-agent-for-m365

# Install Python backend dependencies
(cd backend && uv sync)

# Install React/TypeScript frontend dependencies
(cd frontend && npm install)
```

### Step 2: Launch the Interactive 4-App Simulator

```bash
npm run dev
```

This starts:
- **FastAPI Backend API:** `http://127.0.0.1:8787` (Health check: `http://127.0.0.1:8787/api/health`)
- **Interactive 4-App Workbench Simulator:** `http://127.0.0.1:5173/`
- **Standalone Office Taskpane Preview:** `http://127.0.0.1:5173/taskpane.html?host=excel`

Open **`http://127.0.0.1:5173/`** in Chrome, Edge, or Safari. Use the top app switcher (**Excel · PowerPoint · Word · Outlook**) to see the live workspace model (`CBRE_Institutional_CRE_Underwriting_Model.xlsm`), presentation deck (`CBRE_Claude_to_GeminiAgent_Capability_Mapping.pptx`), synchronized IC Memo, and Outlook Inbox side-by-side with the GeminiAgent taskpane.

---

## 3. Configuring AI Providers

You can configure your AI backend either via **environment variables** (`gemini-agent-for-m365/.env`) or interactively via the **Settings (⚙)** icon in the sidebar.

### Option A: Environment File (Recommended for Teams & CI)

```bash
cp .env.example .env
```

Key variables in `.env`:

| Variable | Description | Example |
| :--- | :--- | :--- |
| `GEMINI_AGENT_PROVIDER` | Active engine: `gemini_enterprise` (`gemini_agent` alias), `gemini_api`, or `local_sandbox` | `gemini_enterprise` |
| `GOOGLE_CLOUD_PROJECT` | Google Cloud Project ID hosting the Gemini Enterprise engine | `my-enterprise-gcp-project` |
| `GOOGLE_CLOUD_PROJECT_NUMBER` | Optional GCP Project Number sent in `X-Goog-User-Project` | `123456789012` |
| `DISCOVERY_ENGINE_ID` | Gemini Enterprise app (engine) ID (`AssistantService.StreamAssist`) | `my-gemini-enterprise-app` |
| `DISCOVERY_LOCATION` | Gemini Enterprise location (`global`, `us`, or `eu`) | `global` |
| `GEMINI_ENTERPRISE_AGENT_ID` | Custom Gemini Agent ID inside Gemini Enterprise (`agentsSpec`) | *(optional)* |
| `GEMINI_AGENT_GOOGLE_CLIENT_ID` / `SECRET` | Google OAuth 2.0 Web client (`Internal` consent, `discoveryengine.assist.readwrite`) | *(required for Google Sign-In)* |
| `GEMINI_AGENT_PUBLIC_BASE_URL` | Public HTTPS origin serving the taskpane & `/auth/callback` | `https://localhost:3000` |
| `GEMINI_AGENT_GOOGLE_REDIRECT_URI` | Optional explicit OAuth redirect URI override (`/auth/callback` or `/api/auth/google/callback`) | *(optional)* |
| `GEMINI_AGENT_TOKEN_ENC_KEY` | Fernet encryption key for server-side Google OAuth tokens at rest | *(required w/ Google OAuth)* |
| `GEMINI_API_KEY` | Google AI Studio API key (used only in developer `gemini_api` mode) | `AIza...` |
| `GEMINI_AGENT_ZERO_DATA_RETENTION` | Ephemeral mode (`1` skips SQLite content & `assist_sessions` writes) | `0` |
| `GEMINI_AGENT_BACKEND_PORT` | Port for the FastAPI server (auto-forwarded by Vite proxy) | `8787` |
| `GEMINI_AGENT_CORS_ORIGINS` | Comma-separated allowed HTTP/WS origins | `https://localhost:3000` |

> **Automatic Provider Detection:** If `GEMINI_AGENT_PROVIDER` is not explicitly set, GeminiAgent selects `gemini_enterprise` when `GOOGLE_CLOUD_PROJECT` and `DISCOVERY_ENGINE_ID` are set, `gemini_api` when `GEMINI_API_KEY` is present, and `local_sandbox` otherwise.

### Option B: Interactive Settings Modal

1. Click the **Settings (⚙)** icon in the top-right corner of the GeminiAgent sidebar.
2. Under **Cloud Backend**, select your provider:
   - **Gemini Enterprise Agent (`AssistantService.StreamAssist`):** Calls `https://{location-}discoveryengine.googleapis.com/v1/.../assistants/default_assistant:streamAssist` directly as the signed-in Google Workspace user (via `Office.context.ui.displayDialogAsync` OAuth 2.0 + PKCE) with real-time SSE token streaming, `sessionInfo.session` multi-turn memory, `invokedSkills` / `invocationTools` pills, `connectorAuthErrors` prompts, and explicit **"Insert into selected cells"** reviewable actions.
   - **Google Gemini API (Developer Mode):** Uses a direct Google AI Studio API key (masked as `AIza••••••••XXXX` in all API responses).
   - **Local Sandbox Engine:** Deterministic offline engine (`GEMINI_AGENT_DEMO_MODE=1`) for instant demos and CI testing.
3. Click **Save Cloud Configuration**.

---

## 4. Running in Live Microsoft 365 (Sideloading & Admin Deployment)

Microsoft Office Add-ins require **HTTPS** (`https://localhost:3000/taskpane.html` for local development, or your organization's HTTPS domain in production).

### macOS Desktop Excel (One-Command Sideload)

```bash
cd gemini-agent-for-m365

# 1. Generate a locally trusted TLS certificate and copy the manifest into Excel's wef folder
npm run setup:macos-excel

# 2. Start the backend + HTTPS taskpane server on https://localhost:3000
npm run dev:https
```

Then open **Microsoft Excel for Mac** → **Home** or **Insert** tab → **Add-ins** → **My Add-ins** → **GeminiAgent**.

### Excel, Word, or PowerPoint for the Web

1. Start the HTTPS server: `npm run dev:https` (ensure your browser trusts `https://localhost:3000`).
2. Open any workbook/document/deck in **Office for the Web**.
3. Go to **Home** → **Add-ins** → **More Add-ins** → **My Add-ins** → **Upload My Add-in**.
4. Upload `gemini-agent-for-m365/manifests/manifest-excel-word-ppt.xml` (also downloadable directly from the **Settings → Install in Microsoft 365** tab).

### Outlook (Desktop & Web)

1. Open **Outlook on the Web** → **Get Add-ins** → **My Add-ins** → **Custom Addins** → **Add from file...**.
2. Upload `gemini-agent-for-m365/manifests/manifest-outlook.xml`.

### Enterprise-Wide Deployment (Microsoft 365 Admin Center)

1. Host the built frontend (`frontend/dist`) and FastAPI backend behind your corporate HTTPS domain (e.g., `https://gemini-agent.yourcompany.com`).
2. Generate zero-localhost production manifests with one command:
   ```bash
   GEMINI_AGENT_PUBLIC_URL=https://gemini-agent.yourcompany.com npm run build:manifests
   ```
3. Upload `manifests/dist/unified-manifest.json` in **Microsoft 365 Admin Center → Settings → Integrated Apps** to deploy GeminiAgent simultaneously to Excel, Word, PowerPoint, and Outlook for selected Entra ID groups or the entire organization.

---

## 5. App-by-App Workflows

### 5.1 Excel: Underwriting, Formula Auditing & Protected Sheets

GeminiAgent connects to Excel via `Excel.run` (Office.js) and pairs LLM reasoning with a deterministic `openpyxl` verification engine:

- **Scenario & Stress Testing (Formula-Preserving):**
  - *Prompt:* `"Run a +25 bps Exit Cap stress test on Assumptions_Scenarios and preserve every live formula."`
  - *Result:* GeminiAgent identifies input cell `E19` (never touching formula cells), computes the DSCR / Levered IRR / Equity Multiple impact, shows clickable citations (`'Assumptions_Scenarios'!E19`) and `cells_read` provenance, and presents a **Highlighted Cell Diff** card. Clicking **Apply** writes the value and highlights changed cells in soft amber (`#FEF3C7`); clicking **Revert** restores prior values.
- **Deep Formula Audit & Error Sweeps:**
  - *Prompt:* `"/cre-underwriting-audit Audit all tabs for #REF!, #DIV/0!, hardcoded overrides, and circular references."`
  - *Result:* Reports exact cell coordinates, broken formulas, silent anomalies, and monthly variance bridges.
- **Password-Protected Sheet Guardrail:**
  - If you ask GeminiAgent to edit a locked formula cell on a password-protected sheet, it **blocks the edit** (`blockedEdits`), never asks for or attempts to crack the sheet password, and suggests only unlocked input cells.
- **Multi-Workbook Reconciliation & Large Models:**
  - Register multiple open workbooks in the same session, disambiguate sheets by `workbook_id`, parse color-coded development programmes, inspect `.xlsm` VBA projects without executing macros, and plan selective bulk edits across 100+ tabs.

### 5.2 PowerPoint: Branded Slide Creation & Excel Sync

- *Prompt:* `"/cre-steerco-deck Update Slide 3 with the latest Excel stress-test metrics and add speaker notes."`
- *Result:* GeminiAgent pulls the reconciled metrics directly from the Excel session, preserves your corporate Slide Master layout, enforces executive density guardrails (**≤ 5 bullets**, clean KPI cards, native editable tables), and generates presenter **Speaker Notes**. Review the preview card before applying to the live deck.

### 5.3 Word: Native Tracked Changes & Comment Replies

- *Prompt:* `"/cre-ic-memo-redline Update Section 2.1 of the IC Memo to reflect the +25 bps Exit Cap sensitivity and reply to Elena's DSCR comment."`
- *Result:* Proposes a **`word_tracked_edit`** applied using native Word **Tracked Changes** (preserving heading styles and section numbering) plus a **`word_comment_reply`** anchored directly to the reviewer's comment thread.

### 5.4 Outlook: Inbox Triage & Draft-Only Compose Safety

- *Prompt:* `"/executive-inbox-triage Triage unread deal emails, check calendar conflicts for the IC review, and draft a reply to Elena."`
- *Result:* Summarizes priority emails, checks attendee free/busy windows, and stages a **`outlook_draft_reply`** or **`outlook_schedule_meeting`** card marked **`Draft Only — Never Auto-Sent`**. Applying the card opens or saves a draft in Outlook — you remain 100% in control of clicking **Send**.

---

## 6. Cross-App Workflows & Shared Document Uploads

- **Drag-and-Drop Document Sharing:** Click the paperclip icon in any app's sidebar to upload `.pdf`, `.docx`, `.xlsx`, `.xlsm`, `.pptx`, `.eml`, `.csv`, `.txt`, or `.md` files (up to 25 MB). GeminiAgent extracts structured text and shares it immediately across all four Office apps in the active session.
- **Real-Time Multi-Pane Sync:** Every chat turn, uploaded document, context snapshot, and applied edit broadcasts over `/ws/session/{session_id}` so sidebars open in Excel, Word, PowerPoint, and Outlook stay synchronized in real time.

---

## 7. Using & Creating Reusable Skills (`SKILL.md`)

GeminiAgent supports portable, Git-versionable **`SKILL.md`** playbooks invoked via slash commands.

### Built-In Governed Skills

| Slash Command | Supported Apps | Purpose |
| :--- | :--- | :--- |
| `/cre-underwriting-audit` | Excel | Deep institutional underwriting formula audit, DSCR/LTV covenant checks, and stress testing |
| `/cre-ic-memo-redline` | Word, Excel | Redline Investment Committee memos with native Tracked Changes synced to Excel metrics |
| `/cre-steerco-deck` | PowerPoint, Excel | Build or refresh executive Steering Committee slides with Slide Master & density guardrails |
| `/executive-inbox-triage` | Outlook | Prioritize executive inbox threads, detect calendar conflicts, and draft safe responses |
| `/m365-cross-app-briefing` | Excel, PowerPoint, Word, Outlook | Synthesize a unified cross-app executive briefing across all active documents and emails |

### Creating Personal & Organization Skills

1. Click **Save Skill** directly on any prompt bubble in chat (saves a **Personal Skill** in one click), or open **Skills → Save Workflow as Skill**.
2. Choose a **Skill Scope**:
   - **Personal Skill (`scope: "personal"`, default):** Stored per-user in SQLite (`user_skills`) and visible only to you — **no administrator rights required**.
   - **Organization Skill (`scope: "org"`):** Written to `gemini-agent-for-m365/skills/<slug>/SKILL.md` for all users — **requires administrator rights**.
3. Custom skills can be updated or deleted at any time; built-in governed skills are protected against overwrite or deletion (`HTTP 403`).

---

## 8. Enterprise Connectors & Grounding

Toggle grounding connectors from the sidebar (admin-managed) or use **Connect Microsoft Graph** under **Settings → Install in Microsoft 365**:

- **Microsoft Graph (Browser-Side Mail & Calendar):** Signs in via Entra ID (`VITE_ENTRA_CLIENT_ID`) directly inside the task pane using least-privilege scopes (`Mail.ReadWrite`, `Calendars.Read`, `User.Read` — **never** `Mail.Send`). Graph tokens stay in the browser and never touch the backend.
- **Gemini Enterprise Connectors:** When using the `gemini_enterprise` provider, `StreamAssist` queries all enterprise data stores authorized by the signed-in Google Workspace user.
- **External MCP Connectors:** Toggleable grounding slots (`m365_graph_mcp`, `bigquery_cre_mcp`, `notebooklm_enterprise`) report `needs_config` honestly in live mode unless live endpoints are configured.

---

## 9. Execution Modes, Privacy, Team ACLs & Audit Log

- **Step-by-Step vs. Automatic Mode:**
  - **Step-by-Step (Default):** Every action pauses for explicit human approval (with per-cell checkboxes in Excel).
  - **Automatic Mode:** Auto-applies `≤ 10` unlocked Excel input updates or read-only audit highlights **only** when grounded in live reads and free of untrusted external text. Formula writes, structural ops, protected cells, Word/PPT/Outlook actions, and turns containing untrusted external content always pause for manual review.
- **Private-by-Default Sessions, Document Deletion & Team ACL Sharing:**
  - Every session and recurring `model_memory` entry defaults to `private` (owner-only).
  - Uploaded session documents can be removed individually (`×` button on document chips / `DELETE /api/sessions/{id}/documents/{doc_id}`) or cleared in bulk.
  - Only the session owner can share a session (`PUT /api/sessions/{id}/sharing`) with **explicitly named** collaborator IDs/emails (`*` wildcards are rejected with `HTTP 422`).
- **True Zero Data Retention (ZDR), Admin Policy & Audit Log:**
  - By default (`zero_data_retention: false`), sessions retain history for `retention_days` (default `30` days, configurable in **Settings → Admin Policy**).
  - Toggling **`zero_data_retention: true`** immediately purges stored SQLite content (`messages`, `context_snapshots`, `workbook_contexts`, `documents`, `assist_sessions`), and skips SQLite content and `assist_sessions` writes on subsequent turns.
  - Admins can also toggle feature gates (`allow_uploads`, `allow_automatic_mode`, `allow_skill_authoring`, `allow_cross_app`, `allow_feedback`) in **Settings → Admin Policy**.

---

## 10. Exporting QA-Verified Deliverables

From the sidebar or API (`POST /api/export/{xlsx|docx|pptx}`), you can compile and download standalone, QA-verified Office files:
- **`.xlsx`**: Executive summary workbook with live Excel formulas (`=C5/C4`, `=C10-1.30`, etc.) and formatted headers.
- **`.docx`**: Formatted Word memo preserving tracked-change annotations and reviewer comment threads.
- **`.pptx`**: Widescreen 16:9 executive deck with KPI cards, ≤ 5-bullet blocks, native editable tables, and Speaker Notes.

---

## 11. Troubleshooting & FAQ

- **Backend won't start / port 8787 in use:** Set `GEMINI_AGENT_BACKEND_PORT=8899` — both `start.sh` and `frontend/vite.config.ts` read `GEMINI_AGENT_BACKEND_PORT` automatically.
- **"No answer generated" in live Office mode (`npm run dev:https`):** Live Office mode (`GEMINI_AGENT_DEMO_MODE=0`) never fabricates scripted answers when a cloud provider is unconfigured or unreachable. Set `GOOGLE_CLOUD_PROJECT` (and run `gcloud auth application-default login`), configure `DISCOVERY_ENGINE_ID` + Google Sign-In, or set `GEMINI_API_KEY`.
- **"Refusing to bind in unauthenticated local single-user mode":** Binding Uvicorn to `0.0.0.0` requires configuring authentication (`GEMINI_AGENT_GOOGLE_CLIENT_ID`, `GEMINI_AGENT_ENTRA_TENANT_ID`, or `GEMINI_AGENT_API_TOKENS`). For local development, bind to `127.0.0.1`.
- **Office Add-in shows blank white panel on macOS/Web:** Ensure `npm run dev:https` is running and visit `https://localhost:3000/taskpane.html` directly in your browser once to verify the local TLS certificate is trusted.
- **Resetting local state:** Delete `gemini-agent-for-m365/backend/data/gemini_agent_m365.db` and restart the backend; SQLite will re-initialize cleanly on startup.
