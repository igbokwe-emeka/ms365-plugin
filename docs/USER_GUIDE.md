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
- **Zero-Credential Sandbox vs. Live Cloud:** Out of the box, GeminiAgent runs on the deterministic **Local Sandbox Engine** so you can evaluate every workflow offline. At any time, switch in Settings to **Google Cloud GeminiAgent** (Vertex AI stateful Interactions API), **Vertex AI (ADC)**, or **Gemini API**.

---

## 2. Installation & Quick Start

### Prerequisites

| Requirement | Minimum Version | Notes |
| :--- | :--- | :--- |
| **Python** | 3.11+ | Managed automatically via `uv` |
| **`uv`** | Latest | Install from [docs.astral.sh/uv](https://docs.astral.sh/uv/) |
| **Node.js & npm** | Node 18+ | Required for the React/Vite Office Add-in frontend |
| **Google Cloud CLI** *(optional)* | Latest | Required only for live `gemini_agent` or `vertex_ai` modes (`gcloud auth application-default login`) |

### Step 1: Clone & Install Dependencies

```bash
git clone https://github.com/igbokwe-emeka/ms365-plugin.git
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
| `GEMINI_AGENT_PROVIDER` | Active engine: `local_sandbox`, `gemini_agent`, `vertex_ai`, `gemini_api`, or `gemini_enterprise` | `gemini_agent` |
| `GEMINI_AGENT_MODEL` | Model ID to invoke | `gemini-2.5-pro` or `gemini-3.8-flash` |
| `GOOGLE_CLOUD_PROJECT` | Your Google Cloud Project ID (for `gemini_agent` / `vertex_ai`) | `my-enterprise-gcp-project` |
| `GOOGLE_CLOUD_LOCATION` | Vertex AI location (`global` for Interactions API, or regional like `us-central1`) | `global` |
| `GEMINI_AGENT_ID` | Optional Vertex AI AgentService resource ID | *(optional)* |
| `GEMINI_API_KEY` | Google AI Studio API key (used only when provider is `gemini_api`) | `AIza...` |
| `GEMINI_AGENT_BACKEND_PORT` | Port for the FastAPI server | `8787` |
| `GEMINI_AGENT_CORS_ORIGINS` | Comma-separated allowed CORS origins (`*` for local dev) | `https://localhost:3000` |

> **Automatic Provider Detection:** If `GEMINI_AGENT_PROVIDER` is not explicitly set, GeminiAgent automatically selects `gemini_agent` when `GOOGLE_CLOUD_PROJECT` is present, `gemini_api` when `GEMINI_API_KEY` is present, and `local_sandbox` otherwise.

### Option B: Interactive Settings Modal

1. Click the **Settings (⚙)** icon in the top-right corner of the GeminiAgent sidebar.
2. Under **Cloud Backend**, select your provider:
   - **GeminiAgent — Vertex AI Stateful Interactions API:** Uses your GCP Project ID + Application Default Credentials (`gcloud auth application-default login`) with server-side stateful memory (`store: true` + `previous_interaction_id`).
   - **Google Cloud Vertex AI (ADC):** Uses standard Vertex AI `google-genai` SDK with Zero Data Retention.
   - **Google Gemini API:** Uses a direct API key (masked as `AIza••••••••XXXX` in all API responses).
   - **Local Sandbox Engine:** Deterministic offline engine for instant demos, CI testing, and zero-credential evaluation.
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
2. Replace `https://localhost:3000` in `manifests/unified-manifest.json` with your production HTTPS URL.
3. Package and upload `unified-manifest.json` in **Microsoft 365 Admin Center → Settings → Integrated Apps** to deploy GeminiAgent simultaneously to Excel, Word, PowerPoint, and Outlook for selected Entra ID groups or the entire organization.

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

### Creating a Custom Team Skill

1. Click the **Skills** icon in the sidebar header.
2. Click **New Custom Skill**, provide a **Name** (automatically slugified to `/my-skill`), **Title**, **Target Apps**, **Description**, and **Markdown Instructions**.
3. Click **Save Skill**. It is written directly to `gemini-agent-for-m365/skills/<slug>/SKILL.md` and becomes immediately available across the selected apps.
4. Custom skills can be edited or deleted at any time; built-in governed skills are protected against accidental overwrite or deletion.

---

## 8. Enterprise Connectors & Grounding

Toggle grounding connectors from the sidebar to inject live context into every prompt:

- **Workspace File Mount:** Reads live `.xlsm` and `.pptx` files from `GEMINI_AGENT_WORKSPACE_ROOT`.
- **GeminiAgent Sandbox & QA Compiler:** Runs deterministic OpenXML compilation and formula/layout verification on exported artifacts.
- **Microsoft 365 Graph & MCP:** Federated ACL-aware context from Outlook Mail, Calendar Free/Busy, and SharePoint.
- **BigQuery / CRE Comps MCP:** Live market comps, debt spreads, and benchmark metrics.
- **NotebookLM Enterprise / Dataroom:** Zero-data-retention citation-grounded lease abstracts and legal redlines.

---

## 9. Execution Modes, Privacy, Team ACLs & Audit Log

- **Step-by-Step vs. Automatic Mode:**
  - **Step-by-Step (Default):** Every action requires explicit human approval before writing to Office.
  - **Automatic Mode:** Low-risk, read-only, or pre-approved non-destructive actions can be streamlined while hard guardrails (protected sheets, Outlook draft-only safety) remain strictly enforced.
- **Private-by-Default Sessions & Team ACL Sharing:**
  - Every session and recurring workbook memory entry is **private to its owner** (`X-GeminiAgent-User` header) by default.
  - Only the session owner can toggle **Team ACL Sharing** (`PUT /api/sessions/{id}/sharing`) and specify explicit collaborator IDs. Unauthorized users receive `HTTP 403`.
- **Zero Data Retention (ZDR) & Audit Log:**
  - ZDR is enabled by default for cloud providers.
  - Every chat turn, setting change, document upload, sharing change, action approval/revert, and artifact export is logged in **Settings → Audit Log** (`GET /api/audit-log`).

---

## 10. Exporting QA-Verified Deliverables

From the sidebar or API (`POST /api/export/{xlsx|docx|pptx}`), you can compile and download standalone, QA-verified Office files:
- **`.xlsx`**: Executive summary workbook with live Excel formulas (`=C5/C4`, `=C10-1.30`, etc.) and formatted headers.
- **`.docx`**: Formatted Word memo preserving tracked-change annotations and reviewer comment threads.
- **`.pptx`**: Widescreen 16:9 executive deck with KPI cards, ≤ 5-bullet blocks, native editable tables, and Speaker Notes.

---

## 11. Troubleshooting & FAQ

- **Backend won't start / port 8787 in use:** Set `GEMINI_AGENT_BACKEND_PORT=8899` in `.env` and update the Vite proxy target if needed.
- **"GCP Project ID not configured" warning in live mode:** Set `GOOGLE_CLOUD_PROJECT` in `.env` (or Settings → Cloud Backend) and run `gcloud auth application-default login`. If cloud auth is unavailable, GeminiAgent automatically falls back to the **Local Sandbox Engine** so your workflow never breaks.
- **Office Add-in shows blank white panel on macOS/Web:** Ensure `npm run dev:https` is running and visit `https://localhost:3000/taskpane.html` directly in your browser once to verify the local TLS certificate is trusted.
- **Resetting local state:** Delete `gemini-agent-for-m365/backend/data/gemini_agent_m365.db` and restart the backend; SQLite will re-initialize cleanly on startup.
