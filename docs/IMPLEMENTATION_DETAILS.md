# GeminiAgent for Microsoft 365 — Implementation Details Guide

This guide is written for software engineers, security reviewers, and contributors who want to understand the exact code layout, API contracts, data models, Office.js adapter mechanics, deterministic Excel engine, testing pyramid, and production deployment steps of **GeminiAgent for Microsoft 365**.

---

## Table of Contents

1. [Codebase Module Map](#1-codebase-module-map)
2. [Backend REST & WebSocket API Reference](#2-backend-rest--websocket-api-reference)
3. [SQLite Persistence Schema & Migrations](#3-sqlite-persistence-schema--migrations)
4. [Structured JSON Action Protocol](#4-structured-json-action-protocol)
5. [Office.js Bridge & Host Adapters](#5-officejs-bridge--host-adapters)
6. [Deterministic Excel Intelligence & OpenXML Export](#6-deterministic-excel-intelligence--openxml-export)
7. [Portable `SKILL.md` Registry Specification](#7-portable-skillmd-registry-specification)
8. [Testing & Verification Strategy](#8-testing--verification-strategy)
9. [Production Hardening & Deployment Checklist](#9-production-hardening--deployment-checklist)

---

## 1. Codebase Module Map

### Backend (`gemini-agent-for-m365/backend/app/`)

| File | Responsibility |
| :--- | :--- |
| `config.py` | Lightweight `.env` loader, path resolution (`WORKSPACE_ROOT`, `SKILLS_DIR`, `DB_PATH`, `EXPORTS_DIR`), CORS allowlist (`CORS_ORIGINS`), upload cap (`MAX_UPLOAD_BYTES`), and smart default provider inference (`_infer_default_provider`). |
| `models.py` | Pydantic v2 schemas for all requests, responses, `GeminiAgentMessage`, `ProposedAction`, `Citation`, `CellReadProvenance`, `HarnessStep`, `QACheck`, `OfficeContextSnapshot`, `SkillDefinition`, `ConnectorState`, and `ProviderSettings`. |
| `security.py` | Principal resolution (`resolve_principal`, which also takes the WebSocket `?token=` query parameter; `get_principal` dependency) supporting Bearer tokens (`GEMINI_AGENT_API_TOKENS`), Trusted Header proxy mode (`GEMINI_AGENT_TRUST_USER_HEADER`), and Local Single-User mode, plus `require_admin`. |
| `db.py` | SQLite connection manager, schema initialization, idempotent column migrations (`_ensure_column`), full 128-bit session IDs, strict session/ACL enforcement (`can_user_access_session` denies unknown sessions and rejects `*` wildcards), `workbook_contexts`, `model_memory`, `documents`, `kv_settings`, and `audit_log`. |
| `main.py` | FastAPI application, `SessionHub` WebSocket pub/sub room manager, REST endpoints, safe file upload text extraction (`.eml`, `.docx`, `.xlsx`, `.xlsm`, `.pptx`, `.txt`/`.csv`/`.json`/`.md`, binary fallback), manifest download routes, and single-port static hosting of `frontend/dist`. |
| `gemini_agent_engine.py` | Core orchestration engine (`run_gemini_agent_turn`), system prompt contract (`SYSTEM_INSTRUCTIONS`), Vertex AI `v1beta1` stateful Interactions API client (`_call_gemini_agent`), Vertex AI / Gemini API SDK client (`_call_gemini_or_vertex`), GCP token resolver (`_get_gcp_access_token`), and deterministic local sandbox engine. |
| `excel_intelligence.py` | Deterministic `openpyxl` & ZIP/XML analysis library: sheet/cell protection inspection, Data Validation checking, deep formula/error sweep, RGB/theme color-coded schedule parser, shifted-column alignment, static `.xlsm` VBA project inspection, 200-tab selective bulk planner, and `.eml` MIME extraction. |
| `skills_registry.py` | Discovers, parses (YAML frontmatter + Markdown body), creates, updates, and deletes `skills/<slug>/SKILL.md` files while protecting built-in governed skills from mutation. |
| `connectors.py` | Manages toggleable enterprise connector states (`workspace_mount`, `gemini_agent_sandbox`, `m365_graph_mcp`, `bigquery_cre_mcp`, `notebooklm_enterprise`) and formats grounding notes injected into prompts. |
| `sandbox_bridge.py` | Compiles standalone `.xlsx` (`openpyxl`), `.docx` (`python-docx`), and `.pptx` (`python-pptx`) deliverables into `backend/data/exports/` and runs closed-loop QA verification (`run_sandbox_qa`). |
| `workspace_loader.py` | Bootstraps the 4-app browser simulator from real workspace files (`CBRE_Institutional_CRE_Underwriting_Model.xlsm` and `CBRE_Claude_to_GeminiAgent_Capability_Mapping.pptx`) plus synchronized sample Word IC Memo and Outlook Inbox state. |

### Frontend (`gemini-agent-for-m365/frontend/src/`)

| File / Directory | Responsibility |
| :--- | :--- |
| `main-taskpane.tsx` | Entrypoint for `taskpane.html` (live Microsoft 365 Office Add-in sidebar & standalone taskpane preview). |
| `main-workbench.tsx` | Entrypoint for `index.html` (interactive 4-app browser simulator). |
| `api/client.ts` | Typed Fetch + WebSocket client (`geminiAgentApi`) wrapping all backend endpoints and `X-GeminiAgent-User` identity propagation. |
| `types/geminiAgent.ts` | TypeScript interfaces mirroring backend Pydantic models. |
| `office/bridge.ts` | Dual-mode Office host detector (`Office.context.host` vs. simulator) routing context reads, citation navigation, and action execution to the active adapter. |
| `office/excelAdapter.ts` | Live `Excel.run` integration: sheet/formula snapshot capture, unlocked cell writes with `#FEF3C7` diff highlighting, 1-click revert, and citation selection. |
| `office/wordAdapter.ts` | Live `Word.run` integration: section/comment extraction, native `Word.ChangeTrackingMode.trackAll` edits, and comment thread replies. |
| `office/powerpointAdapter.ts` | Live `PowerPoint.run` integration: slide context capture and Slide Master-preserving updates/inserts. |
| `office/outlookAdapter.ts` | Live `Office.context.mailbox` integration: thread reading and strictly draft-only compose (`displayReplyAllForm` / draft creation — never auto-sends). |
| `components/GeminiAgentSidebar.tsx` | Main chat & orchestration UI: session switcher, execution mode toggle, private/team sharing popover, document uploader, connector toggles, slash-command picker, and message stream. |
| `components/ActionReviewCard.tsx` | Reviewable diff UI for proposed actions with **Apply**, **Revert**, and **Dismiss** controls, blocked-edit warnings, and QA badges. |
| `components/SettingsModal.tsx` | 3-tab modal: **Cloud Backend** (provider/model/GCP/API key), **Install in Microsoft 365** (manifest downloads), and **Audit Log**. |
| `components/SkillsModal.tsx` | Browse, invoke, create, edit, and delete `SKILL.md` workflows. |
| `components/simulator/*` | Interactive `ExcelSimulator`, `PowerPointSimulator`, `WordSimulator`, `OutlookSimulator`, and `WorkbenchApp` shell. |

---

## 2. Backend REST & WebSocket API Reference

All session-scoped and memory-scoped endpoints accept the optional header `X-GeminiAgent-User` (default: `local-user`) to enforce private-by-default ownership and Team ACL checks.

### Health, Bootstrap & Settings

| Method | Path | Description |
| :--- | :--- | :--- |
| `GET` | `/api/health` | Service health, active `provider`, `model`, `gcp_project`, and UTC timestamp. |
| `GET` | `/api/gemini-agent/status` | Live connectivity check against Google Cloud Vertex AI AgentService / Interactions API. |
| `GET` | `/api/workspace/bootstrap` | Loads workspace `.xlsm`, `.pptx`, Word IC Memo, and Outlook Inbox state for the 4-app simulator. |
| `GET` | `/api/settings` | Returns active `ProviderSettings` with `gemini_api_key` masked (`xxxx••••••••xxxx`). |
| `PUT` | `/api/settings` | Updates `ProviderSettings` (preserves stored secret if masked placeholder is echoed back) and records an audit event. |

### Sessions, Cross-App Context & Chat

| Method | Path | Description |
| :--- | :--- | :--- |
| `GET` | `/api/sessions` | Lists sessions owned by or team-shared with `X-GeminiAgent-User`. |
| `POST` | `/api/sessions` | Creates a new private session (`{"title": "...", "workbook_fingerprint": "..."}`). |
| `GET` | `/api/sessions/{session_id}` | Returns session metadata, `messages`, `shared_metrics`, `contexts`, `workbooks`, and `documents` (returns `403` if unauthorized). |
| `PUT` | `/api/sessions/{session_id}/sharing` | Owner-only update of `sharing_scope` (`private` \| `team_acl`) and `shared_with_users` list; broadcasts `sharing_updated`. |
| `GET` | `/api/sessions/{session_id}/workbooks` | Lists all registered Excel `workbook_contexts` for multi-workbook sessions. |
| `POST` | `/api/sessions/{session_id}/context` | Upserts an `OfficeContextSnapshot` for `excel` \| `powerpoint` \| `word` \| `outlook` and broadcasts `context_updated`. |
| `POST` | `/api/sessions/{session_id}/chat` | Runs a turn via `run_gemini_agent_turn`, persists user + assistant messages, broadcasts `new_messages`, and returns `ChatResponse`. |
| `POST` | `/api/sessions/{session_id}/actions/{action_id}/status` | Marks a `ProposedAction` as `applied`, `reverted`, or `dismissed`, applies `metricsUpdate` if present, logs audit event, and broadcasts `action_status`. |
| `POST` | `/api/sessions/{session_id}/upload` | Multipart file upload (max 25 MB), extracts structured text, persists to `documents`, and broadcasts `document_uploaded`. |
| `WS` | `/ws/session/{session_id}` | Real-time WebSocket room pushing `context_updated`, `new_messages`, `action_status`, `document_uploaded`, and `sharing_updated` events to all open taskpanes. |

### Recurring Model Memory, Skills, Connectors, Exports & Manifests

| Method | Path | Description |
| :--- | :--- | :--- |
| `POST` | `/api/models/memory` | Saves a cross-period summary & key metrics keyed by `workbook_fingerprint` (private or `team_acl`). |
| `GET` | `/api/models/{fingerprint}/memory` | Retrieves ACL-filtered historical memory entries for a workbook fingerprint. |
| `GET` | `/api/skills` | Lists all parsed `SKILL.md` skills (optional `?host_app=excel\|word\|powerpoint\|outlook` filter). |
| `POST` | `/api/skills` | Creates a custom `SKILL.md` file on disk. |
| `PUT` | `/api/skills/{skill_name}` | Updates a custom skill (`403` for built-in governed skills). |
| `DELETE` | `/api/skills/{skill_name}` | Deletes a custom skill (`403` for built-in governed skills). |
| `GET` | `/api/connectors` | Lists all enterprise connectors and their enabled/connected states. |
| `PUT` | `/api/connectors/{connector_id}` | Toggles a connector (`{"enabled": true\|false}`). |
| `GET` | `/api/audit-log` | Returns recent governance audit events (`?limit=40`). |
| `POST` | `/api/export/{xlsx\|docx\|pptx}` | Compiles and QA-verifies an Office deliverable and returns it as a `FileResponse`. |
| `GET` | `/api/manifests/{filename}` | Downloads `unified-manifest.json`, `manifest-excel-word-ppt.xml`, or `manifest-outlook.xml`. |

---

## 3. SQLite Persistence Schema & Migrations

`backend/app/db.py` initializes `backend/data/gemini_agent_m365.db` with 8 tables and runs idempotent `_ensure_column` migrations on startup:

| Table | Primary Key | Purpose |
| :--- | :--- | :--- |
| `sessions` | `id` | Session metadata, `shared_metrics_json`, `owner_user_id`, `workbook_fingerprint`, `sharing_scope`, `shared_with_users_json`, `last_interaction_id`. |
| `messages` | `id` | Ordered cross-app chat transcript including `host_app`, `skill_used`, `provider_used`, `execution_mode`, `citations_json`, `cells_read_json`, `actions_json`, `harness_json`, and `qa_json`. |
| `context_snapshots` | `(session_id, host_app)` | Latest active file, view, selection, and serialized snapshot per Office host app. |
| `workbook_contexts` | `(session_id, workbook_id)` | Multi-workbook registry allowing multiple open Excel files in the same session. |
| `model_memory` | `id` | Recurring period-over-period workbook memory keyed by `workbook_fingerprint` with owner & Team ACL controls. |
| `documents` | `id` | Uploaded session files and extracted text shared across all 4 apps. |
| `kv_settings` | `key` | Persisted `provider_settings` and `connector_overrides`. |
| `audit_log` | `id` | Append-only governance event log with `event_type`, `host_app`, `summary`, and `metadata_json`. |

---

## 4. Structured JSON Action Protocol

Both cloud LLMs (`SYSTEM_INSTRUCTIONS`) and the local sandbox engine emit a strict JSON contract parsed by `_extract_json_block` into a `GeminiAgentMessage`:

```json
{
  "content": "Concise executive Markdown answer grounded in active files...",
  "citations": [
    { "label": "Exit Cap Rate", "app": "excel", "ref": "'Assumptions_Scenarios'!E19", "snippet": "6.25% -> 6.50%" }
  ],
  "cells_read": [
    { "workbook": "CBRE_Institutional_CRE_Underwriting_Model.xlsm", "sheet": "Assumptions_Scenarios", "ref": "E19", "purpose": "Base Case Exit Cap Rate input" }
  ],
  "actions": [
    {
      "app": "excel",
      "action_type": "excel_update_cells",
      "title": "Apply +25 bps Exit Cap Stress Test",
      "summary": "Updates unlocked input E19 from 6.25% to 6.50% while preserving all formulas.",
      "review_badge": "Highlighted Cell Diffs",
      "payload": {
        "edits": [
          { "sheet": "Assumptions_Scenarios", "addr": "E19", "label": "Base Case Exit Cap Rate", "oldValue": "6.25%", "newValue": "6.50%", "rawValue": 0.065 }
        ],
        "blockedEdits": [],
        "allowFormulaWrite": false,
        "highlightColor": "#FEF3C7",
        "metricsUpdate": { "exit_cap_rate": 0.065 }
      }
    }
  ],
  "shared_metrics_updates": { "exit_cap_rate": 0.065 },
  "harness_trace": [
    { "stage": "Stage 1", "label": "Context & Protection Check", "status": "done", "detail": "Verified unlocked input E19" }
  ],
  "qa_certificate": [
    { "dimension": "Formula Integrity", "status": "PASS", "telemetry": "0 formula cells overwritten" }
  ]
}
```

Supported `action_type` values:
- **Excel:** `excel_update_cells`, `excel_write_formulas`, `excel_audit_formulas`, `excel_cross_workbook_sync`
- **Word:** `word_tracked_edit`, `word_comment_reply`
- **PowerPoint:** `powerpoint_update_slide`, `powerpoint_add_slide`
- **Outlook:** `outlook_draft_reply`, `outlook_schedule_meeting`
- **Cross-App:** `cross_app_sync`

---

## 5. Office.js Bridge & Host Adapters

`frontend/src/office/bridge.ts` checks `typeof Office !== 'undefined' && Office.context?.host` at runtime:

- **Excel (`excelAdapter.ts`):** Uses `Excel.run(async (context) => { ... })` to load `worksheet.name`, `usedRange` values/formulas, and `selectedRange`. When applying `excel_update_cells`, it writes each `rawValue` to its target `sheet!addr`, applies `#FEF3C7` fill highlighting, and stores previous values so clicking **Revert** restores the exact prior state. Clicking any citation badge invokes `range.select()`.
- **Word (`wordAdapter.ts`):** Uses `Word.run` to enable `context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll` before inserting or replacing text so all edits appear as native Word Tracked Changes.
- **PowerPoint (`powerpointAdapter.ts`):** Uses `PowerPoint.run` to inspect slides and insert/update content while preserving the corporate Slide Master.
- **Outlook (`outlookAdapter.ts`):** Uses `Office.context.mailbox.item` to read the active message subject/sender/body and opens a compose/reply draft form (`displayReplyAllForm` / `displayNewMessageForm`). It intentionally never invokes send APIs.

---

## 6. Deterministic Excel Intelligence & OpenXML Export

### `excel_intelligence.py`
- **`inspect_workbook_protection(path)`**: Detects `wb.security.lockStructure`, `veryHidden` tabs, per-sheet `ws.protection.sheet`, unlocked vs. locked formula cells, and `data_validations`.
- **`audit_workbook_deep(path)`**: Scans all sheets for Excel error tokens (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#SPILL!`), formula counts, and silent anomalies.
- **`parse_color_coded_programme(path)`**: Normalizes cell fill colors (RGB and theme+tint) to interpret color-coded construction/development timelines accurately even when columns shift.
- **`inspect_vba_project(path)`**: Opens `.xlsm` as a ZIP archive, checks for `xl/vbaProject.bin`, and extracts module/procedure indicators statically without executing macros.

### `sandbox_bridge.py`
- **`export_excel_artifact`**, **`export_word_artifact`**, **`export_pptx_artifact`**: Compile real, standards-compliant OpenXML files using `openpyxl`, `python-docx`, and `python-pptx` directly from `shared_metrics` and document state.
- **`run_sandbox_qa(file_path)`**: Runs an external sandbox CLI if configured via `GEMINI_AGENT_SANDBOX_CLI`, otherwise runs built-in OpenXML integrity and non-zero byte verification.

---

## 7. Portable `SKILL.md` Registry Specification

Every skill lives at `gemini-agent-for-m365/skills/<slug>/SKILL.md` using YAML frontmatter + Markdown instructions:

```markdown
---
name: cre-underwriting-audit
title: CRE Underwriting Model Audit
category: Institutional Finance
apps: [excel]
slash_command: /cre-underwriting-audit
description: Deep formula audit, covenant verification, and sensitivity stress testing.
---

# CRE Underwriting Model Audit

1. Inspect workbook protection and confirm no locked formula cells are overwritten.
2. Verify Min Hold DSCR >= 1.30x and Max Senior LTV <= 65.0%.
3. Emit clickable cell citations and `cells_read` provenance for every figure cited.
```

Built-in governed skills (`cre-underwriting-audit`, `cre-ic-memo-redline`, `cre-steerco-deck`, `executive-inbox-triage`, `m365-cross-app-briefing`) are immutable via API (`HTTP 403` on overwrite/delete); custom team skills can be freely created, edited, and deleted via the UI or REST API.

---

## 8. Testing & Verification Strategy

The repository enforces a 4-layer verification pyramid:

| Layer | Command | Scope |
| :--- | :--- | :--- |
| **1. Backend Unit & 15-Requirement Excel Suite** | `npm run test:backend` | `tests/test_backend.py` (cross-app workflow, skills, connectors, uploads, manifests, OpenXML exports) + `tests/test_excel_cbre_plan.py` (Suites A–L covering 200-tab models, multi-workbook disambiguation, color-coded programmes, error sweeps, VBA inspection, password-protected sheets, recurring memory, private/team ACLs, and audit logging). |
| **2. Frontend Typecheck & Production Build** | `npm run typecheck && npm run build:frontend` | Strict TypeScript compilation (`tsc --noEmit`) and Vite production bundle generation (`dist/`). |
| **3. Playwright E2E UI & Office.js Adapter Tests** | `npm run test:e2e` | `frontend/e2e/excel-cbre-ui.spec.ts` & `excel-officejs-adapter.spec.ts` verifying live DOM rendering, diff application/revert, settings, skills, and Office.js bridge contracts. |
| **4. Live Cloud Integration Tests** *(opt-in)* | `GOOGLE_CLOUD_PROJECT=<id> npm run test:live` | `tests/test_live_gemini_agent.py` verifying live Vertex AI `v1beta1` Interactions API connectivity, `previous_interaction_id` chaining across Excel → Word, and ZDR enforcement (automatically skipped if `GOOGLE_CLOUD_PROJECT` is unset). |

---

## 9. Production Hardening & Deployment Checklist

Before deploying **GeminiAgent for Microsoft 365** to a corporate Microsoft 365 tenant:

1. **TLS & Hosting:** Build the frontend (`npm run build:frontend`) and host FastAPI behind a reverse proxy (Cloud Run, GKE Ingress, or NGINX) with valid HTTPS certificates. FastAPI automatically serves `frontend/dist` on `/` when built.
2. **Restrict CORS:** Set `GEMINI_AGENT_CORS_ORIGINS` in `.env` to your exact production add-in origin and Microsoft 365 web hosts rather than `*`.
3. **Authentication & Identity:** Replace the client-supplied `X-GeminiAgent-User` header with verified Microsoft Entra ID SSO tokens (`Office.auth.getAccessToken()`) validated on the backend via JWKS.
4. **Shared Database & WebSocket Scale-Out:** For multi-instance Cloud Run / GKE deployments, swap SQLite (`db.py`) for Cloud SQL (PostgreSQL) and back `SessionHub` with Redis Pub/Sub.
5. **Manifest URLs:** Update `https://localhost:3000` in `manifests/unified-manifest.json` (and XML manifests if used) to your production HTTPS origin and deploy via **Microsoft 365 Admin Center → Integrated Apps**.
6. **Google Cloud IAM & ZDR:** Run the backend under a least-privilege GCP Service Account with `roles/aiplatform.user`, enable VPC Service Controls if required, and keep `zero_data_retention: true` enforced.
