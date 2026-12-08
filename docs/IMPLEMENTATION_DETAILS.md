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
| `config.py` | `.env` loader, path resolution, CORS allowlist (`CORS_ORIGINS`), upload cap (`MAX_UPLOAD_BYTES`), `demo_mode_enabled()`, and provider/model defaults (`gemini-3.1-pro-preview`, `zero_data_retention` flag). |
| `models.py` | Pydantic v2 schemas for all requests, responses, `GeminiAgentMessage`, 19 `ProposedAction` types, `Citation`, `CellReadProvenance`, `SkillDefinition` (`scope: "org" \| "personal"`, `max_length=32000`), `AdminPolicy`, and `ProviderSettings`. |
| `security.py` | 5-mode authentication (`google_oauth`, `entra_sso` RS256 JWKS verification, `token`, `trusted_header`, `local_single_user`), `enforce_safe_network_bind()` loopback guard, and `require_admin`. |
| `google_identity.py` | Google OAuth 2.0 Authorization Code + PKCE BFF for Office Dialog sign-in (`oauth_pending`, Fernet-encrypted `google_sessions`, automatic refresh, revocation). |
| `gemini_enterprise.py` | Discovery Engine `AssistantService.StreamAssist` streaming client (`JsonArrayStream`, `AssistAccumulator`, user OAuth token forwarding, `X-Goog-User-Project` support, Markdown-table & fenced-formula `"Insert into selected cells"` reviewable action builders). |
| `office_tools.py` | Tool schemas (`OFFICE_TOOL_SPECS`, 16 tools), `TOOL_HOSTS` host-pane router, `ToolExecutionRecorder` verified `cells_read` ledger, and bounded snapshot fallback. |
| `db.py` | SQLite schema & migrations (`sessions`, `messages`, `context_snapshots`, `workbook_contexts`, `model_memory`, `documents`, `user_skills`, `assist_sessions`, `feedback`, `kv_settings`, `audit_log`), functional `zero_data_retention_enabled()` guard & purge, and 30-day retention scheduler. |
| `main.py` | FastAPI app, `SessionHub` WebSocket RPC & broadcast router (with `Origin` CSWSH validation), `/auth/start` + `/auth/callback` & `/api/auth/google/*` OAuth routes, `/api/chat` & `/api/sessions/{id}/chat/stream` SSE endpoints, `_validate_zip_archive()` zip-bomb guard, `250k`-char `.docx`/`.pdf`/`.xlsx`/`.xlsm` (static VBA) extraction, document delete routes, admin policy/analytics/purge routes, and static `frontend/dist` hosting. |
| `gemini_agent_engine.py` | Core turn orchestrator (`run_gemini_agent_turn`) routing `gemini_enterprise`/`gemini_agent` exclusively to `AssistantService.StreamAssist` (zero Vertex AI calls), developer `gemini_api` tool loop, `_has_untrusted_content` injection guard, verified citation synthesis, and opt-in demo engine. |
| `excel_intelligence.py` | Deterministic `openpyxl` & ZIP/XML engine: protection pre-flight, deep error & silent-anomaly sweep, monthly valuation variance bridge, RGB colour-coded programme parser, static `inspect_vba_project()`, `modernize_land_value_macro()`, 200-tab bulk planner, and messy tenancy mapper. |
| `skills_registry.py` | Discovers/parses org `skills/<slug>/SKILL.md` files + per-user `user_skills` SQLite rows while keeping built-in governed skills immutable. |
| `connectors.py` | Manages enterprise connector metadata (reporting honest `needs_config` states in live mode). |
| `sandbox_bridge.py` | Compiles standalone `.xlsx`, `.docx`, and `.pptx` deliverables and runs OpenXML QA verification. |
| `telemetry.py` | Optional OpenTelemetry tracer/event exporter (`OTEL_EXPORTER_OTLP_ENDPOINT`). |
| `workspace_loader.py` | Bootstraps the 4-app browser simulator from workspace `.xlsm` and `.pptx` fixtures. |

### Frontend (`gemini-agent-for-m365/frontend/src/`)

| File / Directory | Responsibility |
| :--- | :--- |
| `main-taskpane.tsx` | Entrypoint for `taskpane.html`, wrapped in `AuthGate.tsx` and Office theme detector. |
| `main-workbench.tsx` | Entrypoint for `index.html` (interactive 4-app browser simulator). |
| `components/AuthGate.tsx` | Enforces Google Workspace sign-in via Office Dialog API when backend runs in `google_oauth` mode. |
| `api/client.ts` | Typed Fetch + SSE (`chatStream` with `AbortSignal`) + WebSocket client (`geminiAgentApi`) + Office Dialog OAuth helper (`signInWithGoogle`). |
| `office/bridge.ts` | Dual-mode Office host router (`excel`, `word`, `powerpoint`, `outlook`) for context reads, citation jumps, apply, and revert. |
| `office/tools.ts` | Executes all 16 live read-only Office.js & browser-side Graph tools requested over WebSocket (`tool_request` -> `tool_response`). |
| `office/excelAdapter.ts` | Batched `Excel.run` context reads, `readColorCodedGrid`, protection/Data-Validation-safe writes, `Excel.Range` Named-Range authoring, native Charts/PivotTables/formatting/sheet ops, and full `revertExcelAction`. |
| `office/wordAdapter.ts` | `Word.run` context/comments/tracked-revisions reader, mandatory `Word.ChangeTrackingMode.trackAll` edits (>255-char safe, refuses untracked hosts), comment replies, native tables, and `revertWordAction`. |
| `office/powerpointAdapter.ts` | `PowerPoint.run` selected-slide & shape reader, locale-independent placeholder updates, Slide Master slide creation, native tables, Speaker Notes, safe slide delete/move, and `revertPowerPointAction`. |
| `office/outlookAdapter.ts` & `outlookGraph.ts` & `graphAuth.ts` | Active mail item reader, Draft-Only compose/meeting staging, and browser-side MSAL/SSO Microsoft Graph client (`Mail.ReadWrite`, `Calendars.Read`). |
| `components/GeminiAgentSidebar.tsx` | Unified chat stream, SSE streaming/Stop, Step-by-Step vs. Automatic toggle, Private/Team ACL sharing, recurring `model_memory` banner, document upload/delete chips, dictation with privacy disclosure, and policy-gated controls. |
| `components/ActionReviewCard.tsx` | Reviewable diff cards with per-cell checkboxes, untrusted-source alert banner, protection-blocked callouts, and **Apply / Revert** buttons. |
| `components/SettingsModal.tsx` & `SkillsModal.tsx` | 4-tab Settings modal (Cloud Backend, Install in M365 + Graph Connect, Admin Policy, Audit Log) and Personal/Org `SKILL.md` modal. |

---

## 2. Backend REST & WebSocket API Reference

Authentication is resolved by `security.py` (`google_oauth`, `entra_sso`, `token`, `trusted_header`, or `local_single_user`).

### Auth, Health, Bootstrap & Settings

| Method | Path | Description |
| :--- | :--- | :--- |
| `GET` | `/api/health` | Service health, active `provider`, `model` (`gemini-3.1-pro-preview`), `demo_mode`, `auth_mode`, and UTC timestamp. |
| `GET` | `/api/auth/config` | Public auth discovery (`auth_mode`, `google_sign_in`). |
| `GET` | `/api/auth/google/start` & `/callback` | Google OAuth 2.0 + PKCE flow inside Office Dialog API (`messageParent`). |
| `GET` / `POST` | `/api/auth/me` & `/api/auth/logout` | Current authenticated `Principal` (`user_id`, `is_admin`) and Google session revocation. |
| `GET` | `/api/gemini-agent/status` | Connectivity / endpoint status for `gemini_agent` or `gemini_enterprise`. |
| `GET` | `/api/workspace/bootstrap` | Loads workspace `.xlsm`, `.pptx`, Word IC Memo, and Outlook Inbox state for the 4-app simulator. |
| `GET` / `PUT` | `/api/settings` | Admin-only update of `ProviderSettings` (`gemini_api_key` masked; toggling `zero_data_retention: true` purges stored content). |
| `GET` / `PUT` | `/api/admin/policy` | Organization feature gates (`allow_uploads`, `allow_automatic_mode`, `allow_skill_authoring`, `allow_cross_app`, `allow_feedback`, `disabled_features`) & `retention_days`. |
| `POST` / `GET` | `/api/admin/retention/purge` & `/api/admin/analytics` | Admin-only retention purge and usage telemetry summary. |

### Sessions, Cross-App Context, Streaming Chat & Documents

| Method | Path | Description |
| :--- | :--- | :--- |
| `GET` / `POST` | `/api/sessions` | Lists accessible sessions or creates a private 128-bit session (`workbook_fingerprint` optional). |
| `GET` | `/api/sessions/{session_id}` | Returns session metadata, `messages`, `shared_metrics`, `contexts`, `workbooks`, and `documents` (`403` if unauthorized). |
| `PUT` | `/api/sessions/{session_id}/sharing` | Owner-only update of `sharing_scope` (`private` \| `team_acl`) with named `shared_with_users` (`*` rejected with `422`). |
| `DELETE` | `/api/sessions/{session_id}/messages` | Owner/admin erasure of session chat history; broadcasts `history_cleared`. |
| `GET` / `POST` | `/api/sessions/{session_id}/workbooks` & `/context` | Multi-workbook context registry and live `OfficeContextSnapshot` sync. |
| `POST` | `/api/sessions/{session_id}/chat` & `/chat/stream` | Synchronous JSON or **SSE streaming** (`status`, `tool_call`, `delta`, `done`) turn with clean disconnect cancellation (0 orphaned rows). |
| `POST` | `/api/sessions/{session_id}/feedback` | Records thumbs-up/down message rating when `allow_feedback` is enabled. |
| `POST` | `/api/sessions/{session_id}/actions/{action_id}/status` | Marks a `ProposedAction` as `applied`, `reverted`, or `dismissed` and syncs `shared_metrics`. |
| `POST` | `/api/sessions/{session_id}/upload` | Multipart upload (max 20 MB compressed, 100 MiB uncompressed zip-bomb guard, 250k-char extraction). |
| `DELETE` | `/api/sessions/{session_id}/documents` & `/documents/{doc_id}` | Owner/admin deletion of uploaded session documents. |
| `WS` | `/ws/session/{session_id}` | Origin-validated WebSocket room for real-time cross-app broadcast and live `tool_request` / `tool_response` RPCs. |

### Recurring Model Memory, Skills, Connectors, Exports & Manifests

| Method | Path | Description |
| :--- | :--- | :--- |
| `POST` / `GET` | `/api/models/memory` & `/api/models/{fingerprint}/memory` | Saves and retrieves ACL-filtered period-over-period workbook baseline memory. |
| `GET` / `POST` / `PUT` / `DELETE` | `/api/skills` & `/api/skills/{skill_name}` | Personal (`scope="personal"`, per-user SQLite) and Org (`scope="org"`, admin-only `SKILL.md`) CRUD; built-in skills immutable (`403`). |
| `GET` / `PUT` | `/api/connectors` & `/api/connectors/{connector_id}` | Lists connectors and admin-only enable/disable toggles. |
| `GET` | `/api/audit-log` | Returns ACL-filtered governance audit events (`?limit=40`). |
| `POST` | `/api/export/{xlsx\|docx\|pptx}` | Compiles and QA-verifies standalone OpenXML deliverables. |
| `GET` | `/api/manifests/{filename}` | Downloads `unified-manifest.json`, `manifest-excel-word-ppt.xml`, or `manifest-outlook.xml`. |

---

## 3. SQLite Persistence Schema & Migrations

`backend/app/db.py` and `google_identity.py` initialize `backend/data/gemini_agent_m365.db` with 13 tables:

| Table | Primary Key | Purpose |
| :--- | :--- | :--- |
| `sessions` | `id` | 128-bit session metadata, `shared_metrics_json`, `owner_user_id`, `workbook_fingerprint`, `sharing_scope`, `shared_with_users_json`, `last_interaction_id`. |
| `messages` | `id` | Cross-app transcript (`citations_json`, `cells_read_json`, `actions_json`, `harness_json`, `qa_json`); skipped/purged when `zero_data_retention=true`. |
| `context_snapshots` | `(session_id, host_app)` | Latest active file, view, selection, and bounded snapshot per Office host. |
| `workbook_contexts` | `(session_id, workbook_id)` | Multi-workbook registry allowing concurrent Excel files in one session. |
| `model_memory` | `id` | Recurring workbook baselines keyed by `workbook_fingerprint` with owner & Team ACL controls. |
| `documents` | `id` | Uploaded session files and extracted text (`≤ 250,000` chars). |
| `user_skills` | `(owner_user_id, name)` | Personal analyst `SKILL.md` definitions isolated per user. |
| `assist_sessions` | `(session_id, user_id)` | Per-(session, user) Discovery Engine `StreamAssist` session continuity resource names. |
| `oauth_pending` & `google_sessions` | `state` / `token_hash` | PKCE state/verifiers and SHA-256 hashed app sessions with Fernet-encrypted Google refresh/access tokens. |
| `feedback` | `id` | Message rating telemetry (`up` / `down` + optional comment). |
| `kv_settings` | `key` | Persisted `provider_settings`, `admin_policy`, and `connector_overrides`. |
| `audit_log` | `id` | Append-only governance event log with UTC timestamps and structured metadata. |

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

Supported `action_type` values (19 total):
- **Excel (8):** `excel_update_cells`, `excel_write_formulas`, `excel_audit_formulas`, `excel_cross_workbook_sync`, `excel_create_chart`, `excel_create_pivot`, `excel_format_range`, `excel_manage_sheets`
- **Word (3):** `word_tracked_edit`, `word_comment_reply`, `word_insert_table`
- **PowerPoint (5):** `powerpoint_update_slide`, `powerpoint_add_slide`, `powerpoint_insert_table`, `powerpoint_manage_slides`, `powerpoint_set_notes`
- **Outlook (2):** `outlook_draft_reply`, `outlook_schedule_meeting`
- **Cross-App (1):** `cross_app_sync`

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
| **4. Live Cloud Integration Tests** *(opt-in)* | `GOOGLE_CLOUD_PROJECT=<id> DISCOVERY_ENGINE_ID=<engine> npm run test:live` | `tests/test_live_gemini_agent.py` verifying live Gemini Enterprise `AssistantService.StreamAssist` (`discoveryengine.googleapis.com`) connectivity and `sessionInfo.session` chaining across Excel → Word (automatically skipped if `DISCOVERY_ENGINE_ID` is unset). |

---

## 9. Production Hardening & Deployment Checklist

Before deploying **GeminiAgent for Microsoft 365** to a corporate Microsoft 365 tenant:

1. **TLS & Hosting:** Build the frontend (`npm run build:frontend`) and host FastAPI behind Cloud Run, GKE Ingress, or NGINX with valid HTTPS certificates. FastAPI automatically serves `frontend/dist` on `/` when built.
2. **Restrict CORS:** Set `GEMINI_AGENT_CORS_ORIGINS` in `.env` to your exact production add-in origin and Microsoft 365 web hosts rather than `*`.
3. **Google Identity OAuth 2.0 + PKCE:** Create an Internal Web application OAuth 2.0 Client ID in GCP Console with redirect URI `https://<your-cloud-run-app>/auth/callback` (or `/api/auth/google/callback`), least-privilege scope `https://www.googleapis.com/auth/discoveryengine.assist.readwrite`, and set `GEMINI_AGENT_GOOGLE_CLIENT_ID`, `GEMINI_AGENT_GOOGLE_CLIENT_SECRET`, and `GEMINI_AGENT_TOKEN_ENC_KEY` (Fernet key).
4. **Shared Database & WebSocket Scale-Out:** For multi-instance Cloud Run / GKE deployments, swap SQLite (`db.py`) for Cloud SQL (PostgreSQL) and back `SessionHub` with Redis Pub/Sub.
5. **Manifest URLs:** Run `GEMINI_AGENT_PUBLIC_URL=https://<your-cloud-run-app> node scripts/build-production-manifests.mjs` (which preserves `accounts.google.com` in `<AppDomains>` / `validDomains`) and deploy via **Microsoft 365 Admin Center → Integrated Apps**.
6. **Gemini Enterprise IAM & Licences:** Grant each signed-in Google Workspace user a Gemini Enterprise licence and `roles/discoveryengine.user` (`discoveryengine.assistants.assist`) on the GCP project/engine.
