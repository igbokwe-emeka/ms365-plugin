# Sobi for Microsoft 365

**Work without the window shuffle — powered by Gemini Agent (Sobi) in GCP project `igbokwe-gemini`.**

Sobi for Microsoft 365 is the Google Cloud **Gemini Agent (Sobi)** equivalent of **Claude for Microsoft 365**: a unified Office Add-in suite (`Excel`, `PowerPoint`, `Word`, `Outlook`), a stateful cross-app orchestration server wired to **Gemini Agent (Sobi)** (`igbokwe-gemini` / `sobi-14297733229723831393` via Vertex AI `v1beta1` Interactions API), a portable `SKILL.md` registry pre-loaded with a **CBRE CRE Skill Pack**, and an interactive 4-app browser simulator loaded live with your workspace's real `.xlsm` underwriting model and `.pptx` deck.

---

## Feature Parity Matrix: Claude for Microsoft 365 → Gemini Agent (Sobi) for Microsoft 365

| Capability | Claude for Microsoft 365 | Gemini Agent (Sobi) for Microsoft 365 |
| :--- | :--- | :--- |
| **Office Apps Supported** | Excel, PowerPoint, Word, Outlook | **Excel, PowerPoint, Word, Outlook** (Unified JSON Manifest + Classic XML Manifests) |
| **One Shared Cross-App Conversation** | Shared sidebar memory across all 4 apps | **Stateful Sobi Interactions API (`previous_interaction_id`) + SQLite/WebSocket live sync** across every open Office Task Pane & Simulator tab |
| **Excel Intelligence** | Ask any cell, live formula edits, highlighted diffs, cell citations | **Real `Excel.run()` adapter + sheet/cell protection guard**, amber diff highlights, clickable `'Sheet'!Cell` citations, 0-error formula audit, 135-asset bulk deferral |
| **Word Redlining** | Native Tracked Changes, comment replies, preserve styles | **Real `Word.run()` with `Word.ChangeTrackingMode.trackAll`**, inline Accept/Reject redlines, margin comment replies, corporate heading styles |
| **PowerPoint Builder** | Inherit Slide Master, edit selected slides, native charts | **Real `PowerPoint.run()` adapter**, 16:9 Slide Master inheritance, native SVG/OpenXML charts & tables, native Speaker Notes (`notesSlideN.xml`) |
| **Outlook Safety & Calendar** | Inbox triage, free/busy finder, draft-only compose | **Real `Office.context.mailbox` adapter**, P0/P1/P2 triage, conflict-free calendar intersection, **strict Draft-Only compose (never auto-sends)** |
| **Reusable Skills** | Save repeatable workflows as Skills across all 4 apps | **Open-standard `SKILL.md` Registry** (`/cre-underwriting-audit`, `/cre-ic-memo-redline`, `/cre-steerco-deck`, `/executive-inbox-triage`, plus in-app Skill Builder) |
| **Drop Any Document** | Drop PDF/doc into any sidebar, readable across apps | **Cross-app document drag-and-drop** (`.pdf`, `.docx`, `.xlsx`, `.pptx`, `.eml`, `.csv`, `.txt`) indexed into shared session memory |
| **Voice Dictation & Connectors** | Sidebar dictation + external connectors | **Web Speech API dictation** + Enterprise Connectors (`M365 Graph MCP`, `BigQuery CRE MCP`, `Workspace Mount`, `Sobi Sandbox`, `NotebookLM Enterprise`) |
| **Cloud Backend & Security** | Bedrock / Foundry / Vertex credentials | **Gemini Agent (Sobi)** (`igbokwe-gemini` Interactions API + AgentService), `Vertex AI (ADC)`, `Gemini API`, & `Sobi Sandbox/Demo`, with Zero Data Retention & Audit Log |

---

## Quick Start (Instant 4-App Interactive Demo)

```bash
cd sobi-for-m365
chmod +x start.sh
bash ./start.sh
```

Then open **`http://127.0.0.1:5173/`** (or **`https://localhost:3000/`** with `--https`) in Chrome/Edge/Safari!

### Try the Flagship 4-App Cross-App Journey:
1. **Outlook:** Click *"Triage my unread inbox & stage Elena reply"* → Sobi prioritizes Elena Vance's IC deadline, Marcus Reid's Debt Yield note, and Priya Nair's leasing update, and stages a **Draft-Only** reply + Monday 11:00–11:30 AM calendar invite.
2. **Excel:** Switch to **Excel** (live-loaded with `CBRE_Institutional_CRE_Underwriting_Model.xlsm`) → Click *"Stress-test +25 bps Exit Cap"* → Review the diff table, click **Apply & Highlight Cells** (blue input `E19` updates, formulas stay intact!), or click any cell citation (`'Assumptions_Scenarios'!E19`) to jump straight to that cell.
3. **Word:** Switch to **Word** → Click *"Redline IC Memo Sec 2–3 with Tracked Changes"* → Notice Sobi automatically carries the `6.50%` Exit Cap (`14.52%` Levered IRR, `1.66x` DSCR) from Excel and Marcus's `10.96%` Debt Yield from Outlook → Click **Apply with Tracked Changes**, then individually **Accept** or **Reject** redlines inline!
4. **PowerPoint:** Switch to **PowerPoint** → Click *"Refresh Slide 2 SteerCo Deck in template"* → Sobi updates Slide 2 with live KPI tiles, 5-column scenario matrix, grouped bar chart, and native Speaker Notes. Click **Export .pptx** (or `.xlsx` / `.docx`) anytime to download a real QA-verified Office file!

---

## Connecting Gemini Agent (Sobi) Credentials (`igbokwe-gemini`)

Click the **Settings gear (⚙)** in the Sobi sidebar (or set environment variables before starting):

- **Gemini Agent (Sobi) — Default:** Uses GCP project **`igbokwe-gemini`**, location **`global`**, Agent ID **`sobi-14297733229723831393`**, and model **`gemini-3.8-flash`** (or `gemini-3.1-pro-preview` / `gemini-4-argon`) via the Vertex AI `v1beta1` stateful **Interactions API** (`store: true` + `previous_interaction_id`).
- **Vertex AI (Enterprise ADC):** Select `Google Cloud Vertex AI`, enter your `GCP Project ID` and region, and authenticate locally with `gcloud auth login` / `gcloud auth application-default login`.
- **Gemini API:** Select `Google Gemini API` and paste your `GEMINI_API_KEY`.

---

## Sideloading into Real Microsoft Excel, PowerPoint, Word & Outlook

Real Office.js manifests live in [`manifests/`](./manifests/) (and are downloadable directly inside the **Settings → Install in Microsoft 365** tab):

1. **Organization-Wide Deployment (M365 Admin Center):**
   Upload `manifests/unified-manifest.json` in **Microsoft 365 Admin Center → Settings → Integrated Apps → Upload custom apps** to deploy Sobi across Excel, PowerPoint, Word, and Outlook simultaneously.
2. **Local Developer Sideloading (macOS Desktop Excel / Word / PowerPoint):**
   - Run the automated cert + WEF sideload setup script:
     ```bash
     npm run setup:macos-excel
     ```
   - Trust the generated local Root CA once in macOS Login Keychain (so Excel's WKWebView trusts `https://localhost:3000`):
     ```bash
     security add-trusted-cert -r trustRoot -k ~/Library/Keychains/login.keychain-db "$(pwd)/certs/sobi-local-ca.pem"
     ```
   - Start Sobi over HTTPS (`https://localhost:3000/taskpane.html`):
     ```bash
     npm run dev:https
     ```
   - Open Microsoft Excel → **Insert → Add-ins → My Add-ins → Sobi for Microsoft 365** (or click **Ask Sobi** on the Home ribbon).

---

## Automated Testing (Backend 12-Suite CBRE Plan + Playwright UI E2E)

```bash
npm run test:backend   # 15 pytest suites (Suites A-L + F1-F8 CBRE benchmark workbooks)
npm run typecheck      # TypeScript strict check
npm run test:e2e       # Playwright Chrome E2E suite against https://localhost:3000
```

---

## Architecture Overview

```text
sobi-for-m365/
├── docs/EXCEL_TEST_PLAN.md     # 65-case CBRE & Claude M365 Parity Excel Master Test Plan
├── scripts/                    # macOS Desktop Excel HTTPS cert & WEF sideload automation
├── manifests/                  # Real M365 Unified JSON + XML Add-in Manifests
├── skills/                     # Portable SKILL.md Registry (CBRE CRE + Enterprise)
├── backend/                    # FastAPI + SQLite + WebSockets + Multi-Mode Gemini/Sobi Engine
│   ├── app/main.py             # REST + WS cross-app sync + ACL sharing + OpenXML export + Audit Log
│   ├── app/excel_intelligence.py # Sheet protection, 200-tab bulk edit, colour-programme, VBA->Formulas
│   ├── app/sobi_engine.py      # Gemini Agent (Sobi) igbokwe-gemini Interactions API / Vertex AI / Sobi Sandbox
│   ├── app/workspace_loader.py # Real openpyxl (.xlsm) & python-pptx (.pptx) workspace reader
│   └── tests/                  # 15 automated pytest suites + synthetic CBRE benchmark fixtures (F2-F8)
└── frontend/                   # React 19 + TypeScript + Vite + Playwright E2E
    ├── taskpane.html           # Real Office.js Add-in Task Pane entrypoint
    ├── index.html              # Interactive 4-App M365 Workbench Simulator
    ├── e2e/                    # Playwright Chrome UI regression suite
    └── src/office/             # Real Excel.run (protection/bulk/color/revert), Word, PPT & Mailbox adapters
```
