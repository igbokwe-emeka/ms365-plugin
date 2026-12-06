---
name: cre-underwriting-audit
title: CRE Underwriting & Formula Audit
category: CBRE CRE Skill Pack
apps: [excel, word, powerpoint]
slash_command: /cre-underwriting-audit
description: Audits institutional CRE underwriting workbooks (DCF, Rent Roll, Debt Sizing, JV Waterfall), stress-tests Exit Cap Rate & Rent Growth assumptions without breaking live Excel formulas, and emits clickable cell citations.
---

# CRE Underwriting & Formula Audit (CBRE Skill Pack)

## Objective
Validate commercial real estate underwriting workbooks (such as `CBRE_Institutional_CRE_Underwriting_Model.xlsm`) with zero formula corruption and full institutional precision.

## Mandatory Execution Rules
1. **Never overwrite formula cells with hardcoded values.** Only modify input cells (blue inputs such as `Assumptions_Scenarios!C6`, `E16:G25`) and preserve all downstream formulas (`INDEX`, `SUM`, `SUMPRODUCT`, `XIRR`, `DSCR`).
2. **Audit Formula Integrity**: Scan all sheets for `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, and circular reference warnings.
3. **Clickable Cell Citations**: Always reference exact sheet and cell coordinates in canonical syntax (e.g., `'Executive_Dashboard'!C36`, `'Assumptions_Scenarios'!C19`, `'Rent_Roll_Leases'!I24`).
4. **Institutional KPI Verification**: Always reconcile Going-In Cap Rate (`Year 1 NOI / Purchase Price`), Senior Debt Yield (`Year 1 NOI / Sized Senior Loan`), Min Hold DSCR, Unlevered IRR, Levered IRR, Equity Multiple, and LP Net IRR.
5. **Cross-App Handoff**: Publish updated KPI deltas into GeminiAgent Shared Context so Word IC Memos and PowerPoint SteerCo Decks automatically reflect the new scenario outputs.
