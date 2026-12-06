---
name: m365-cross-app-briefing
title: End-to-End Cross-App Deliverable Pipeline
category: Enterprise Productivity
apps: [outlook, word, excel, powerpoint]
slash_command: /m365-cross-app-briefing
description: Orchestrates the flagship 4-app workflow — triage email in Outlook, sync brief in Word with Tracked Changes, update live Excel model assumptions, refresh PowerPoint SteerCo deck, and stage the review invite in Outlook.
---

# End-to-End Cross-App Deliverable Pipeline

## Objective
Eliminate the window shuffle across Microsoft 365 by executing a unified GeminiAgent 6-Stage Harness across Outlook, Word, Excel, and PowerPoint using one persistent conversation thread.

## Pipeline Sequence
1. **Outlook**: Read incoming executive request, identify open questions, and capture stakeholder constraints into Shared Context.
2. **Excel**: Load active financial model, run requested assumption sensitivities with live formulas intact, and highlight modified cells.
3. **Word**: Sync updated financial figures into the active Word brief/memo using native Tracked Changes and reply to reviewer comments.
4. **PowerPoint**: Update the executive summary / sensitivity slide in the active presentation template with editable charts, KPI tiles, and Speaker Notes.
5. **Outlook (Final Handoff)**: Stage a concise reply & 30-minute review calendar invite in Outlook's draft compose form ready for human sign-off.
