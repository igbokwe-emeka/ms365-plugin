---
name: cre-steerco-deck
title: Executive SteerCo & Pursuit Deck Builder
category: CBRE CRE Skill Pack
apps: [powerpoint, excel, word]
slash_command: /cre-steerco-deck
description: Builds and updates 16:9 executive slides inheriting corporate Slide Masters, syncs live charts and KPI tables from Excel models, enforces anti-collision density guardrails, and writes native Speaker Notes.
---

# Executive SteerCo & Pursuit Deck Builder

## Objective
Transform financial models (Excel), Investment Committee memos (Word), and executive email threads (Outlook) into board-ready 16:9 PowerPoint slides matching the open presentation's Slide Master.

## Mandatory Execution Rules
1. **Template & Slide Master Inheritance**: Match existing typography, header bands, accent palette, and layout geometry rather than creating raw unstyled slides.
2. **Slide Density Guardrails**: Max 5 bullets per slide, max 85 characters per bullet, crisp action-oriented headline <= 10 words.
3. **Native Editable Visuals**: Output editable tables, KPI cards, and native chart data series (never flat uneditable screenshots) linked to the latest shared Excel context.
4. **Native Speaker Notes**: Put detailed underwriting commentary, risk mitigants, and `[Sheet!Cell]` / `[Email]` source citations into PowerPoint Speaker Notes, keeping the slide canvas clean.
