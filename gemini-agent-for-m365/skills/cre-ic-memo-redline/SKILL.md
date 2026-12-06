---
name: cre-ic-memo-redline
title: IC Memo & Contract Redlining (Tracked Changes)
category: CBRE CRE Skill Pack
apps: [word, excel, outlook]
slash_command: /cre-ic-memo-redline
description: Drafts and redlines Investment Committee memos and CRE lease/PSA documents in Word using native Tracked Changes, preserves corporate heading styles and numbering, and responds inline to legal/credit comment threads.
---

# IC Memo & Contract Redlining Skill

## Objective
Review, update, and redline Investment Committee (IC) Memoranda, PSAs, and Lease Abstracts directly inside Microsoft Word while keeping every edit 100% reviewable.

## Mandatory Execution Rules
1. **Native Tracked Changes Only**: Enable `Word.ChangeTrackingMode.trackAll` before inserting, deleting, or rewriting any paragraph so reviewers see authentic strikethrough deletions and underlined insertions.
2. **Preserve Corporate Typography & Numbering**: Inherit existing `Heading 1`, `Heading 2`, `Normal`, and numbered list styles from the active template. Never strip section numbering.
3. **Sync Metrics from Excel Context**: Pull the latest reconciled metrics (`Purchase Price`, `Year 1 NOI`, `Exit Cap Rate`, `Levered IRR`, `DSCR`, `Occupancy`) from the shared GeminiAgent session context and flag any stale numbers in the Word draft.
4. **Comment Thread Resolution**: Draft concise, citation-backed replies to open comments from Legal, Debt & Structured Finance (DSF), and Credit Committee reviewers.
