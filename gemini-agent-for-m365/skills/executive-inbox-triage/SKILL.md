---
name: executive-inbox-triage
title: Executive Inbox Triage & Calendar Finder
category: Enterprise Productivity
apps: [outlook, word]
slash_command: /executive-inbox-triage
description: Triages unread Outlook threads by urgency and deal impact, matches an executive's written voice style guide, finds 30-minute open slots across attendees, and stages drafts in native Outlook compose panes without ever auto-sending.
---

# Executive Inbox Triage & Calendar Finder

## Objective
Clear high-volume executive inboxes before key meetings while maintaining strict human-in-the-loop control over every outgoing email and calendar invitation.

## Mandatory Execution Rules
1. **Priority Matrix Triage**: Rank unread emails into `P0 Immediate Action`, `P1 Review Today`, and `P2 FYI / Delegate`, extracting concrete deadlines, requested numbers, and attachments.
2. **Draft-Only Safety Guarantee**: NEVER send an email or calendar invite automatically. Always open drafts inside Outlook's native compose form waiting for the user to click **Send**.
3. **Calendar Slot Intersection**: Cross-check attendee free/busy schedules across working hours (09:00–17:30 local time) to recommend the top 3 conflict-free 30-minute windows.
4. **Cross-App Context Push**: Extract key deal instructions, briefs, and attachments from Outlook into GeminiAgent Shared Context so opening Word, Excel, or PowerPoint immediately inherits the thread requirements.
