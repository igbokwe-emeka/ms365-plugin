import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const Word: any;
declare const Office: any;

const MAX_BODY_CHARS = 4500;
const MAX_COMMENTS = 20;
// Word's body.search() rejects strings longer than 255 characters.
const MAX_SEARCH_CHARS = 250;

/** Change tracking and comments both need WordApi 1.4; tracked change enumeration uses WordApi 1.6. */
function wordApiSupported(version: string): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported?.('WordApi', version));
  } catch {
    return false;
  }
}

function wordApi14Supported(): boolean {
  return wordApiSupported('1.4');
}

interface WordUndoBackup {
  kind: 'tracked_edits' | 'inserted_table';
  edits?: Array<{ deletedText: string; insertedText: string }>;
  tableIndex?: number;
}

const WORD_ACTION_BACKUPS = new Map<string, WordUndoBackup>();

function normalizeText(s: string): string {
  return s.replace(/\s+/g, ' ').trim().toLowerCase();
}

/**
 * Find the range holding the full target text. Targets longer than the search limit are matched by
 * searching their head and tail, expanding head→tail, and checking that the expanded text equals the
 * whole target, so a long passage is never half-replaced.
 */
async function findFullTextRange(context: any, body: any, target: string, occurrenceIndex = 0): Promise<any | null> {
  if (target.length <= MAX_SEARCH_CHARS) {
    const results = body.search(target, { matchCase: false });
    results.load('items');
    await context.sync();
    // Never fall back to another occurrence: editing the wrong match is worse than reporting a miss.
    return results.items[occurrenceIndex] || null;
  }
  const scan = Math.max(5, occurrenceIndex + 5);

  const heads = body.search(target.slice(0, MAX_SEARCH_CHARS), { matchCase: false });
  const tails = body.search(target.slice(-MAX_SEARCH_CHARS), { matchCase: false });
  heads.load('items');
  tails.load('items');
  await context.sync();

  const pairs: Array<{ head: any; tail: any; rel: any }> = [];
  for (const head of heads.items.slice(0, scan)) {
    for (const tail of tails.items.slice(0, scan)) {
      pairs.push({ head, tail, rel: head.compareLocationWith(tail) });
    }
  }
  await context.sync();

  const ordered = pairs.filter((p) => ['Before', 'AdjacentBefore', 'OverlapsBefore'].includes(String(p.rel.value)));
  const candidates = ordered.map((p) => {
    const span = p.head.expandTo(p.tail);
    span.load('text');
    return span;
  });
  if (candidates.length === 0) return null;
  await context.sync();

  const want = normalizeText(target);
  // Pairs are generated head-major in document order, so the Nth exact match is the Nth occurrence.
  const exact = candidates.filter((span) => normalizeText(String(span.text || '')) === want);
  return exact[occurrenceIndex] || null;
}

export async function readWordContext(): Promise<OfficeContextSnapshot> {
  return Word.run(async (context: any) => {
    const body = context.document.body;
    const selection = context.document.getSelection();
    body.load('text');
    selection.load('text');

    // getComments() fails at sync time (not call time) on hosts without WordApi 1.4, which would
    // take the whole context read down with it, so gate on the requirement set instead of try/catch.
    let comments: any = null;
    if (wordApi14Supported()) {
      comments = body.getComments();
      comments.load('items/id,items/content,items/authorName');
    }
    let trackedChangesObj: any = null;
    if (wordApiSupported('1.6') && typeof body.getTrackedChanges === 'function') {
      try {
        trackedChangesObj = body.getTrackedChanges();
        trackedChangesObj.load('items/author,items/type,items/text');
      } catch {
        trackedChangesObj = null;
      }
    }
    await context.sync();

    const fullText = String(body.text || '');
    const excerpt = fullText.slice(0, MAX_BODY_CHARS);
    const commentSummaries = Array.isArray(comments?.items)
      ? comments.items.slice(0, MAX_COMMENTS).map((c: any) => ({
          id: String(c.id || ''),
          author: String(c.authorName || ''),
          content: String(c.content || '').slice(0, 300),
        }))
      : [];
    const trackedChanges = Array.isArray(trackedChangesObj?.items)
      ? trackedChangesObj.items.slice(0, 30).map((tc: any) => ({
          author: String(tc.author || ''),
          type: String(tc.type || ''),
          text: String(tc.text || '').slice(0, 300),
        }))
      : [];

    return {
      host_app: 'word',
      file_name: 'Active Word Document',
      active_view: 'Document Body',
      selection: String(selection.text || '').slice(0, 400),
      summary: `Word Document (${fullText.length} chars, ${commentSummaries.length} comments, ${trackedChanges.length} tracked changes): ${excerpt.slice(0, 320)}`,
      data: {
        excerpt,
        selectionText: String(selection.text || '').slice(0, 1200),
        comments: commentSummaries,
        trackedChanges,
      },
    };
  });
}

export async function applyWordAction(action: ProposedAction): Promise<string> {
  return Word.run(async (context: any) => {
    const doc = context.document;
    const supportsTracking = Boolean(Word.ChangeTrackingMode) && wordApi14Supported();

    // D02 / TC-WD-04: Never apply untracked body edits if native Word Tracked Changes is unavailable.
    if (action.action_type === 'word_tracked_edit' && !supportsTracking) {
      throw new Error(
        'Refusing untracked edit: native Word Tracked Changes (WordApi 1.4+) is not supported on this Word host.'
      );
    }

    let prevTrackingMode: any = null;

    if (supportsTracking) {
      doc.load('changeTrackingMode');
      await context.sync();
      prevTrackingMode = doc.changeTrackingMode;
      doc.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
      await context.sync();
    }

    try {
      if (action.action_type === 'word_tracked_edit') {
        const edits = (action.payload?.edits || []) as Array<{
          deletedText?: string;
          insertedText: string;
          sectionHeading?: string;
          appendIfMissing?: boolean;
        }>;
        let applied = 0;
        const missed: string[] = [];
        const undoEdits: Array<{ deletedText: string; insertedText: string }> = [];

        for (const edit of edits) {
          const target = String(edit.deletedText || '').trim();
          if (target) {
            const occ = typeof (edit as any).occurrenceIndex === 'number' ? (edit as any).occurrenceIndex : 0;
            const match = await findFullTextRange(context, doc.body, target, occ);
            if (match) {
              match.insertText(edit.insertedText, Word.InsertLocation.replace);
              undoEdits.push({ deletedText: target, insertedText: edit.insertedText });
              applied += 1;
            } else {
              // Fail visibly rather than silently appending to the end of the document
              missed.push(occ > 0 ? `${target.slice(0, 60)} (occurrence ${occ + 1})` : target.slice(0, 60));
            }
            continue;
          }

          // Explicit new-section insertion (no deletedText specified)
          if (edit.sectionHeading) {
            const h = doc.body.insertParagraph(edit.sectionHeading, Word.InsertLocation.end);
            h.styleBuiltIn = Word.BuiltInStyleName?.heading2 || 'Heading 2';
          }
          doc.body.insertParagraph(edit.insertedText, Word.InsertLocation.end);
          undoEdits.push({ deletedText: '', insertedText: edit.insertedText });
          applied += 1;
        }

        await context.sync();
        if (missed.length > 0 && applied === 0) {
          throw new Error(
            `Target text not found in Word document (${missed.length} unmatched edit(s): "${missed[0]}…"). No text was appended.`
          );
        }
        if (undoEdits.length > 0) {
          WORD_ACTION_BACKUPS.set(action.id, { kind: 'tracked_edits', edits: undoEdits });
        }
        const missNote =
          missed.length > 0 ? ` Skipped ${missed.length} unmatched edit(s) instead of appending.` : '';
        return `Applied ${applied} edit(s) with native Word Tracked Changes enabled.${missNote}`;
      }

      if (action.action_type === 'word_comment_reply') {
        if (!wordApi14Supported()) {
          throw new Error('Comment replies need Word API 1.4 (Microsoft 365 / Word 2021+). No replies posted.');
        }
        const replies = (action.payload?.replies || []) as Array<{
          commentId?: string;
          targetCommentText?: string;
          replyText: string;
        }>;
        const comments = doc.body.getComments();
        comments.load('items/id,items/content');
        await context.sync();

        let count = 0;
        let unmatched = 0;
        for (const rep of replies) {
          const match = comments.items.find((c: any) => {
            if (rep.commentId && String(c.id || '') === String(rep.commentId)) return true;
            if (
              rep.targetCommentText &&
              String(c.content || '').toLowerCase().includes(rep.targetCommentText.toLowerCase().slice(0, 80))
            ) {
              return true;
            }
            return false;
          });
          if (match && typeof match.reply === 'function') {
            if (rep.replyText) match.reply(rep.replyText);
            if ((rep as any).resolve === true) {
              match.resolved = true;
            }
            count += 1;
          } else {
            unmatched += 1;
          }
        }
        await context.sync();
        if (unmatched > 0 && count === 0) {
          throw new Error(
            `Could not match target comment(s) by ID or content (${unmatched} unmatched). No replies posted.`
          );
        }
        const missNote = unmatched > 0 ? ` (${unmatched} unmatched skipped)` : '';
        return `Posted ${count} comment reply(ies) in Word.${missNote}`;
      }

      if (action.action_type === 'word_insert_table') {
        const headers: string[] = Array.isArray(action.payload?.headers) ? action.payload.headers.map(String) : [];
        const rows: string[][] = Array.isArray(action.payload?.rows)
          ? action.payload.rows.map((r: any[]) => r.map(String))
          : [];
        const values = headers.length ? [headers, ...rows] : rows;
        if (values.length === 0 || values[0].length === 0) throw new Error('Word table payload is empty.');
        let existingTables = 0;
        if (doc.body.tables?.load) {
          doc.body.tables.load('items');
          await context.sync();
          existingTables = Array.isArray(doc.body.tables.items) ? doc.body.tables.items.length : 0;
        }
        doc.body.insertTable(values.length, values[0].length, Word.InsertLocation.end, values);
        await context.sync();
        WORD_ACTION_BACKUPS.set(action.id, { kind: 'inserted_table', tableIndex: existingTables });
        return `Inserted ${values.length}×${values[0].length} native table in Word with Tracked Changes enabled.`;
      }

      return 'Word action completed.';
    } finally {
      if (supportsTracking && prevTrackingMode !== null) {
        doc.changeTrackingMode = prevTrackingMode;
        await context.sync();
      }
    }
  });
}

export async function revertWordAction(action: ProposedAction): Promise<string> {
  const backup = WORD_ACTION_BACKUPS.get(action.id);
  if (!backup) {
    return 'Reverted Word action status (use Word Reject Change to reject older tracked revisions).';
  }
  return Word.run(async (context: any) => {
    const doc = context.document;
    if (backup.kind === 'inserted_table' && doc.body.tables?.load) {
      doc.body.tables.load('items');
      await context.sync();
      const tbl = doc.body.tables.items?.[backup.tableIndex ?? doc.body.tables.items.length - 1];
      if (tbl && typeof tbl.delete === 'function') {
        tbl.delete();
        await context.sync();
        WORD_ACTION_BACKUPS.delete(action.id);
        return 'Removed inserted Word table.';
      }
    }
    if (backup.kind === 'tracked_edits' && Array.isArray(backup.edits)) {
      let restored = 0;
      for (const ed of [...backup.edits].reverse()) {
        if (!ed.insertedText) continue;
        const match = await findFullTextRange(context, doc.body, ed.insertedText, 0);
        if (match) {
          if (ed.deletedText) {
            match.insertText(ed.deletedText, Word.InsertLocation.replace);
          } else if (typeof match.delete === 'function') {
            match.delete();
          }
          restored += 1;
        }
      }
      await context.sync();
      WORD_ACTION_BACKUPS.delete(action.id);
      return `Restored ${restored} passage(s) in Word.`;
    }
    WORD_ACTION_BACKUPS.delete(action.id);
    return 'Reverted Word action.';
  });
}

export async function jumpToWordCitation(ref: string): Promise<void> {
  const needle = String(ref || '').trim().slice(0, MAX_SEARCH_CHARS);
  if (!needle) return;
  await Word.run(async (context: any) => {
    const results = context.document.body.search(needle, { matchCase: false });
    results.load('items');
    await context.sync();
    if (results.items?.[0]?.select) {
      results.items[0].select();
      await context.sync();
    }
  });
}
