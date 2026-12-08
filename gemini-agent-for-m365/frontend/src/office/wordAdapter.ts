import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const Word: any;
declare const Office: any;

const MAX_BODY_CHARS = 4500;
const MAX_COMMENTS = 20;
// Word's body.search() rejects strings longer than 255 characters.
const MAX_SEARCH_CHARS = 250;

/** Change tracking and comments both need WordApi 1.4. Check the requirement set; never read an unloaded property. */
function wordApi14Supported(): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported?.('WordApi', '1.4'));
  } catch {
    return false;
  }
}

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

    return {
      host_app: 'word',
      file_name: 'Active Word Document',
      active_view: 'Document Body',
      selection: String(selection.text || '').slice(0, 400),
      summary: `Word Document (${fullText.length} chars, ${commentSummaries.length} comments): ${excerpt.slice(0, 320)}`,
      data: {
        excerpt,
        selectionText: String(selection.text || '').slice(0, 1200),
        comments: commentSummaries,
      },
    };
  });
}

export async function applyWordAction(action: ProposedAction): Promise<string> {
  return Word.run(async (context: any) => {
    const doc = context.document;
    const supportsTracking = Boolean(Word.ChangeTrackingMode) && wordApi14Supported();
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

        for (const edit of edits) {
          const target = String(edit.deletedText || '').trim();
          if (target) {
            const occ = typeof (edit as any).occurrenceIndex === 'number' ? (edit as any).occurrenceIndex : 0;
            const match = await findFullTextRange(context, doc.body, target, occ);
            if (match) {
              match.insertText(edit.insertedText, Word.InsertLocation.replace);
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
          applied += 1;
        }

        await context.sync();
        if (missed.length > 0 && applied === 0) {
          throw new Error(
            `Target text not found in Word document (${missed.length} unmatched edit(s): "${missed[0]}…"). No text was appended.`
          );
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
        doc.body.insertTable(values.length, values[0].length, Word.InsertLocation.end, values);
        await context.sync();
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
