import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const Word: any;

const MAX_BODY_CHARS = 4500;
const MAX_COMMENTS = 20;

export async function readWordContext(): Promise<OfficeContextSnapshot> {
  return Word.run(async (context: any) => {
    const body = context.document.body;
    const selection = context.document.getSelection();
    body.load('text');
    selection.load('text');

    let comments: any = null;
    try {
      comments = body.getComments();
      comments.load('items/id,items/content,items/authorName');
    } catch {
      comments = null;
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
    const supportsTracking = Boolean(Word.ChangeTrackingMode && doc.changeTrackingMode !== undefined);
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
            const results = doc.body.search(target.slice(0, 220), { matchCase: false });
            results.load('items');
            await context.sync();
            if (results.items.length > 0) {
              results.items[0].insertText(edit.insertedText, Word.InsertLocation.replace);
              applied += 1;
            } else {
              // Fail visibly rather than silently appending to the end of the document
              missed.push(target.slice(0, 60));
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
            match.reply(rep.replyText);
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

      return 'Word action completed.';
    } finally {
      if (supportsTracking && prevTrackingMode !== null) {
        doc.changeTrackingMode = prevTrackingMode;
        await context.sync();
      }
    }
  });
}
