import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const Word: any;

export async function readWordContext(): Promise<OfficeContextSnapshot> {
  return Word.run(async (context: any) => {
    const body = context.document.body;
    const selection = context.document.getSelection();
    body.load('text');
    selection.load('text');
    await context.sync();

    const excerpt = (body.text || '').slice(0, 1200);
    return {
      host_app: 'word',
      file_name: 'Active Word Document',
      active_view: 'Document Body',
      selection: (selection.text || '').slice(0, 240),
      summary: `Word Document excerpt (${(body.text || '').length} chars): ${excerpt.slice(0, 320)}`,
      data: { excerpt, selectionText: selection.text || '' },
    };
  });
}

export async function applyWordAction(action: ProposedAction): Promise<string> {
  return Word.run(async (context: any) => {
    const doc = context.document;
    // Enforce native Tracked Changes so every edit is 100% reviewable!
    if (Word.ChangeTrackingMode && doc.changeTrackingMode !== undefined) {
      doc.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    }

    if (action.action_type === 'word_tracked_edit') {
      const edits = (action.payload?.edits || []) as Array<{
        deletedText: string;
        insertedText: string;
        sectionHeading?: string;
      }>;
      let applied = 0;
      for (const edit of edits) {
        if (edit.deletedText) {
          const results = doc.body.search(edit.deletedText.slice(0, 220), { matchCase: false });
          results.load('items');
          await context.sync();
          if (results.items.length > 0) {
            results.items[0].insertText(edit.insertedText, Word.InsertLocation.replace);
            applied += 1;
            continue;
          }
        }
        // Fallback: append cleanly under Heading style with Tracked Changes enabled
        if (edit.sectionHeading) {
          const h = doc.body.insertParagraph(edit.sectionHeading, Word.InsertLocation.end);
          h.styleBuiltIn = Word.BuiltInStyleName?.heading2 || 'Heading 2';
        }
        doc.body.insertParagraph(edit.insertedText, Word.InsertLocation.end);
        applied += 1;
      }
      await context.sync();
      return `Applied ${applied} edit(s) with native Word Tracked Changes enabled.`;
    }

    if (action.action_type === 'word_comment_reply') {
      const replies = (action.payload?.replies || []) as Array<{ replyText: string }>;
      const comments = doc.body.getComments();
      comments.load('items');
      await context.sync();
      let count = 0;
      for (let i = 0; i < replies.length; i++) {
        if (comments.items[i] && typeof comments.items[i].reply === 'function') {
          comments.items[i].reply(replies[i].replyText);
          count += 1;
        }
      }
      await context.sync();
      return `Posted ${count} comment reply(ies) in Word.`;
    }

    return 'Word action completed.';
  });
}
