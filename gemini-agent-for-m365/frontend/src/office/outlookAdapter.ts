import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const Office: any;

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\n/g, '<br/>');
}

function parseAppointmentWindow(payload: Record<string, any> | undefined): { start: Date; end: Date } {
  const rawStart = payload?.start ? new Date(String(payload.start)) : null;
  const start =
    rawStart && !Number.isNaN(rawStart.getTime())
      ? rawStart
      : (() => {
          const d = new Date();
          d.setDate(d.getDate() + 1);
          d.setHours(11, 0, 0, 0);
          return d;
        })();

  const rawEnd = payload?.end ? new Date(String(payload.end)) : null;
  const durationMins = Number(payload?.durationMinutes || 30);
  const end =
    rawEnd && !Number.isNaN(rawEnd.getTime()) && rawEnd > start
      ? rawEnd
      : new Date(start.getTime() + Math.max(15, durationMins) * 60 * 1000);

  return { start, end };
}

export async function readOutlookContext(): Promise<OfficeContextSnapshot> {
  const item = Office?.context?.mailbox?.item;
  if (!item) {
    return {
      host_app: 'outlook',
      file_name: 'Outlook Mailbox',
      active_view: 'Inbox',
      selection: '',
      summary: 'Outlook Mailbox connected.',
      data: {},
    };
  }

  const bodyText: string = await new Promise((resolve) => {
    if (item.body?.getAsync) {
      item.body.getAsync(Office.CoercionType.Text, (res: any) => {
        resolve(res?.status === Office.AsyncResultStatus.Succeeded ? String(res.value || '') : '');
      });
    } else {
      resolve('');
    }
  });

  const subject = typeof item.subject === 'string' ? item.subject : '';
  const sender = item.from?.displayName || item.from?.emailAddress || '';
  const toList = Array.isArray(item.to)
    ? item.to.map((r: any) => r?.emailAddress || r?.displayName).filter(Boolean)
    : [];
  const ccList = Array.isArray(item.cc)
    ? item.cc.map((r: any) => r?.emailAddress || r?.displayName).filter(Boolean)
    : [];
  const attachments = Array.isArray(item.attachments)
    ? item.attachments.map((a: any) => ({
        id: String(a?.id || ''),
        name: String(a?.name || ''),
        contentType: String(a?.contentType || ''),
        size: Number(a?.size || 0),
      }))
    : [];

  return {
    host_app: 'outlook',
    file_name: subject || 'Outlook Thread',
    active_view: sender ? `From: ${sender}` : 'Active Email',
    selection: subject,
    summary: `Subject: ${subject} | From: ${sender} | Attachments: ${attachments.length} | Body: ${bodyText.slice(0, 420)}`,
    data: {
      subject,
      sender,
      to: toList,
      cc: ccList,
      conversationId: String(item.conversationId || ''),
      itemId: String(item.itemId || ''),
      attachments,
      body: bodyText.slice(0, 4000),
    },
  };
}

export async function applyOutlookAction(action: ProposedAction): Promise<string> {
  const mailbox = Office?.context?.mailbox;
  if (!mailbox) return 'Outlook mailbox unavailable.';

  // SAFETY GUARANTEE: Always open native compose form — NEVER auto-send!
  if (action.action_type === 'outlook_draft_reply') {
    const bodyHtml = escapeHtml(String(action.payload?.body || ''));
    const useReplyAll = Boolean(action.payload?.replyAll);
    if (useReplyAll && mailbox.item?.displayReplyAllForm) {
      mailbox.item.displayReplyAllForm({ htmlBody: bodyHtml });
      return 'Opened draft reply-all in Outlook compose form — waiting for you to review and click Send.';
    }
    if (!useReplyAll && mailbox.item?.displayReplyForm) {
      mailbox.item.displayReplyForm({ htmlBody: bodyHtml });
      return 'Opened draft reply in Outlook compose form — waiting for you to review and click Send.';
    }
    if (mailbox.item?.displayReplyAllForm) {
      mailbox.item.displayReplyAllForm({ htmlBody: bodyHtml });
      return 'Opened draft reply in Outlook compose form — waiting for you to review and click Send.';
    }
    if (mailbox.displayNewMessageForm) {
      mailbox.displayNewMessageForm({
        toRecipients: action.payload?.to || [],
        ccRecipients: action.payload?.cc || [],
        subject: action.payload?.subject || '',
        htmlBody: bodyHtml,
      });
      return 'Opened new draft email in Outlook compose form — waiting for you to click Send.';
    }
  }

  if (action.action_type === 'outlook_schedule_meeting' && mailbox.displayNewAppointmentForm) {
    const { start, end } = parseAppointmentWindow(action.payload);
    mailbox.displayNewAppointmentForm({
      requiredAttendees: action.payload?.attendees || [],
      subject: action.payload?.subject || 'Review Meeting',
      location: action.payload?.location || 'Microsoft Teams',
      body: action.payload?.agenda || '',
      start,
      end,
    });
    return `Opened draft calendar invite (${start.toISOString()}) in Outlook — waiting for you to review and click Send.`;
  }

  return 'Outlook draft staged.';
}
