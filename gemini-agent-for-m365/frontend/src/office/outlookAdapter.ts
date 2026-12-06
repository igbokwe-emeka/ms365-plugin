import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const Office: any;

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

  return {
    host_app: 'outlook',
    file_name: subject || 'Outlook Thread',
    active_view: sender ? `From: ${sender}` : 'Active Email',
    selection: subject,
    summary: `Subject: ${subject} | From: ${sender} | Body: ${bodyText.slice(0, 420)}`,
    data: { subject, sender, body: bodyText.slice(0, 2000) },
  };
}

export async function applyOutlookAction(action: ProposedAction): Promise<string> {
  const mailbox = Office?.context?.mailbox;
  if (!mailbox) return 'Outlook mailbox unavailable.';

  // SAFETY GUARANTEE: Always open native compose form — NEVER auto-send!
  if (action.action_type === 'outlook_draft_reply') {
    const bodyHtml = String(action.payload?.body || '').replace(/\n/g, '<br/>');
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
    const start = new Date();
    start.setDate(start.getDate() + 1);
    start.setHours(11, 0, 0, 0);
    const end = new Date(start.getTime() + 30 * 60 * 1000);
    mailbox.displayNewAppointmentForm({
      requiredAttendees: action.payload?.attendees || [],
      subject: action.payload?.subject || 'Review Meeting',
      location: action.payload?.location || 'Microsoft Teams',
      body: action.payload?.agenda || '',
      start,
      end,
    });
    return 'Opened draft calendar invite in Outlook — waiting for you to review and click Send.';
  }

  return 'Outlook draft staged.';
}
