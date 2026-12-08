/**
 * Browser-side Microsoft Graph client for Outlook (FR-OL-1..7, NFR-SEC-2/3).
 *
 * Security invariants:
 * - Graph access tokens live ONLY in the browser (never sent to the GeminiAgent backend).
 * - Requested scopes are strictly least-privilege: Mail.ReadWrite, Calendars.Read, User.Read, offline_access.
 * - Mail.Send is NEVER requested or used.
 * - Bulk mailbox reads are capped at 25 messages per call (FR-OL-2).
 */

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
const GRAPH_TOKEN_KEY = 'geminiAgentMsGraphToken';
export const GRAPH_SCOPES = ['Mail.ReadWrite', 'Calendars.Read', 'User.Read', 'offline_access'] as const;

export function getGraphAccessToken(): string {
  try {
    return window.localStorage.getItem(GRAPH_TOKEN_KEY) || '';
  } catch {
    return '';
  }
}

export function setGraphAccessToken(token: string): void {
  try {
    if (token) window.localStorage.setItem(GRAPH_TOKEN_KEY, token);
    else window.localStorage.removeItem(GRAPH_TOKEN_KEY);
  } catch {
    // ignore storage errors in restricted webviews
  }
}

async function graphFetch<T = any>(path: string, init?: RequestInit): Promise<{ ok: true; data: T } | { ok: false; error: string }> {
  const token = getGraphAccessToken();
  if (!token) {
    return {
      ok: false,
      error:
        'Microsoft Graph is not signed in. Connect an Entra ID Graph token (scopes: Mail.ReadWrite, Calendars.Read, User.Read) in the browser to enable mailbox search, thread reading, and free/busy.',
    };
  }
  try {
    const res = await fetch(`${GRAPH_BASE}${path}`, {
      ...init,
      headers: {
        Authorization: `Bearer ${token}`,
        'Content-Type': 'application/json',
        ...(init?.headers || {}),
      },
    });
    if (!res.ok) {
      const errText = await res.text().catch(() => res.statusText);
      return { ok: false, error: `Graph API ${res.status}: ${errText.slice(0, 240)}` };
    }
    return { ok: true, data: (await res.json()) as T };
  } catch (err: any) {
    return { ok: false, error: `Graph request failed: ${err?.message || String(err)}` };
  }
}

export async function graphSearchMailbox(query: string, top = 15): Promise<Record<string, any>> {
  const safeTop = Math.max(1, Math.min(25, Number(top) || 15));
  const cleanQuery = String(query || '').replace(/"/g, '\\"');
  const res = await graphFetch<{ value: any[] }>(
    `/me/messages?$search="${encodeURIComponent(cleanQuery)}"&$top=${safeTop}&$select=id,conversationId,subject,from,receivedDateTime,bodyPreview,hasAttachments`,
    { headers: { ConsistencyLevel: 'eventual' } }
  );
  if (!res.ok) return res;
  const messages = (res.data.value || []).map((m) => ({
    id: m.id,
    conversationId: m.conversationId,
    subject: m.subject || '',
    from: m.from?.emailAddress?.address || m.from?.emailAddress?.name || '',
    receivedDateTime: m.receivedDateTime || '',
    snippet: String(m.bodyPreview || '').slice(0, 320),
    hasAttachments: Boolean(m.hasAttachments),
  }));
  return { ok: true, count: messages.length, cap: 25, messages };
}

export async function graphReadMailThread(conversationId: string): Promise<Record<string, any>> {
  if (!conversationId) {
    return { ok: false, error: 'No conversationId available for the active email.' };
  }
  const safeId = conversationId.replace(/'/g, "''");
  const res = await graphFetch<{ value: any[] }>(
    `/me/messages?$filter=conversationId eq '${encodeURIComponent(safeId)}'&$top=20&$select=id,subject,from,toRecipients,receivedDateTime,bodyPreview,body`
  );
  if (!res.ok) return res;
  const messages = (res.data.value || []).map((m) => ({
    id: m.id,
    subject: m.subject || '',
    from: m.from?.emailAddress?.address || '',
    receivedDateTime: m.receivedDateTime || '',
    bodyText: String(m.body?.content || m.bodyPreview || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 1200),
  }));
  return { ok: true, conversationId, count: messages.length, messages };
}

export async function graphFindMeetingTimes(
  attendees: string[],
  durationMinutes = 30,
  startIso?: string,
  endIso?: string
): Promise<Record<string, any>> {
  const now = new Date();
  const start = startIso ? new Date(startIso) : new Date(now.getTime() + 24 * 3600 * 1000);
  const end = endIso ? new Date(endIso) : new Date(start.getTime() + 5 * 24 * 3600 * 1000);
  const mins = Math.max(15, Math.min(240, Number(durationMinutes) || 30));

  const res = await graphFetch<{ meetingTimeSuggestions: any[]; emptySuggestionsReason?: string }>(
    '/me/findMeetingTimes',
    {
      method: 'POST',
      body: JSON.stringify({
        attendees: attendees.map((email) => ({
          type: 'required',
          emailAddress: { address: email },
        })),
        timeConstraint: {
          activityDomain: 'work',
          timeSlots: [
            {
              start: { dateTime: start.toISOString(), timeZone: 'UTC' },
              end: { dateTime: end.toISOString(), timeZone: 'UTC' },
            },
          ],
        },
        meetingDuration: `PT${mins}M`,
        maxCandidates: 5,
      }),
    }
  );
  if (!res.ok) return res;
  const slots = (res.data.meetingTimeSuggestions || []).map((s) => ({
    start: s.meetingTimeSlot?.start?.dateTime,
    end: s.meetingTimeSlot?.end?.dateTime,
    confidence: s.confidence,
    attendeeAvailability: (s.attendeeAvailability || []).map((a: any) => ({
      email: a.attendee?.emailAddress?.address,
      availability: a.availability,
    })),
  }));
  return { ok: true, slots, emptyReason: res.data.emptySuggestionsReason || '' };
}

export async function graphReadMailAttachments(messageId: string): Promise<Record<string, any>> {
  if (!messageId) {
    return { ok: false, error: 'No messageId available for the active email.' };
  }
  const res = await graphFetch<{ value: any[] }>(
    `/me/messages/${encodeURIComponent(messageId)}/attachments?$select=id,name,contentType,size`
  );
  if (!res.ok) return res;
  const attachments = (res.data.value || []).map((a) => ({
    id: a.id,
    name: a.name || '',
    contentType: a.contentType || '',
    size: a.size || 0,
    supportedInline: /\.(docx|xlsx|txt|csv|md)$/i.test(String(a.name || '')),
  }));
  return { ok: true, messageId, attachments };
}
