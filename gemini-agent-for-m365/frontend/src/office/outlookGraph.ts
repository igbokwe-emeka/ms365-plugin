/**
 * Browser-side Microsoft Graph client for Outlook (FR-OL-1..7, NFR-SEC-2/3).
 *
 * Security invariants:
 * - Graph access tokens live ONLY in the browser (never sent to the GeminiAgent backend).
 * - Requested scopes are strictly least-privilege: Mail.ReadWrite, Calendars.Read, User.Read, offline_access.
 * - Mail.Send is NEVER requested or used.
 * - Bulk mailbox reads are capped at 25 messages per call (FR-OL-2).
 */

import { acquireGraphTokenSilent } from './graphAuth';

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
export const GRAPH_SCOPES = ['Mail.ReadWrite', 'Calendars.Read', 'User.Read', 'offline_access'] as const;

async function graphFetch<T = any>(path: string, init?: RequestInit): Promise<{ ok: true; data: T } | { ok: false; error: string }> {
  let token: string;
  try {
    token = await acquireGraphTokenSilent(GRAPH_SCOPES);
  } catch (err: any) {
    return { ok: false, error: err?.message || 'Microsoft Graph is not signed in.' };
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

const MAX_INLINE_ATTACHMENT_BYTES = 5 * 1024 * 1024;

async function extractOpenXmlTextFromZipBytes(bytes: Uint8Array, targetPrefix: string): Promise<string> {
  // Minimal browser-native ZIP local-file-header reader using DecompressionStream('deflate-raw')
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const decoder = new TextDecoder();
  const texts: string[] = [];
  let offset = 0;
  while (offset + 30 <= bytes.length) {
    if (view.getUint32(offset, true) !== 0x04034b50) break;
    const method = view.getUint16(offset + 8, true);
    const compSize = view.getUint32(offset + 18, true);
    const nameLen = view.getUint16(offset + 26, true);
    const extraLen = view.getUint16(offset + 28, true);
    const name = decoder.decode(bytes.subarray(offset + 30, offset + 30 + nameLen));
    const dataStart = offset + 30 + nameLen + extraLen;
    const dataEnd = dataStart + compSize;
    if (dataEnd > bytes.length) break;
    if (name.startsWith(targetPrefix) && name.endsWith('.xml')) {
      try {
        let xmlBytes: Uint8Array | null = null;
        if (method === 0) {
          xmlBytes = bytes.subarray(dataStart, dataEnd);
        } else if (method === 8 && typeof DecompressionStream !== 'undefined') {
          const ds = new DecompressionStream('deflate-raw');
          const writer = ds.writable.getWriter();
          writer.write(new Uint8Array(bytes.subarray(dataStart, dataEnd)));
          writer.close();
          const buf = await new Response(ds.readable).arrayBuffer();
          xmlBytes = new Uint8Array(buf);
        }
        if (xmlBytes) {
          const xmlStr = decoder.decode(xmlBytes);
          const stripped = xmlStr.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
          if (stripped) texts.push(stripped);
        }
      } catch {
        // skip unreadable entry
      }
    }
    offset = dataEnd;
  }
  return texts.join('\n').slice(0, 8000);
}

async function decodeAttachmentText(name: string, contentBytesB64: string | undefined): Promise<string> {
  if (!contentBytesB64) return '';
  try {
    const bin = atob(contentBytesB64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    if (/\.(txt|csv|md|json)$/i.test(name)) {
      return new TextDecoder().decode(bytes).slice(0, 8000);
    }
    if (/\.docx$/i.test(name)) {
      return await extractOpenXmlTextFromZipBytes(bytes, 'word/document');
    }
    if (/\.xlsx$/i.test(name)) {
      const shared = await extractOpenXmlTextFromZipBytes(bytes, 'xl/sharedStrings');
      const sheets = await extractOpenXmlTextFromZipBytes(bytes, 'xl/worksheets/sheet');
      return [shared, sheets].filter(Boolean).join('\n').slice(0, 8000);
    }
  } catch {
    // ignore decode error
  }
  return '';
}

export async function graphReadMailAttachments(messageId: string): Promise<Record<string, any>> {
  if (!messageId) {
    return { ok: false, error: 'No messageId available for the active email.' };
  }
  const res = await graphFetch<{ value: any[] }>(
    `/me/messages/${encodeURIComponent(messageId)}/attachments`
  );
  if (!res.ok) return res;
  const attachments = [];
  for (const a of (res.data.value || []).slice(0, 10)) {
    const name = String(a.name || '');
    const size = Number(a.size || 0);
    const supportedInline = /\.(docx|xlsx|txt|csv|md|json)$/i.test(name);
    let extractedText = '';
    if (supportedInline && size <= MAX_INLINE_ATTACHMENT_BYTES && typeof a.contentBytes === 'string') {
      extractedText = await decodeAttachmentText(name, a.contentBytes);
    }
    attachments.push({
      id: a.id,
      name,
      contentType: a.contentType || '',
      size,
      supportedInline,
      extractedText,
      note: !supportedInline
        ? `Inline extraction is not supported for '${name}' in browser Graph mode; drag and drop or Upload the file in the GeminiAgent sidebar to inspect its full contents.`
        : size > MAX_INLINE_ATTACHMENT_BYTES
        ? `Attachment '${name}' exceeds the 5 MB inline limit; upload it in the GeminiAgent sidebar.`
        : '',
    });
  }
  return { ok: true, messageId, attachments };
}
