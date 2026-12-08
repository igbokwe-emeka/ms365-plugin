import type {
  ActionStatus,
  AuditEvent,
  ConnectorState,
  ExecutionMode,
  GeminiAgentStatus,
  HostApp,
  OfficeContextSnapshot,
  ProviderSettings,
  SessionInfo,
  SharingScope,
  SkillDefinition,
  GeminiAgentMessage,
  UploadedDocument,
  WorkbookContextInfo,
  WorkspaceBootstrap,
} from '../types/geminiAgent';

const API_BASE =
  (import.meta as any).env?.VITE_GEMINI_AGENT_API_URL?.replace(/\/$/, '') || '';

const TOKEN_STORAGE_KEY = 'geminiAgentApiToken';

/** Bearer token for backends running with GEMINI_AGENT_API_TOKENS. Empty in local single-user mode. */
export function getApiToken(): string {
  try {
    const stored = window.localStorage.getItem(TOKEN_STORAGE_KEY);
    if (stored) return stored;
  } catch {
    // storage unavailable (private window / Office webview restrictions)
  }
  return ((import.meta as any).env?.VITE_GEMINI_AGENT_API_TOKEN as string) || '';
}

export function setApiToken(token: string): void {
  try {
    if (token) window.localStorage.setItem(TOKEN_STORAGE_KEY, token);
    else window.localStorage.removeItem(TOKEN_STORAGE_KEY);
  } catch {
    // ignore
  }
}

function authHeaders(): Record<string, string> {
  const token = getApiToken();
  return token ? { Authorization: `Bearer ${token}` } : {};
}

async function request<T>(path: string, init?: RequestInit): Promise<T> {
  const res = await fetch(`${API_BASE}${path}`, {
    ...init,
    headers: {
      ...(init?.body instanceof FormData ? {} : { 'Content-Type': 'application/json' }),
      ...authHeaders(),
      ...(init?.headers || {}),
    },
  });
  if (!res.ok) {
    const errText = await res.text().catch(() => res.statusText);
    throw new Error(`API ${res.status}: ${errText}`);
  }
  return res.json();
}

export const geminiAgentApi = {
  health: () =>
    request<{
      status: string;
      provider: string;
      model: string;
      gcp_project?: string;
      gemini_agent_id?: string;
    }>('/api/health'),
  getGeminiAgentStatus: () => request<GeminiAgentStatus>('/api/gemini-agent/status'),
  bootstrapWorkspace: () => request<WorkspaceBootstrap>('/api/workspace/bootstrap'),
  getSettings: () => request<ProviderSettings>('/api/settings'),
  saveSettings: (settings: ProviderSettings) =>
    request<ProviderSettings>('/api/settings', {
      method: 'PUT',
      body: JSON.stringify(settings),
    }),
  listSessions: () => request<SessionInfo[]>('/api/sessions'),
  createSession: (title: string) =>
    request<SessionInfo>('/api/sessions', {
      method: 'POST',
      body: JSON.stringify({ title }),
    }),
  getSession: (sessionId: string) =>
    request<{
      session_id: string;
      owner_user_id?: string;
      sharing_scope?: SharingScope;
      shared_with_users?: string[];
      messages: GeminiAgentMessage[];
      shared_metrics: Record<string, any>;
      contexts: Record<string, OfficeContextSnapshot>;
      workbooks?: WorkbookContextInfo[];
      documents: UploadedDocument[];
    }>(`/api/sessions/${sessionId}`),
  updateSharing: (sessionId: string, sharing_scope: SharingScope, shared_with_users: string[] = []) =>
    request<{ sharing_scope: SharingScope; shared_with_users: string[] }>(`/api/sessions/${sessionId}/sharing`, {
      method: 'PUT',
      body: JSON.stringify({ sharing_scope, shared_with_users }),
    }),
  listWorkbooks: (sessionId: string) => request<WorkbookContextInfo[]>(`/api/sessions/${sessionId}/workbooks`),
  pushContext: (sessionId: string, snapshot: OfficeContextSnapshot) =>
    request<{ ok: boolean; workbook_count?: number }>(`/api/sessions/${sessionId}/context`, {
      method: 'POST',
      body: JSON.stringify(snapshot),
    }),
  chat: (
    sessionId: string,
    payload: {
      prompt: string;
      host_app: HostApp;
      skill_name?: string | null;
      execution_mode?: ExecutionMode;
      context?: OfficeContextSnapshot | null;
      active_connectors?: string[];
    },
    signal?: AbortSignal
  ) =>
    request<{
      user_message: GeminiAgentMessage;
      assistant_message: GeminiAgentMessage;
      shared_metrics: Record<string, any>;
    }>(`/api/sessions/${sessionId}/chat`, {
      method: 'POST',
      body: JSON.stringify(payload),
      signal,
    }),
  chatStream: async (
    sessionId: string,
    payload: {
      prompt: string;
      host_app: HostApp;
      skill_name?: string | null;
      execution_mode?: ExecutionMode;
      context?: OfficeContextSnapshot | null;
      active_connectors?: string[];
    },
    callbacks: {
      onStatus?: (stage: string) => void;
      onToolCall?: (tool: string, args: Record<string, any>) => void;
      onDelta?: (text: string) => void;
    },
    signal?: AbortSignal
  ): Promise<{
    user_message: GeminiAgentMessage;
    assistant_message: GeminiAgentMessage;
    shared_metrics: Record<string, any>;
  }> => {
    const res = await fetch(`${API_BASE}/api/sessions/${sessionId}/chat/stream`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', ...authHeaders() },
      body: JSON.stringify(payload),
      signal,
    });
    if (!res.ok || !res.body) {
      const errText = await res.text().catch(() => res.statusText);
      throw new Error(`API ${res.status}: ${errText}`);
    }
    const reader = res.body.getReader();
    const decoder = new TextDecoder();
    let buffer = '';
    let finalPayload: any = null;
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const blocks = buffer.split('\n\n');
      buffer = blocks.pop() || '';
      for (const block of blocks) {
        const lines = block.split('\n');
        let evType = 'message';
        let dataLine = '';
        for (const ln of lines) {
          if (ln.startsWith('event:')) evType = ln.slice(6).trim();
          else if (ln.startsWith('data:')) dataLine += ln.slice(5).trim();
        }
        if (!dataLine) continue;
        try {
          const parsed = JSON.parse(dataLine);
          if (evType === 'status') callbacks.onStatus?.(parsed.stage || 'thinking');
          else if (evType === 'tool_call') callbacks.onToolCall?.(parsed.tool || 'tool', parsed.args || {});
          else if (evType === 'delta') callbacks.onDelta?.(parsed.text || '');
          else if (evType === 'done') finalPayload = parsed;
          else if (evType === 'error') throw new Error(parsed.detail || 'Stream error');
        } catch (err) {
          if (evType === 'error') throw err;
        }
      }
    }
    if (!finalPayload) throw new Error('Stream ended without final response');
    return finalPayload;
  },
  clearMessages: (sessionId: string) =>
    request<{ ok: boolean; deleted: number }>(`/api/sessions/${sessionId}/messages`, { method: 'DELETE' }),
  submitFeedback: (sessionId: string, messageId: string, rating: 'up' | 'down', comment = '') =>
    request<{ ok: boolean }>(`/api/sessions/${sessionId}/feedback`, {
      method: 'POST',
      body: JSON.stringify({ message_id: messageId, rating, comment }),
    }),
  updateActionStatus: (sessionId: string, actionId: string, status: ActionStatus, applied_details: Record<string, any> = {}) =>
    request<{ ok: boolean; shared_metrics: Record<string, any> }>(
      `/api/sessions/${sessionId}/actions/${actionId}/status`,
      {
        method: 'POST',
        body: JSON.stringify({ status, applied_details }),
      }
    ),
  uploadDocument: (sessionId: string, hostApp: HostApp, file: File) => {
    const fd = new FormData();
    fd.append('host_app', hostApp);
    fd.append('file', file);
    return request<UploadedDocument>(`/api/sessions/${sessionId}/upload`, {
      method: 'POST',
      body: fd,
    });
  },
  listSkills: (hostApp?: HostApp) =>
    request<SkillDefinition[]>(hostApp ? `/api/skills?host_app=${hostApp}` : '/api/skills'),
  createSkill: (skill: {
    name: string;
    title: string;
    category: string;
    apps: HostApp[];
    description: string;
    instructions: string;
  }) =>
    request<SkillDefinition>('/api/skills', {
      method: 'POST',
      body: JSON.stringify(skill),
    }),
  deleteSkill: (skillName: string) =>
    request<{ ok: boolean }>(`/api/skills/${encodeURIComponent(skillName)}`, { method: 'DELETE' }),
  listConnectors: () => request<ConnectorState[]>('/api/connectors'),
  toggleConnector: (id: string, enabled: boolean) =>
    request<ConnectorState[]>(`/api/connectors/${id}`, {
      method: 'PUT',
      body: JSON.stringify({ enabled }),
    }),
  getAuditLog: () => request<AuditEvent[]>('/api/audit-log'),
  getAdminPolicy: () => request<Record<string, any>>('/api/admin/policy'),
  saveAdminPolicy: (policy: Record<string, any>) =>
    request<Record<string, any>>('/api/admin/policy', {
      method: 'PUT',
      body: JSON.stringify(policy),
    }),
  exportArtifact: async (fmt: 'xlsx' | 'docx' | 'pptx', sessionId: string, title: string, data: Record<string, any>) => {
    const res = await fetch(`${API_BASE}/api/export/${fmt}`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', ...authHeaders() },
      body: JSON.stringify({ session_id: sessionId, title, data }),
    });
    if (!res.ok) throw new Error(`Export failed (${res.status})`);
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${title.replace(/[^a-zA-Z0-9_-]/g, '_')}.${fmt}`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  },
  manifestDownloadUrl: (filename: string) => `${API_BASE}/api/manifests/${filename}`,
  connectSessionWs: (
    sessionId: string,
    onEvent: (ev: any) => void,
    opts: { hostApp?: HostApp; live?: boolean } = {}
  ): WebSocket | null => {
    try {
      const proto = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
      const host = API_BASE ? new URL(API_BASE).host : window.location.host;
      const params = new URLSearchParams();
      const token = getApiToken();
      if (token) params.set('token', token);
      // The backend routes live Office.js tool calls only to live panes of the matching host app.
      if (opts.hostApp) params.set('host', opts.hostApp);
      if (opts.live) params.set('live', '1');
      const qs = params.toString() ? `?${params.toString()}` : '';
      const ws = new WebSocket(`${proto}//${host}/ws/session/${encodeURIComponent(sessionId)}${qs}`);
      ws.onmessage = (msg) => {
        try {
          onEvent(JSON.parse(msg.data));
        } catch {
          // ignore malformed event
        }
      };
      return ws;
    } catch {
      return null;
    }
  },
};
