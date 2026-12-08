import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowRight,
  BookmarkPlus,
  CheckCircle2,
  ChevronDown,
  Eye,
  FileText,
  Lock,
  Mic,
  MicOff,
  Paperclip,
  Plug,
  Plus,
  Send,
  Settings,
  ShieldCheck,
  Sparkles,
  Users,
  Wrench,
  Zap,
} from 'lucide-react';
import { geminiAgentApi } from '../api/client';
import type { OfficeHostBridge } from '../office/bridge';
import { executeLiveOfficeTool } from '../office/tools';
import type {
  ConnectorState,
  ExecutionMode,
  HostApp,
  ProviderSettings,
  SharingScope,
  SkillDefinition,
  GeminiAgentMessage,
  UploadedDocument,
} from '../types/geminiAgent';
import { ActionReviewCard } from './ActionReviewCard';
import { MarkdownView } from './MarkdownView';
import { SettingsModal } from './SettingsModal';
import { SkillsModal } from './SkillsModal';

interface GeminiAgentSidebarProps {
  sessionId: string;
  bridge: OfficeHostBridge;
  standalone?: boolean;
  activeContextLabel?: string;
  onNewThread?: () => void;
  onSharedMetricsChange?: (metrics: Record<string, any>) => void;
  onSwitchAppRequest?: (app: HostApp) => void;
}

const APP_QUICK_PROMPTS: Record<HostApp, { label: string; prompt: string; skill?: string }[]> = {
  outlook: [
    {
      label: 'Triage my unread inbox & stage Elena reply',
      prompt: 'Triage my unread inbox in one prompt, tell me what needs attention, and draft a reply to Elena Vance.',
      skill: 'executive-inbox-triage',
    },
    {
      label: 'Find 30 minutes with everyone next week',
      prompt: 'Find 30 minutes with Elena Vance, Marcus Reid, and Priya Nair next week and stage the pre-IC review invite.',
      skill: 'executive-inbox-triage',
    },
  ],
  excel: [
    {
      label: 'Stress-test +25 bps Exit Cap (keep formulas intact)',
      prompt: 'Run a +25 bps Exit Cap Rate sensitivity (6.25% -> 6.50%) without breaking existing formulas and highlight the changed cells.',
      skill: 'cre-underwriting-audit',
    },
    {
      label: 'Audit all 11 tabs & 7,021 formulas for errors',
      prompt: 'Audit all formulas in this underwriting workbook for #REF!/#DIV/0! errors and verify DSCR and Debt Yield covenants.',
      skill: 'cre-underwriting-audit',
    },
    {
      label: 'Inspect VBA & modernize into Named-Range formulas',
      prompt: 'Inspect the embedded VBA macros in this workbook and modernize the logic into auditable Named-Range Excel formulas.',
      skill: 'cre-underwriting-audit',
    },
    {
      label: 'Test Sheet Protection guardrail on locked cell',
      prompt: 'Attempt to overwrite locked cell on protected sheet to verify CBRE protection guardrails.',
      skill: 'cre-underwriting-audit',
    },
  ],
  word: [
    {
      label: 'Redline IC Memo Sec 2–3 with Tracked Changes',
      prompt: 'Update Section 3 with the latest Excel +25 bps Exit Cap stress test using native Tracked Changes and reply to Elena and Marcus comments.',
      skill: 'cre-ic-memo-redline',
    },
  ],
  powerpoint: [
    {
      label: 'Refresh Slide 2 SteerCo Deck in template',
      prompt: 'Update Slide 2 of the SteerCo deck in our template with the latest Excel sensitivity, native chart, and Speaker Notes.',
      skill: 'cre-steerco-deck',
    },
    {
      label: 'Add a new IC Sensitivity Summary slide',
      prompt: 'Add a new slide summarizing the +25 bps Exit Cap stress test with KPI cards and Priya Spec Suite 900 leasing notes.',
      skill: 'cre-steerco-deck',
    },
  ],
};

export const GeminiAgentSidebar: React.FC<GeminiAgentSidebarProps> = ({
  sessionId,
  bridge,
  standalone = false,
  activeContextLabel,
  onNewThread,
  onSharedMetricsChange,
  onSwitchAppRequest,
}) => {
  const [messages, setMessages] = useState<GeminiAgentMessage[]>([]);
  const [documents, setDocuments] = useState<UploadedDocument[]>([]);
  const [skills, setSkills] = useState<SkillDefinition[]>([]);
  const [connectors, setConnectors] = useState<ConnectorState[]>([]);
  const [executionMode, setExecutionMode] = useState<ExecutionMode>('step_by_step');
  const [sharingScope, setSharingScope] = useState<SharingScope>('private');
  const [adminPolicy, setAdminPolicy] = useState<Record<string, any>>({});
  const [recurringMemories, setRecurringMemories] = useState<Array<Record<string, any>>>([]);
  const [settings, setSettings] = useState<ProviderSettings>({
    provider: 'gemini_agent',
    model: 'gemini-3.1-pro-preview',
    gemini_api_key: '',
    gcp_project: '',
    gcp_location: 'global',
    gemini_agent_id: '',
    discovery_engine_id: '',
    discovery_location: 'global',
    zero_data_retention: false,
    require_human_approval: true,
    execution_mode: 'step_by_step',
  });

  const [input, setInput] = useState('');
  const [selectedSkill, setSelectedSkill] = useState<SkillDefinition | null>(null);
  const [sending, setSending] = useState(false);
  const [showConnectors, setShowConnectors] = useState(false);
  const [skillsOpen, setSkillsOpen] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [wsConnected, setWsConnected] = useState(false);
  const [listening, setListening] = useState(false);
  const [dragActive, setDragActive] = useState(false);
  const [toast, setToast] = useState<string | null>(null);

  const bottomRef = useRef<HTMLDivElement>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const recognitionRef = useRef<any>(null);
  const abortRef = useRef<AbortController | null>(null);
  const [streamingText, setStreamingText] = useState('');
  const [activeToolStatus, setActiveToolStatus] = useState('');
  // Whether the selected cells' values/formulas are sent with the prompt (the sheet summary is always sent).
  const [includeSelection, setIncludeSelection] = useState(true);

  const showToast = (msg: string) => {
    setToast(msg);
    window.setTimeout(() => setToast((curr) => (curr === msg ? null : curr)), 3600);
  };

  // Load session, skills, connectors, settings
  useEffect(() => {
    let active = true;
    Promise.all([
      geminiAgentApi.getSession(sessionId),
      geminiAgentApi.listSkills(),
      geminiAgentApi.listConnectors(),
      geminiAgentApi.getSettings(),
      geminiAgentApi.getAdminPolicy().catch(() => ({} as Record<string, any>)),
    ])
      .then(async ([sess, sk, conns, st, pol]) => {
        if (!active) return;
        setMessages(sess.messages || []);
        setDocuments(sess.documents || []);
        if (sess.sharing_scope) setSharingScope(sess.sharing_scope);
        setSkills(sk);
        setConnectors(conns);
        setSettings(st);
        setAdminPolicy(pol || {});
        if (st.execution_mode) setExecutionMode(st.execution_mode);
        if (pol && pol.allow_automatic_mode === false) {
          setExecutionMode('step_by_step');
        }
        if (sess.shared_metrics && onSharedMetricsChange) {
          onSharedMetricsChange(sess.shared_metrics);
        }
        // CBRE Req #14: Auto-lookup recurring baseline memory when opening an Excel workbook
        if (bridge.hostApp === 'excel') {
          try {
            const ctx = await bridge.getContext();
            const fp = String(ctx?.workbook_id || ctx?.file_name || '').trim();
            if (fp && fp !== 'default') {
              const mem = await geminiAgentApi.getModelMemory(fp).catch(() => []);
              if (active && Array.isArray(mem) && mem.length > 0) {
                setRecurringMemories(mem);
              }
            }
          } catch {
            // ignore context read failure on mount
          }
        }
      })
      .catch((err) => {
        console.error('GeminiAgent bootstrap error:', err);
      });

    let currentWs: WebSocket | null = null;
    let reconnectTimer: number | null = null;
    let reconnectDelay = 1500;

    const connectWs = () => {
      if (!active) return;
      const ws = geminiAgentApi.connectSessionWs(
        sessionId,
        (ev) => {
          if (!active) return;
          if (ev.type === 'new_messages') {
            setMessages((prev) => {
              const ids = new Set(prev.map((m) => m.id));
              const next = [...prev];
              if (ev.user_message && !ids.has(ev.user_message.id)) next.push(ev.user_message);
              if (ev.assistant_message && !ids.has(ev.assistant_message.id)) next.push(ev.assistant_message);
              return next;
            });
            if (ev.shared_metrics && onSharedMetricsChange) {
              onSharedMetricsChange(ev.shared_metrics);
            }
          } else if (ev.type === 'action_status') {
            setMessages((prev) =>
              prev.map((m) => ({
                ...m,
                actions: m.actions.map((a) => (a.id === ev.action_id ? { ...a, status: ev.status } : a)),
              }))
            );
            if (ev.shared_metrics && onSharedMetricsChange) {
              onSharedMetricsChange(ev.shared_metrics);
            }
          } else if (ev.type === 'document_uploaded' && ev.document) {
            setDocuments((prev) => (prev.some((d) => d.id === ev.document.id) ? prev : [ev.document, ...prev]));
          } else if (ev.type === 'documents_cleared') {
            setDocuments([]);
          } else if (ev.type === 'history_cleared') {
            setMessages([]);
          } else if (ev.type === 'tool_request' && ev.request_id && ev.tool) {
            executeLiveOfficeTool(bridge.hostApp, String(ev.tool), ev.args || {})
              .then((result) => {
                if (ws && ws.readyState === WebSocket.OPEN) {
                  ws.send(JSON.stringify({ type: 'tool_response', request_id: ev.request_id, result }));
                }
              })
              .catch((err) => {
                if (ws && ws.readyState === WebSocket.OPEN) {
                  ws.send(
                    JSON.stringify({
                      type: 'tool_response',
                      request_id: ev.request_id,
                      result: { ok: false, error: err?.message || String(err) },
                    })
                  );
                }
              });
          }
        },
        { hostApp: bridge.hostApp, live: bridge.mode === 'office_live' }
      );
      currentWs = ws;
      if (ws) {
        ws.onopen = () => {
          if (!active) return;
          reconnectDelay = 1500;
          setWsConnected(true);
        };
        ws.onclose = () => {
          if (!active) return;
          setWsConnected(false);
          reconnectTimer = window.setTimeout(connectWs, reconnectDelay);
          reconnectDelay = Math.min(reconnectDelay * 2, 10000);
        };
      }
    };

    connectWs();

    return () => {
      active = false;
      if (reconnectTimer !== null) window.clearTimeout(reconnectTimer);
      currentWs?.close();
    };
  }, [sessionId, bridge.hostApp, bridge.mode]);

  useEffect(() => {
    bottomRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [messages.length, sending]);

  const slashSuggestions = useMemo(() => {
    if (!input.startsWith('/')) return [];
    const needle = input.slice(1).toLowerCase();
    return skills.filter(
      (s) =>
        s.name.toLowerCase().includes(needle) ||
        s.title.toLowerCase().includes(needle) ||
        s.slash_command.toLowerCase().includes(needle)
    );
  }, [input, skills]);

  const handleStop = () => {
    abortRef.current?.abort();
    abortRef.current = null;
    setSending(false);
    setStreamingText('');
    showToast('Stopped current request.');
  };

  const handleSend = async (overridePrompt?: string, overrideSkill?: string) => {
    const promptText = (overridePrompt ?? input).trim();
    if (!promptText || sending) return;

    const controller = new AbortController();
    abortRef.current = controller;
    setSending(true);
    setStreamingText('');
    if (!overridePrompt) setInput('');
    const skillToUse = overrideSkill || selectedSkill?.name || null;
    setSelectedSkill(null);

    try {
      const rawCtx = await bridge.getContext();
      const ctx =
        !includeSelection && rawCtx?.data
          ? {
              ...rawCtx,
              // The Excel summary ends with "| Selected A1 (1x1) = value (formula)"; drop that part too.
              summary: String(rawCtx.summary || '').split(' | Selected ')[0],
              data: Object.fromEntries(
                Object.entries(rawCtx.data).filter(
                  ([k]) => !['selectionGrid', 'usedRange', 'selectedValue', 'selectedFormula'].includes(k)
                )
              ),
            }
          : rawCtx;
      const enabledConns = connectors.filter((c) => c.enabled).map((c) => c.id);
      const res = await geminiAgentApi.chatStream(
        sessionId,
        {
          prompt: promptText,
          host_app: bridge.hostApp,
          skill_name: skillToUse,
          execution_mode: executionMode,
          context: ctx,
          active_connectors: enabledConns,
        },
        {
          onToolCall: (tool) => setActiveToolStatus(`Running live tool: ${tool}…`),
          onStatus: (_stage, detail) => {
            if (detail) setActiveToolStatus(detail);
          },
          onDelta: (chunk) => {
            setActiveToolStatus('');
            setStreamingText((prev) => prev + chunk);
          },
        },
        controller.signal
      );

      setMessages((prev) => {
        const ids = new Set(prev.map((m) => m.id));
        const next = [...prev];
        if (!ids.has(res.user_message.id)) next.push(res.user_message);
        if (!ids.has(res.assistant_message.id)) next.push(res.assistant_message);
        return next;
      });
      if (res.shared_metrics && onSharedMetricsChange) {
        onSharedMetricsChange(res.shared_metrics);
      }

      // CBRE Req #11: In Automatic mode, auto-apply ONLY low-risk actions marked auto_applicable=true
      if (executionMode === 'automatic') {
        for (const act of res.assistant_message.actions || []) {
          if (act.auto_applicable && act.status === 'pending') {
            await handleApplyAction(act);
          }
        }
      }
    } catch (err: any) {
      if (err?.name !== 'AbortError') {
        showToast(`GeminiAgent request error: ${err?.message || 'Unknown error'}`);
      }
    } finally {
      abortRef.current = null;
      setSending(false);
      setStreamingText('');
      setActiveToolStatus('');
    }
  };

  const handleApplyAction = async (action: any, selectedEditIndices?: number[]) => {
    if (action.app !== bridge.hostApp) {
      if (bridge.mode === 'office_live' || !onSwitchAppRequest) {
        // A live pane can only run its own host's Office.js API. Running a Word action through the
        // Excel adapter would "succeed" without doing anything and mark the action applied.
        showToast(
          `This is a ${String(action.app).toUpperCase()} action. Open the GeminiAgent pane in ${String(
            action.app
          ).toUpperCase()} to apply it.`
        );
        return;
      }
      onSwitchAppRequest(action.app);
    }
    let feedback: string;
    try {
      feedback = await bridge.applyAction(action, selectedEditIndices);
    } catch (err: any) {
      // Leave the action pending so the user can retry; adapters throw on purpose when nothing was applied.
      showToast(`Could not apply "${action.title}": ${err?.message || String(err)}`);
      return;
    }
    setMessages((prev) =>
      prev.map((m) => ({
        ...m,
        actions: m.actions.map((a) => (a.id === action.id ? { ...a, status: 'applied' } : a)),
      }))
    );
    try {
      const res = await geminiAgentApi.updateActionStatus(sessionId, action.id, 'applied', {
        selectedEditIndices: selectedEditIndices || null,
        executionMode,
      });
      if (res.shared_metrics && onSharedMetricsChange) {
        onSharedMetricsChange(res.shared_metrics);
      }
    } catch {
      // Ephemeral ZDR sessions do not store server-side message rows; local host state is already applied.
    }
    showToast(feedback);
  };

  const handleRevertAction = async (action: any) => {
    if (bridge.revertAction) {
      const msg = await bridge.revertAction(action);
      showToast(msg);
    }
    setMessages((prev) =>
      prev.map((m) => ({
        ...m,
        actions: m.actions.map((a) => (a.id === action.id ? { ...a, status: 'pending' } : a)),
      }))
    );
    try {
      await geminiAgentApi.updateActionStatus(sessionId, action.id, 'reverted');
    } catch {
      // Ephemeral ZDR sessions do not store server-side message rows
    }
  };

  const disabledFeatures = useMemo(() => {
    const raw = Array.isArray(adminPolicy.disabled_features) ? adminPolicy.disabled_features : [];
    return new Set(raw.map((x: any) => String(x || '').trim().toLowerCase()));
  }, [adminPolicy]);
  const allowUploads = adminPolicy.allow_uploads !== false && !disabledFeatures.has('uploads');
  const allowAutoMode = adminPolicy.allow_automatic_mode !== false && !disabledFeatures.has('automatic_mode');
  const allowSkillAuthoring = adminPolicy.allow_skill_authoring !== false && !disabledFeatures.has('skill_authoring');
  const allowFeedback = adminPolicy.allow_feedback !== false && !disabledFeatures.has('feedback');
  const allowDictation = !disabledFeatures.has('dictation');

  const handleToggleExecutionMode = async () => {
    if (!allowAutoMode) {
      showToast('Automatic mode is disabled by organization policy.');
      return;
    }
    const nextMode: ExecutionMode = executionMode === 'step_by_step' ? 'automatic' : 'step_by_step';
    setExecutionMode(nextMode);
    showToast(
      nextMode === 'automatic'
        ? 'Automatic mode ON: unlocked input updates auto-apply (locked cells & formula writes remain protected).'
        : 'Step-by-Step mode ON: every edit pauses for explicit per-cell review.'
    );
  };

  const handleToggleSharing = async () => {
    const nextScope: SharingScope = sharingScope === 'private' ? 'team_acl' : 'private';
    let collaborators: string[] = [];
    if (nextScope === 'team_acl') {
      // Name each collaborator explicitly: the backend rejects wildcard ('*') sharing.
      const raw = window.prompt('Share this session with (comma-separated user IDs / emails):', '') || '';
      collaborators = raw
        .split(',')
        .map((u) => u.trim())
        .filter((u) => u && u !== '*');
      if (collaborators.length === 0) {
        showToast('Sharing unchanged: no collaborators entered.');
        return;
      }
    }
    try {
      await geminiAgentApi.updateSharing(sessionId, nextScope, collaborators);
      setSharingScope(nextScope);
      showToast(
        nextScope === 'team_acl'
          ? `Context shared with ${collaborators.length} named collaborator(s).`
          : 'Context set to Private (visible only to you).'
      );
    } catch (err: any) {
      showToast(`Sharing update failed: ${err?.message || 'Error'}`);
    }
  };

  const handleSavePromptAsSkill = async (promptText: string) => {
    const slug = `custom-${promptText
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-|-$/g, '')
      .slice(0, 26)}`;
    try {
      const created = await geminiAgentApi.createSkill({
        name: slug,
        title: promptText.slice(0, 44),
        category: 'CBRE Saved Prompt Skill',
        apps: [bridge.hostApp],
        scope: 'personal',
        description: `Saved from ${bridge.hostApp.toUpperCase()} turn`,
        instructions: promptText,
      });
      setSkills((prev) => [...prev.filter((s) => s.name !== created.name), created]);
      showToast(`Saved reusable Skill ${created.slash_command} — invoke anytime with /`);
    } catch (err: any) {
      showToast(`Could not save skill: ${err?.message || 'Error'}`);
    }
  };

  const handleUploadFile = async (file: File) => {
    if (!allowUploads) {
      showToast('File uploads are disabled by organization policy.');
      return;
    }
    try {
      const doc = await geminiAgentApi.uploadDocument(sessionId, bridge.hostApp, file);
      setDocuments((prev) => (prev.some((d) => d.id === doc.id) ? prev : [doc, ...prev]));
      showToast(`Attached "${doc.filename}" — now readable across Excel, PowerPoint, Word & Outlook.`);
    } catch (err: any) {
      showToast(`Upload failed: ${err?.message || 'Error'}`);
    }
  };

  const handleDeleteDocument = async (docId: string, filename: string) => {
    try {
      await geminiAgentApi.deleteDocument(sessionId, docId);
      setDocuments((prev) => prev.filter((d) => d.id !== docId));
      showToast(`Removed "${filename}" from session context.`);
    } catch (err: any) {
      showToast(`Could not remove document: ${err?.message || 'Error'}`);
    }
  };

  const handleToggleDictation = () => {
    const SpeechRec = (window as any).SpeechRecognition || (window as any).webkitSpeechRecognition;
    if (!SpeechRec) {
      showToast('Voice dictation requires a Chromium/Edge/Safari browser with Web Speech API.');
      return;
    }
    if (listening && recognitionRef.current) {
      recognitionRef.current.stop();
      setListening(false);
      return;
    }
    const rec = new SpeechRec();
    rec.lang = 'en-US';
    rec.interimResults = false;
    rec.onresult = (event: any) => {
      const transcript = event.results?.[0]?.[0]?.transcript || '';
      if (transcript) {
        setInput((prev) => (prev ? `${prev} ${transcript}` : transcript));
      }
    };
    rec.onerror = () => setListening(false);
    rec.onend = () => setListening(false);
    recognitionRef.current = rec;
    setListening(true);
    rec.start();
  };

  const providerChip =
    settings.provider === 'gemini_enterprise' || settings.provider === 'gemini_agent'
      ? 'Gemini Enterprise'
      : settings.provider === 'local_sandbox'
      ? 'GeminiAgent Sandbox'
      : 'Gemini API';

  const quickPrompts = APP_QUICK_PROMPTS[bridge.hostApp] || [];

  return (
    <aside
      className={`gemini-agent-sidebar ${standalone ? 'standalone-taskpane' : ''}`}
      aria-label="GeminiAgent for Microsoft 365 Sidebar"
      onDragOver={(e) => {
        e.preventDefault();
        setDragActive(true);
      }}
      onDragLeave={() => setDragActive(false)}
      onDrop={(e) => {
        e.preventDefault();
        setDragActive(false);
        const f = e.dataTransfer.files?.[0];
        if (f) handleUploadFile(f);
      }}
    >
      {/* Header */}
      <header className="gemini-agent-pane-header">
        <div className="gemini-agent-pane-title">
          <img src="/icons/gemini-agent.svg" alt="" width={22} height={22} />
          <span>GeminiAgent</span>
          <span className={`badge badge-${bridge.hostApp}`}>{bridge.hostApp.toUpperCase()}</span>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
          {onNewThread && (
            <button
              type="button"
              className="icon-btn"
              onClick={onNewThread}
              aria-label="New Thread"
              title="Start a clean Excel conversation thread"
            >
              <Plus size={14} />
            </button>
          )}
          <button
            type="button"
            className="btn btn-sm"
            onClick={async () => {
              try {
                await geminiAgentApi.clearMessages(sessionId);
                setMessages([]);
                showToast('Cleared conversation history.');
              } catch (err: any) {
                showToast(`Could not clear history: ${err?.message || String(err)}`);
              }
            }}
            title="Clear messages in this session"
          >
            Clear
          </button>
          <button
            type="button"
            className="btn btn-sm"
            onClick={() => setSkillsOpen(true)}
            title="Browse or save reusable Skills (SKILL.md)"
          >
            <Wrench size={12} aria-hidden="true" /> Skills
          </button>
          <button
            type="button"
            className={`icon-btn ${showConnectors ? 'btn-primary' : ''}`}
            onClick={() => setShowConnectors((v) => !v)}
            aria-label="Toggle Enterprise Connectors"
            title="Enterprise Connectors & MCP"
          >
            <Plug size={14} />
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => setSettingsOpen(true)}
            aria-label="Cloud Backend & Manifest Settings"
            title="Cloud Provider, Audit Log & M365 Manifests"
          >
            <Settings size={14} />
          </button>
        </div>
      </header>

      {/* Shared Cross-App Context Status Bar */}
      <div className="gemini-agent-context-bar">
        <div style={{ display: 'flex', alignItems: 'center', gap: 6, minWidth: 0 }}>
          <span className="sync-pulse" aria-hidden="true" />
          <span
            style={{
              fontWeight: 600,
              overflow: 'hidden',
              textOverflow: 'ellipsis',
              whiteSpace: 'nowrap',
            }}
          >
            {activeContextLabel || (bridge.mode === 'office_live' ? 'Connected to Live Office Host' : 'One Shared Context · 4 Apps')}
          </span>
        </div>
        <button
          type="button"
          className="badge badge-geminiAgent"
          style={{ cursor: 'pointer', border: 'none' }}
          onClick={() => setSettingsOpen(true)}
          title="Click to switch GeminiAgent cloud provider"
        >
          {providerChip} {wsConnected ? '· Live' : ''}
        </button>
      </div>

      {/* CBRE Req #11 & #15 Inline Trust Controls Bar: Step-by-Step vs Automatic + Private vs Team Sharing */}
      <div
        className="gemini-agent-context-bar"
        style={{ paddingTop: 5, paddingBottom: 5, background: 'var(--bg-subtle)', gap: 6 }}
        aria-label="Execution Mode and Context Sharing Controls"
      >
        <button
          type="button"
          className={`badge ${executionMode === 'step_by_step' ? 'badge-excel' : 'badge-amber'}`}
          style={{ cursor: 'pointer', border: 'none', display: 'inline-flex', alignItems: 'center', gap: 4 }}
          onClick={handleToggleExecutionMode}
          title="CBRE Req #11: Toggle between Step-by-Step Approval and Automatic Mode"
        >
          {executionMode === 'step_by_step' ? (
            <>
              <ShieldCheck size={11} aria-hidden="true" /> Step-by-Step Mode
            </>
          ) : (
            <>
              <Zap size={11} aria-hidden="true" /> Automatic Mode (Inputs)
            </>
          )}
        </button>
        <button
          type="button"
          className={`badge ${sharingScope === 'team_acl' ? 'badge-teal' : 'badge-geminiAgent'}`}
          style={{ cursor: 'pointer', border: 'none', display: 'inline-flex', alignItems: 'center', gap: 4 }}
          onClick={handleToggleSharing}
          title="CBRE Req #15: Keep context private or share with authorized workbook collaborators"
        >
          {sharingScope === 'team_acl' ? (
            <>
              <Users size={11} aria-hidden="true" /> Shared w/ Team
            </>
          ) : (
            <>
              <Lock size={11} aria-hidden="true" /> Private Context
            </>
          )}
        </button>
      </div>

      {/* CBRE Req #14: Recurring Model Memory Banner when prior-period baseline exists */}
      {recurringMemories.length > 0 && (
        <div
          className="gemini-agent-context-bar"
          style={{ paddingTop: 4, paddingBottom: 4, fontSize: 11, background: 'var(--gemini-agent-blue-soft)' }}
          role="status"
        >
          <span>
            <strong>Recurring Model Memory:</strong> {recurringMemories[0].period_label || 'Prior Baseline'} loaded (
            {String(recurringMemories[0].summary || '').slice(0, 72)})
          </span>
        </div>
      )}

      {/* Attached Cross-App Documents Rail */}
      {(documents.length > 0 || dragActive) && (
        <div className="gemini-agent-docs-rail" aria-label="Shared session documents">
          {dragActive ? (
            <span style={{ color: 'var(--gemini-agent-blue)', fontWeight: 700, fontSize: 12 }}>
              Drop any PDF, Word, Excel, EML, or PPTX file here to share across all 4 Office apps…
            </span>
          ) : (
            documents.map((doc) => (
              <span key={doc.id} className="doc-pill" title={doc.summary}>
                <FileText size={12} color="var(--gemini-agent-blue)" aria-hidden="true" />
                <span>{doc.filename}</span>
                <span className={`badge badge-${doc.uploaded_from}`} style={{ fontSize: 9.5, padding: '0 4px' }}>
                  {doc.uploaded_from}
                </span>
                <button
                  type="button"
                  className="btn btn-ghost btn-sm"
                  style={{ padding: '0 4px', fontSize: 11, lineHeight: 1 }}
                  aria-label={`Remove uploaded document ${doc.filename}`}
                  onClick={() => handleDeleteDocument(doc.id, doc.filename)}
                >
                  ×
                </button>
              </span>
            ))
          )}
        </div>
      )}

      {/* Enterprise Connectors Drawer */}
      {showConnectors && (
        <section className="gemini-agent-connectors-drawer" aria-label="Enterprise Connectors">
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
            <strong style={{ fontSize: 12 }}>Enterprise Connectors &amp; MCP</strong>
            <span style={{ fontSize: 11, color: 'var(--text-muted)' }}>ACL-enforced grounding</span>
          </div>
          {connectors.map((c) => (
            <div key={c.id} className="connector-row">
              <div style={{ minWidth: 0 }}>
                <div style={{ fontWeight: 600, fontSize: 12 }}>{c.name}</div>
                <div style={{ fontSize: 11, color: 'var(--text-muted)' }}>{c.details}</div>
              </div>
              <input
                type="checkbox"
                checked={c.enabled}
                aria-label={`Toggle ${c.name}`}
                onChange={async (e) => {
                  const updated = await geminiAgentApi.toggleConnector(c.id, e.target.checked);
                  setConnectors(updated);
                }}
              />
            </div>
          ))}
        </section>
      )}

      {/* Toast Notification */}
      {toast && (
        <div
          role="status"
          style={{
            margin: '8px 12px 0',
            padding: '7px 10px',
            borderRadius: 8,
            background: 'var(--gemini-agent-teal-soft)',
            color: 'var(--text-primary)',
            fontSize: 11.5,
            fontWeight: 600,
            display: 'flex',
            alignItems: 'center',
            gap: 6,
          }}
        >
          <CheckCircle2 size={14} color="var(--gemini-agent-teal)" />
          <span>{toast}</span>
        </div>
      )}

      {/* Unified Cross-App Conversation Stream */}
      <div className="gemini-agent-messages" role="log" aria-live="polite">
        {messages.length === 0 ? (
          <div className="gemini-agent-empty-state">
            <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
              <Sparkles size={17} color="var(--gemini-agent-blue)" />
              <strong style={{ fontSize: 13.5 }}>Work without the window shuffle</strong>
            </div>
            <p style={{ margin: 0, fontSize: 12, color: 'var(--text-secondary)' }}>
              Start in Outlook, stress-test in Excel, redline with Tracked Changes in Word, and finish in PowerPoint.
              GeminiAgent remembers everything across all four apps.
            </p>
            <div style={{ fontSize: 11.5, fontWeight: 700, color: 'var(--text-muted)', marginTop: 2 }}>
              Try in {bridge.hostApp.toUpperCase()}:
            </div>
            <div className="prompt-chip-list">
              {quickPrompts.map((qp, idx) => (
                <button
                  key={idx}
                  type="button"
                  className="prompt-chip"
                  onClick={() => handleSend(qp.prompt, qp.skill)}
                >
                  <span>{qp.label}</span>
                  <ArrowRight size={13} color="var(--gemini-agent-blue)" />
                </button>
              ))}
            </div>
          </div>
        ) : (
          <>
            {messages.map((msg) => (
              <div key={msg.id} className={`msg-bubble ${msg.role}`}>
                <div className="msg-meta">
                  <div style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
                    <strong>{msg.role === 'user' ? 'You' : 'GeminiAgent'}</strong>
                    <span className={`badge badge-${msg.host_app}`} style={{ fontSize: 9.5, padding: '1px 5px' }}>
                      {msg.host_app.toUpperCase()}
                    </span>
                    {msg.skill_used && <code style={{ fontSize: 10.5 }}>{msg.skill_used}</code>}
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                    {msg.role === 'user' && allowSkillAuthoring && (
                      <button
                        type="button"
                        className="btn btn-ghost btn-sm"
                        style={{ padding: '1px 5px', fontSize: 10 }}
                        onClick={() => handleSavePromptAsSkill(msg.content)}
                        title="CBRE Req #7: Save this prompt as a reusable Skill"
                      >
                        <BookmarkPlus size={11} aria-hidden="true" /> Save Skill
                      </button>
                    )}
                    <span>{msg.created_at.slice(11, 16)}</span>
                  </div>
                </div>

                {/* Collapsible GeminiAgent 6-Stage Harness Trace */}
                {msg.role === 'assistant' && msg.harness_trace.length > 0 && (
                  <details className="gemini-agent-details">
                    <summary>
                      <span>GeminiAgent Execution Trace ({msg.harness_trace.length} stages)</span>
                      <ChevronDown size={13} />
                    </summary>
                    <div className="gemini-agent-details-body">
                      {msg.harness_trace.map((st, idx) => (
                        <div key={idx}>
                          <strong>{st.stage} · {st.label}:</strong>{' '}
                          <span style={{ color: 'var(--text-secondary)' }}>{st.detail}</span>
                        </div>
                      ))}
                    </div>
                  </details>
                )}

                <MarkdownView text={msg.content} />

                {/* CBRE Req #12: Explicit Cells Read Provenance Ledger */}
                {msg.role === 'assistant' && msg.cells_read && msg.cells_read.length > 0 && (
                  <details className="gemini-agent-details">
                    <summary>
                      <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
                        <Eye size={12} color="var(--gemini-agent-blue)" aria-hidden="true" />
                        Cells Read Provenance ({msg.cells_read.length} source range{msg.cells_read.length > 1 ? 's' : ''})
                      </span>
                      <ChevronDown size={13} />
                    </summary>
                    <div className="gemini-agent-details-body" style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                      {msg.cells_read.map((cr, idx) => (
                        <div key={idx} style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 6, fontSize: 11 }}>
                          <button
                            type="button"
                            className="citation-chip"
                            onClick={() => {
                              onSwitchAppRequest?.('excel');
                              bridge.navigateCitation?.('excel', cr.ref);
                            }}
                          >
                            {cr.ref}
                          </button>
                          <span style={{ color: 'var(--text-secondary)', textAlign: 'right' }}>{cr.purpose}</span>
                        </div>
                      ))}
                    </div>
                  </details>
                )}

                {/* Clickable Citations */}
                {msg.citations.length > 0 && (
                  <div className="citation-row" aria-label="Source citations">
                    {msg.citations.map((cit, idx) => (
                      <button
                        key={idx}
                        type="button"
                        className="citation-chip"
                        title={cit.snippet || cit.ref}
                        onClick={() => {
                          if (cit.app === 'excel' || cit.app === 'word' || cit.app === 'powerpoint' || cit.app === 'outlook') {
                            onSwitchAppRequest?.(cit.app);
                            bridge.navigateCitation?.(cit.app, cit.ref);
                          }
                        }}
                      >
                        <span>{cit.label}:</span>
                        <span>{cit.ref}</span>
                      </button>
                    ))}
                  </div>
                )}

                {/* Human-in-the-Loop Action Review Cards */}
                {msg.actions.map((act) => (
                  <ActionReviewCard
                    key={act.id}
                    action={act}
                    currentHost={bridge.hostApp}
                    onApply={handleApplyAction}
                    onRevert={handleRevertAction}
                    onNavigateCitation={(app, ref) => {
                      onSwitchAppRequest?.(app);
                      bridge.navigateCitation?.(app, ref);
                    }}
                  />
                ))}

                {/* Closed-Loop QA Verification Certificate */}
                {msg.role === 'assistant' && msg.qa_certificate.length > 0 && (
                  <details className="gemini-agent-details">
                    <summary>
                      <span style={{ color: 'var(--app-excel)' }}>
                        ✓ GeminiAgent QA Verified ({msg.qa_certificate.length}/{msg.qa_certificate.length} PASS)
                      </span>
                      <ChevronDown size={13} />
                    </summary>
                    <div className="gemini-agent-details-body">
                      {msg.qa_certificate.map((q, idx) => (
                        <div key={idx} style={{ display: 'flex', justifyContent: 'space-between', gap: 6 }}>
                          <strong>{q.dimension}</strong>
                          <span style={{ color: 'var(--text-secondary)', textAlign: 'right' }}>{q.telemetry}</span>
                        </div>
                      ))}
                    </div>
                  </details>
                )}

                {msg.role === 'assistant' && allowFeedback && (
                  <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 4, marginTop: 2 }}>
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm"
                      style={{ fontSize: 10.5, padding: '2px 6px' }}
                      aria-label="Helpful response"
                      onClick={() =>
                        geminiAgentApi
                          .submitFeedback(sessionId, msg.id, 'up')
                          .then(() => showToast('Thanks for the feedback.'))
                          .catch((e) => showToast(e?.message || 'Feedback disabled'))
                      }
                    >
                      👍
                    </button>
                    <button
                      type="button"
                      className="btn btn-ghost btn-sm"
                      style={{ fontSize: 10.5, padding: '2px 6px' }}
                      aria-label="Unhelpful response"
                      onClick={() =>
                        geminiAgentApi
                          .submitFeedback(sessionId, msg.id, 'down')
                          .then(() => showToast('Feedback recorded.'))
                          .catch((e) => showToast(e?.message || 'Feedback disabled'))
                      }
                    >
                      👎
                    </button>
                  </div>
                )}
              </div>
            ))}

            {/* Contextual Next-Step Prompt Strip for Active App */}
            {quickPrompts.length > 0 && !sending && (
              <div style={{ display: 'flex', flexWrap: 'wrap', gap: 5, paddingTop: 2 }}>
                {quickPrompts.map((qp, idx) => (
                  <button
                    key={idx}
                    type="button"
                    className="btn btn-sm"
                    style={{ fontSize: 11, borderStyle: 'dashed' }}
                    onClick={() => handleSend(qp.prompt, qp.skill)}
                  >
                    <Sparkles size={11} color="var(--gemini-agent-blue)" /> {qp.label}
                  </button>
                ))}
              </div>
            )}
          </>
        )}

        {sending && (
          <div className="msg-bubble assistant" style={{ opacity: 0.8 }}>
            <div style={{ display: 'flex', alignItems: 'center', gap: 8, fontSize: 12 }}>
              <Sparkles size={14} color="var(--gemini-agent-blue)" />
              <span>{activeToolStatus || `GeminiAgent is reading ${bridge.hostApp} + shared cross-app context…`}</span>
            </div>
          </div>
        )}
        {streamingText && (
          <div className="msg-card msg-assistant" style={{ opacity: 0.92 }}>
            <div style={{ fontSize: 12.5, whiteSpace: 'pre-wrap' }}>{streamingText}</div>
          </div>
        )}
        <div ref={bottomRef} />
      </div>

      {/* Composer */}
      <footer className="gemini-agent-composer">
        {selectedSkill && (
          <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', fontSize: 11.5 }}>
            <span className="badge badge-teal">
              Active Skill: {selectedSkill.slash_command} ({selectedSkill.title})
            </span>
            <button
              type="button"
              className="btn btn-ghost btn-sm"
              onClick={() => setSelectedSkill(null)}
            >
              Clear
            </button>
          </div>
        )}

        {slashSuggestions.length > 0 && (
          <div className="slash-menu" role="listbox" aria-label="Skill commands">
            {slashSuggestions.map((sk) => (
              <button
                key={sk.name}
                type="button"
                className="slash-item"
                onClick={() => {
                  setSelectedSkill(sk);
                  setInput('');
                }}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  <code style={{ fontWeight: 700, color: 'var(--gemini-agent-blue)' }}>{sk.slash_command}</code>
                  <strong style={{ fontSize: 12 }}>{sk.title}</strong>
                </div>
                <span style={{ fontSize: 11, color: 'var(--text-muted)' }}>{sk.description}</span>
              </button>
            ))}
          </div>
        )}

        {listening && (
          <div style={{ fontSize: 10.5, color: 'var(--text-muted)', paddingBottom: 3 }} role="note">
            Voice dictation uses your browser&apos;s Web Speech recognition service to transcribe audio into this box.
          </div>
        )}

        <div className="composer-box">
          <textarea
            className="composer-textarea"
            aria-label={`Ask GeminiAgent in ${bridge.hostApp.toUpperCase()}`}
            placeholder={`Ask GeminiAgent in ${bridge.hostApp.toUpperCase()}… (type / for Skills or drop a PDF/doc)`}
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                handleSend();
              }
            }}
          />
          <div className="composer-toolbar">
            <div style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
              {allowUploads && (
                <>
                  <input
                    ref={fileInputRef}
                    type="file"
                    aria-label="Upload reference document"
                    hidden
                    onChange={(e) => {
                      const f = e.target.files?.[0];
                      if (f) handleUploadFile(f);
                      e.target.value = '';
                    }}
                  />
                  <button
                    type="button"
                    className="icon-btn"
                    onClick={() => fileInputRef.current?.click()}
                    aria-label="Attach PDF, Excel, Word, or CSV document"
                    title="Bring any PDF or doc into the conversation across all 4 apps"
                  >
                    <Paperclip size={14} />
                  </button>
                </>
              )}
              {allowDictation && (
                <button
                  type="button"
                  className={`icon-btn ${listening ? 'btn-primary' : ''}`}
                  onClick={handleToggleDictation}
                  aria-label={listening ? 'Stop voice dictation' : 'Start voice dictation'}
                  title="Type or talk — voice dictation (uses browser speech recognition)"
                >
                  {listening ? <MicOff size={14} /> : <Mic size={14} />}
                </button>
              )}
              <button
                type="button"
                className="btn btn-ghost btn-sm"
                onClick={() => setSkillsOpen(true)}
                title="Invoke or create a Skill"
              >
                / Skills
              </button>
              {bridge.hostApp === 'excel' && (
                <label
                  style={{ display: 'inline-flex', alignItems: 'center', gap: 4, fontSize: 11, color: 'var(--text-muted)' }}
                  title="Send the selected cells' values and formulas with your question"
                >
                  <input
                    type="checkbox"
                    checked={includeSelection}
                    onChange={(e) => setIncludeSelection(e.target.checked)}
                  />
                  Include selection
                </label>
              )}
            </div>
            {sending ? (
              <button
                type="button"
                className="btn btn-sm"
                style={{ background: '#dc2626', color: '#fff', borderColor: '#dc2626' }}
                onClick={handleStop}
              >
                Stop
              </button>
            ) : (
              <button
                type="button"
                className="btn btn-primary btn-sm"
                disabled={!input.trim()}
                onClick={() => handleSend()}
              >
                <Send size={13} aria-hidden="true" /> Ask GeminiAgent
              </button>
            )}
          </div>
        </div>
      </footer>

      <SkillsModal
        open={skillsOpen}
        skills={skills}
        canAuthorSkills={allowSkillAuthoring}
        onClose={() => setSkillsOpen(false)}
        onSelectSkill={(sk) => setSelectedSkill(sk)}
        onCreateSkill={async (req) => {
          const created = await geminiAgentApi.createSkill(req);
          setSkills((prev) => [...prev.filter((s) => s.name !== created.name), created]);
          showToast(`Saved reusable Skill ${created.slash_command} across ${created.apps.join(', ')}.`);
        }}
        onDeleteSkill={async (skillName) => {
          await geminiAgentApi.deleteSkill(skillName);
          setSkills((prev) => prev.filter((s) => s.name !== skillName));
          showToast(`Deleted custom Skill /${skillName}.`);
        }}
      />

      <SettingsModal
        open={settingsOpen}
        settings={settings}
        onClose={() => setSettingsOpen(false)}
        onSave={async (next) => {
          const saved = await geminiAgentApi.saveSettings(next);
          setSettings(saved);
          showToast(`Switched GeminiAgent backend to ${saved.provider} (${saved.model}).`);
        }}
      />
    </aside>
  );
};
