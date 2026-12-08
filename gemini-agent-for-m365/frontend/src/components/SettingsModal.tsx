import React, { useEffect, useRef, useState } from 'react';
import { CheckCircle2, Cloud, Download, Shield, FileCheck2, X } from 'lucide-react';
import { geminiAgentApi } from '../api/client';
import { connectMicrosoftGraph, graphAuthConfigured } from '../office/graphAuth';
import { GRAPH_SCOPES } from '../office/outlookGraph';
import type { AuditEvent, GeminiAgentStatus, ProviderMode, ProviderSettings } from '../types/geminiAgent';

interface SettingsModalProps {
  open: boolean;
  settings: ProviderSettings;
  onClose: () => void;
  onSave: (settings: ProviderSettings) => Promise<void>;
}

export const SettingsModal: React.FC<SettingsModalProps> = ({ open, settings, onClose, onSave }) => {
  const ref = useRef<HTMLDialogElement>(null);
  const [tab, setTab] = useState<'cloud' | 'deploy' | 'policy' | 'audit'>('cloud');
  const [form, setForm] = useState<ProviderSettings>(settings);
  const [saving, setSaving] = useState(false);
  const [auditEvents, setAuditEvents] = useState<AuditEvent[]>([]);
  const [agentStatus, setAgentStatus] = useState<GeminiAgentStatus | null>(null);
  const [graphStatus, setGraphStatus] = useState('');
  const [policy, setPolicy] = useState<Record<string, any> | null>(null);

  useEffect(() => {
    setForm(settings);
  }, [settings]);

  useEffect(() => {
    const dlg = ref.current;
    if (!dlg) return;
    if (open && !dlg.open) {
      dlg.showModal();
      geminiAgentApi.getAuditLog().then(setAuditEvents).catch(() => {});
      geminiAgentApi.getGeminiAgentStatus().then(setAgentStatus).catch(() => {});
      geminiAgentApi.getAdminPolicy().then(setPolicy).catch(() => {});
    }
    if (!open && dlg.open) dlg.close();
  }, [open]);

  const handleSave = async (e: React.FormEvent) => {
    e.preventDefault();
    setSaving(true);
    try {
      await onSave(form);
      geminiAgentApi.getGeminiAgentStatus().then(setAgentStatus).catch(() => {});
      onClose();
    } finally {
      setSaving(false);
    }
  };

  return (
    <dialog
      ref={ref}
      className="gemini-agent-dialog"
      onCancel={(e) => {
        e.preventDefault();
        onClose();
      }}
      onClick={(e) => {
        if (e.target === ref.current) onClose();
      }}
    >
      <div className="dialog-inner">
        <header className="dialog-header">
          <div>
            <h2 style={{ margin: 0, fontSize: 15.5, display: 'flex', alignItems: 'center', gap: 7 }}>
              <Cloud size={16} color="var(--gemini-agent-blue)" aria-hidden="true" />
              GeminiAgent · Cloud, Deployment &amp; Governance
            </h2>
            <div style={{ fontSize: 12, color: 'var(--text-muted)' }}>
              Configure Google Cloud GeminiAgent (stateful Interactions API), Vertex AI, Gemini API, or Local Sandbox.
            </div>
          </div>
          <button type="button" className="icon-btn" onClick={onClose} aria-label="Close Settings">
            <X size={16} />
          </button>
        </header>

        <div style={{ display: 'flex', gap: 8, padding: '10px 18px 0', borderBottom: '1px solid var(--border-subtle)' }}>
          <button
            type="button"
            className={`btn btn-sm ${tab === 'cloud' ? 'btn-primary' : 'btn-ghost'}`}
            onClick={() => setTab('cloud')}
          >
            Cloud Backend
          </button>
          <button
            type="button"
            className={`btn btn-sm ${tab === 'deploy' ? 'btn-primary' : 'btn-ghost'}`}
            onClick={() => setTab('deploy')}
          >
            Install in Microsoft 365
          </button>
          <button
            type="button"
            className={`btn btn-sm ${tab === 'policy' ? 'btn-primary' : 'btn-ghost'}`}
            onClick={() => {
              setTab('policy');
              geminiAgentApi.getAdminPolicy().then(setPolicy).catch(() => {});
            }}
          >
            Admin Policy
          </button>
          <button
            type="button"
            className={`btn btn-sm ${tab === 'audit' ? 'btn-primary' : 'btn-ghost'}`}
            onClick={() => {
              setTab('audit');
              geminiAgentApi.getAuditLog().then(setAuditEvents).catch(() => {});
            }}
          >
            Audit Log ({auditEvents.length})
          </button>
        </div>

        <div className="dialog-body">
          {tab === 'cloud' && (
            <form id="gemini-agent-settings-form" onSubmit={handleSave} style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              <div className="form-field">
                <label htmlFor="provider-select">GeminiAgent Intelligence Provider</label>
                <select
                  id="provider-select"
                  className="form-input"
                  value={form.provider}
                  onChange={(e) => setForm({ ...form, provider: e.target.value as ProviderMode })}
                >
                  <option value="gemini_enterprise">Gemini Enterprise agent — StreamAssist as the signed-in Google user</option>
                  <option value="gemini_agent">GeminiAgent — Vertex AI Stateful Interactions API (Live Tool Loop)</option>
                  <option value="vertex_ai">Google Cloud Vertex AI (Enterprise ADC · Live Tool Loop · ZDR)</option>
                  <option value="gemini_api">Google Gemini API (Direct API Key · Live Tool Loop)</option>
                  <option value="local_sandbox">Local Sandbox Engine (Demo Mode Only — Offline Deterministic)</option>
                </select>
              </div>

              {form.provider === 'gemini_enterprise' && (
                <>
                  <div className="form-field">
                    <label htmlFor="ge-proj">Google Cloud project ID</label>
                    <input
                      id="ge-proj"
                      className="form-input"
                      placeholder="your-gcp-project-id"
                      value={form.gcp_project}
                      onChange={(e) => setForm({ ...form, gcp_project: e.target.value })}
                    />
                  </div>
                  <div className="form-field">
                    <label htmlFor="ge-engine">Gemini Enterprise app (engine) ID</label>
                    <input
                      id="ge-engine"
                      className="form-input"
                      placeholder="my-gemini-enterprise-app_1234567890"
                      value={form.discovery_engine_id}
                      onChange={(e) => setForm({ ...form, discovery_engine_id: e.target.value })}
                    />
                  </div>
                  <div className="form-field">
                    <label htmlFor="ge-loc">Engine location</label>
                    <select
                      id="ge-loc"
                      className="form-input"
                      value={form.discovery_location || 'global'}
                      onChange={(e) => setForm({ ...form, discovery_location: e.target.value })}
                    >
                      <option value="global">global</option>
                      <option value="us">us</option>
                      <option value="eu">eu</option>
                    </select>
                  </div>
                  <div className="form-field">
                    <label htmlFor="ge-agent">Agent ID (e.g. Sobi; empty = default assistant)</label>
                    <input
                      id="ge-agent"
                      className="form-input"
                      placeholder="agent id"
                      value={form.gemini_enterprise_agent_id || ''}
                      onChange={(e) => setForm({ ...form, gemini_enterprise_agent_id: e.target.value })}
                    />
                  </div>
                  <p style={{ fontSize: 11, color: 'var(--text-muted)', margin: 0 }}>
                    The model is chosen by the Gemini Enterprise agent, not here. Each user needs a Gemini Enterprise
                    licence and the Discovery Engine User role.
                  </p>
                </>
              )}

              {form.provider !== 'gemini_enterprise' && (
              <div className="form-field">
                <label htmlFor="model-select">GeminiAgent Model</label>
                <select
                  id="model-select"
                  className="form-input"
                  value={form.model}
                  onChange={(e) => setForm({ ...form, model: e.target.value })}
                >
                  <option value="gemini-3.8-flash">gemini-3.8-flash (Recommended — Fast GeminiAgent Reasoning &amp; Multi-Tab Excel)</option>
                  <option value="gemini-3.1-pro-preview">gemini-3.1-pro-preview (Deep Financial Modeling, Audit &amp; VBA Modernisation)</option>
                  <option value="gemini-4-argon">gemini-4-argon (Next-Gen GeminiAgent Reasoning)</option>
                  <option value="gemini-2.5-pro">gemini-2.5-pro (Vertex AI / Direct API)</option>
                </select>
              </div>
              )}

              {form.provider === 'gemini_api' && (
                <div className="form-field">
                  <label htmlFor="api-key">Gemini API Key</label>
                  <input
                    id="api-key"
                    type="password"
                    className="form-input"
                    placeholder="AIza..."
                    value={form.gemini_api_key}
                    onChange={(e) => setForm({ ...form, gemini_api_key: e.target.value })}
                  />
                </div>
              )}

              {(form.provider === 'gemini_agent' || form.provider === 'vertex_ai') && (
                <>
                  <div className="form-field">
                    <label htmlFor="gcp-proj">Google Cloud Project ID</label>
                    <input
                      id="gcp-proj"
                      className="form-input"
                      placeholder="your-gcp-project-id"
                      value={form.gcp_project}
                      onChange={(e) => setForm({ ...form, gcp_project: e.target.value })}
                    />
                  </div>
                  <div className="form-field">
                    <label htmlFor="gcp-loc">Region / Location</label>
                    <input
                      id="gcp-loc"
                      className="form-input"
                      placeholder={form.provider === 'gemini_agent' ? 'global' : 'us-central1'}
                      value={form.gcp_location}
                      onChange={(e) => setForm({ ...form, gcp_location: e.target.value })}
                    />
                  </div>
                </>
              )}

              {form.provider === 'gemini_agent' && (
                <>
                  <div className="form-field">
                    <label htmlFor="gemini-agent-agent-id">GeminiAgent Resource ID (optional)</label>
                    <input
                      id="gemini-agent-agent-id"
                      className="form-input"
                      placeholder="agent-resource-id (optional)"
                      value={form.gemini_agent_id || ''}
                      onChange={(e) => setForm({ ...form, gemini_agent_id: e.target.value })}
                    />
                  </div>

                  {agentStatus && (
                    <div
                      style={{
                        padding: '8px 10px',
                        borderRadius: 8,
                        background: agentStatus.connected ? 'var(--gemini-agent-teal-soft)' : 'var(--bg-subtle)',
                        border: '1px solid var(--border-subtle)',
                        display: 'flex',
                        alignItems: 'center',
                        gap: 8,
                        fontSize: 11.5,
                      }}
                    >
                      <CheckCircle2
                        size={15}
                        color={agentStatus.connected ? 'var(--gemini-agent-teal)' : 'var(--text-muted)'}
                        style={{ flexShrink: 0 }}
                      />
                      <div>
                        {agentStatus.connected ? (
                          <>
                            <strong>Connected to GeminiAgent:</strong>{' '}
                            <code>{agentStatus.project}/{agentStatus.agent_id}</code> ({agentStatus.base_agent}) · Stateful Interactions API live.
                          </>
                        ) : (
                          <>
                            <strong>GeminiAgent status:</strong> {agentStatus.error || 'Not verified yet'}
                          </>
                        )}
                      </div>
                    </div>
                  )}
                </>
              )}

              <div
                style={{
                  padding: 10,
                  borderRadius: 8,
                  background: 'var(--gemini-agent-blue-soft)',
                  display: 'flex',
                  alignItems: 'flex-start',
                  gap: 8,
                  fontSize: 12,
                }}
              >
                <Shield size={16} color="var(--gemini-agent-blue)" style={{ flexShrink: 0, marginTop: 1 }} />
                <div>
                  <strong>GeminiAgent Compliance &amp; Safety Guardrails Active:</strong> Zero data retention, M365 ACL enforcement,
                  native Word Tracked Changes, Excel sheet/cell protection, and Outlook Draft-Only compose safety.
                </div>
              </div>
            </form>
          )}

          {tab === 'deploy' && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
              <p style={{ margin: 0, fontSize: 12.5 }}>
                GeminiAgent for Microsoft 365 ships with production-ready Office Add-in manifests compatible with{' '}
                <strong>Excel, PowerPoint, Word, and Outlook</strong> (Mac Desktop, Windows Desktop, and Microsoft 365 on the Web):
              </p>
              <div style={{ display: 'grid', gap: 8 }}>
                <div className="connector-row">
                  <div>
                    <strong>Unified M365 JSON Manifest</strong>
                    <div style={{ fontSize: 11.5, color: 'var(--text-muted)' }}>
                      Deploy all 4 apps org-wide via M365 Admin Center → Integrated Apps
                    </div>
                  </div>
                  <a className="btn btn-primary btn-sm" href={geminiAgentApi.manifestDownloadUrl('unified-manifest.json')} download>
                    <Download size={13} /> unified-manifest.json
                  </a>
                </div>
                <div className="connector-row">
                  <div>
                    <strong>Excel, Word &amp; PowerPoint XML Manifest</strong>
                    <div style={{ fontSize: 11.5, color: 'var(--text-muted)' }}>
                      Sideload directly into Desktop Mac/Win or Office Web Add-ins
                    </div>
                  </div>
                  <a className="btn btn-sm" href={geminiAgentApi.manifestDownloadUrl('manifest-excel-word-ppt.xml')} download>
                    <Download size={13} /> manifest-excel-word-ppt.xml
                  </a>
                </div>
                <div className="connector-row">
                  <div>
                    <strong>Outlook Mail &amp; Calendar XML Manifest</strong>
                    <div style={{ fontSize: 11.5, color: 'var(--text-muted)' }}>
                      Install in Outlook Web → Get Add-ins → My Add-ins → Add from file
                    </div>
                  </div>
                  <a className="btn btn-sm" href={geminiAgentApi.manifestDownloadUrl('manifest-outlook.xml')} download>
                    <Download size={13} /> manifest-outlook.xml
                  </a>
                </div>
              </div>
              <div className="connector-row" style={{ alignItems: 'center' }}>
                <div style={{ fontSize: 12 }}>
                  <strong>Microsoft Graph (Outlook search, threads, attachments, free/busy)</strong>
                  <div style={{ color: 'var(--text-muted)' }}>
                    {graphAuthConfigured()
                      ? graphStatus || 'Signs in with your Microsoft account; tokens stay in this task pane.'
                      : 'Not configured: set VITE_ENTRA_CLIENT_ID for this build.'}
                  </div>
                </div>
                <button
                  type="button"
                  className="btn btn-sm"
                  disabled={!graphAuthConfigured()}
                  onClick={async () => {
                    try {
                      await connectMicrosoftGraph(GRAPH_SCOPES);
                      setGraphStatus('Connected.');
                    } catch (err: any) {
                      setGraphStatus(`Could not connect: ${err?.message || String(err)}`);
                    }
                  }}
                >
                  Connect Microsoft Graph
                </button>
              </div>
              <div style={{ fontSize: 12, padding: 10, borderRadius: 8, background: 'var(--bg-subtle)', border: '1px solid var(--border-subtle)' }}>
                <strong>Quick Sideload Taskpane URL:</strong> <code>https://localhost:3000/taskpane.html</code> (auto-detects{' '}
                <code>Office.context.host</code> and connects to this exact GeminiAgent cross-app server).
              </div>
            </div>
          )}

          {tab === 'policy' && policy && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
              <div style={{ fontSize: 12, color: 'var(--text-muted)' }}>
                Organization feature gates &amp; retention policy (admin rights required to save).
              </div>
              {(
                [
                  ['allow_uploads', 'Allow reference file uploads (.pdf, .docx, .xlsx)'],
                  ['allow_automatic_mode', 'Allow Automatic execution mode (≤10 input cells)'],
                  ['allow_skill_authoring', 'Allow custom SKILL.md creation, update & deletion'],
                  ['allow_cross_app', 'Allow cross-app context sharing across Excel, Word, PPT & Outlook'],
                  ['allow_feedback', 'Allow thumbs up / down response feedback'],
                ] as const
              ).map(([key, label]) => (
                <label key={key} className="connector-row" style={{ cursor: 'pointer', fontSize: 12 }}>
                  <span>{label}</span>
                  <input
                    type="checkbox"
                    checked={Boolean(policy[key])}
                    onChange={(e) => setPolicy({ ...policy, [key]: e.target.checked })}
                  />
                </label>
              ))}
              <div className="form-field">
                <label htmlFor="retention-days">Content Retention TTL (days)</label>
                <input
                  id="retention-days"
                  type="number"
                  min={1}
                  max={3650}
                  className="form-input"
                  value={policy.retention_days ?? 30}
                  onChange={(e) => setPolicy({ ...policy, retention_days: Number(e.target.value || 30) })}
                />
              </div>
              <button
                type="button"
                className="btn btn-primary btn-sm"
                onClick={async () => {
                  setSaving(true);
                  try {
                    const saved = await geminiAgentApi.saveAdminPolicy(policy);
                    setPolicy(saved);
                  } finally {
                    setSaving(false);
                  }
                }}
                disabled={saving}
              >
                {saving ? 'Saving Policy…' : 'Save Organization Policy'}
              </button>
            </div>
          )}

          {tab === 'audit' && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 7 }}>
              {auditEvents.length === 0 ? (
                <div style={{ color: 'var(--text-muted)', fontSize: 12 }}>No audit events recorded yet.</div>
              ) : (
                auditEvents.map((ev) => (
                  <div key={ev.id} className="connector-row" style={{ alignItems: 'flex-start' }}>
                    <div style={{ display: 'flex', flexDirection: 'column', gap: 2 }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                        <FileCheck2 size={13} color="var(--gemini-agent-teal)" />
                        <span className={`badge badge-${ev.host_app}`}>{ev.host_app.toUpperCase()}</span>
                        <code style={{ fontSize: 11 }}>{ev.event_type}</code>
                      </div>
                      <div style={{ fontSize: 12 }}>{ev.summary}</div>
                    </div>
                    <span style={{ fontSize: 10.5, color: 'var(--text-muted)', whiteSpace: 'nowrap' }}>
                      {ev.created_at.slice(11, 19)} UTC
                    </span>
                  </div>
                ))
              )}
            </div>
          )}
        </div>

        <footer className="dialog-footer">
          <button type="button" className="btn" onClick={onClose}>
            Close
          </button>
          {tab === 'cloud' && (
            <button type="submit" form="gemini-agent-settings-form" className="btn btn-primary" disabled={saving}>
              {saving ? 'Saving…' : 'Save Cloud Configuration'}
            </button>
          )}
        </footer>
      </div>
    </dialog>
  );
};
