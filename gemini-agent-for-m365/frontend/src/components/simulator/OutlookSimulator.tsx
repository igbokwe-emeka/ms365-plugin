import React from 'react';
import { Calendar, CheckCircle2, Mail, Paperclip, Send, ShieldCheck } from 'lucide-react';
import type { HostApp, OutlookDraft, OutlookState } from '../../types/geminiAgent';

interface OutlookSimulatorProps {
  outlook: OutlookState;
  selectedEmailId: string;
  onSelectEmail: (id: string) => void;
  onSendDraft: (draftId: string) => void;
  onUpdateDraftBody: (draftId: string, body: string) => void;
  onOpenCrossApp: (app: HostApp) => void;
}

export const OutlookSimulator: React.FC<OutlookSimulatorProps> = ({
  outlook,
  selectedEmailId,
  onSelectEmail,
  onSendDraft,
  onUpdateDraftBody,
  onOpenCrossApp,
}) => {
  const activeEmail = outlook.emails.find((e) => e.id === selectedEmailId) || outlook.emails[0];
  const allDrafts: OutlookDraft[] = [...outlook.drafts, ...outlook.meetingDrafts];

  return (
    <section className="office-canvas-pane" aria-label="Microsoft Outlook Mailbox">
      <header className="office-app-header">
        <div className="office-app-title">
          <Mail size={18} color="var(--app-outlook)" aria-hidden="true" />
          <span>Outlook — {outlook.userName}</span>
          <span className="badge badge-outlook">
            {outlook.emails.filter((e) => e.unread).length} Unread
          </span>
          <span className="badge badge-teal">
            <ShieldCheck size={11} aria-hidden="true" /> Draft-Only Safety Active
          </span>
        </div>
        <div style={{ fontSize: 11.5, color: 'var(--text-muted)' }}>{outlook.userEmail}</div>
      </header>

      <div className="outlook-workspace">
        {/* Inbox Thread List */}
        <nav className="outlook-list" aria-label="Inbox Threads">
          {outlook.emails.map((em) => (
            <button
              key={em.id}
              type="button"
              className={`email-row ${em.id === activeEmail?.id ? 'active' : ''}`}
              onClick={() => onSelectEmail(em.id)}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 6 }}>
                <strong style={{ fontSize: 12.5 }}>{em.fromName}</strong>
                <span style={{ fontSize: 10.5, color: 'var(--text-muted)' }}>{em.receivedAt}</span>
              </div>
              <div
                style={{
                  fontSize: 12,
                  fontWeight: em.unread ? 700 : 500,
                  color: 'var(--text-primary)',
                  overflow: 'hidden',
                  textOverflow: 'ellipsis',
                  whiteSpace: 'nowrap',
                }}
              >
                {em.subject}
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: 5 }}>
                {em.priority === 'high' && <span className="badge badge-powerpoint">P0 Urgent</span>}
                {em.priority === 'medium' && <span className="badge badge-outlook">P1 DSF</span>}
                {em.attachments.length > 0 && (
                  <span style={{ fontSize: 10.5, color: 'var(--text-muted)', display: 'inline-flex', alignItems: 'center', gap: 3 }}>
                    <Paperclip size={11} /> {em.attachments.length}
                  </span>
                )}
              </div>
            </button>
          ))}
        </nav>

        {/* Thread Reader + Calendar Availability + Draft-Only Compose Pane */}
        <div className="outlook-reader">
          {activeEmail && (
            <article
              style={{
                background: 'var(--bg-surface)',
                border: '1px solid var(--border-subtle)',
                borderRadius: 10,
                padding: 16,
                display: 'flex',
                flexDirection: 'column',
                gap: 10,
              }}
            >
              <div>
                <h1 style={{ margin: '0 0 4px', fontSize: 16 }}>{activeEmail.subject}</h1>
                <div style={{ fontSize: 12, color: 'var(--text-muted)' }}>
                  <strong>{activeEmail.fromName}</strong> &lt;{activeEmail.fromEmail}&gt; · {activeEmail.receivedAt}
                </div>
              </div>

              {activeEmail.attachments.length > 0 && (
                <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
                  {activeEmail.attachments.map((att) => {
                    const targetApp: HostApp = att.endsWith('.xlsm')
                      ? 'excel'
                      : att.endsWith('.docx')
                      ? 'word'
                      : 'powerpoint';
                    return (
                      <button
                        key={att}
                        type="button"
                        className="btn btn-sm"
                        onClick={() => onOpenCrossApp(targetApp)}
                      >
                        <Paperclip size={12} /> {att} → Open in {targetApp.toUpperCase()}
                      </button>
                    );
                  })}
                </div>
              )}

              <div style={{ whiteSpace: 'pre-line', lineHeight: 1.6, fontSize: 13 }}>{activeEmail.body}</div>
            </article>
          )}

          {/* Staged Drafts & Calendar Invites (Waiting for Human Send!) */}
          {allDrafts.map((d) => (
            <article key={d.id} className="outlook-draft-card">
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: 8 }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                  {d.kind === 'meeting' ? (
                    <Calendar size={15} color="var(--app-outlook)" />
                  ) : (
                    <Mail size={15} color="var(--app-outlook)" />
                  )}
                  <strong>{d.kind === 'meeting' ? 'Native Draft Calendar Invite' : 'Native Draft Email Reply'}</strong>
                  <span className="badge badge-amber">
                    {d.status === 'sent' ? 'Sent by You' : 'Waiting for You to Click Send'}
                  </span>
                </div>
                {d.status === 'draft' ? (
                  <button type="button" className="btn btn-primary btn-sm" onClick={() => onSendDraft(d.id)}>
                    <Send size={12} /> Send Now
                  </button>
                ) : (
                  <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4, color: 'var(--app-excel)', fontWeight: 700, fontSize: 12 }}>
                    <CheckCircle2 size={14} /> Sent
                  </span>
                )}
              </div>

              <div style={{ fontSize: 12, color: 'var(--text-secondary)' }}>
                <strong>To:</strong> {d.to.join(', ')}
                {d.cc && d.cc.length > 0 && (
                  <>
                    {' · '}
                    <strong>CC:</strong> {d.cc.join(', ')}
                  </>
                )}
              </div>
              <div style={{ fontSize: 12.5, fontWeight: 700 }}>Subject: {d.subject}</div>
              {d.selectedSlot && (
                <div style={{ fontSize: 12, color: 'var(--app-outlook)', fontWeight: 700 }}>
                  Proposed Window: {d.selectedSlot} · {d.location}
                </div>
              )}
              <textarea
                className="form-input"
                rows={5}
                value={d.body}
                disabled={d.status === 'sent'}
                onChange={(e) => onUpdateDraftBody(d.id, e.target.value)}
              />
            </article>
          ))}

          {/* Attendee Free/Busy Schedule Summary */}
          <section
            style={{
              background: 'var(--bg-surface)',
              border: '1px solid var(--border-subtle)',
              borderRadius: 10,
              padding: 12,
              fontSize: 12,
            }}
          >
            <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontWeight: 700, marginBottom: 6 }}>
              <Calendar size={14} color="var(--app-outlook)" />
              Attendee Free/Busy Matrix (Next Week · M365 Graph)
            </div>
            <div style={{ display: 'grid', gap: 5 }}>
              {outlook.calendarAttendees.map((att) => (
                <div key={att.email} style={{ display: 'flex', justifyContent: 'space-between', gap: 8 }}>
                  <strong>{att.name}</strong>
                  <span style={{ color: 'var(--text-muted)' }}>Busy: {att.busy.join(' · ')}</span>
                </div>
              ))}
            </div>
          </section>
        </div>
      </div>
    </section>
  );
};
