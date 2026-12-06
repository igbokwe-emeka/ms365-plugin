import React from 'react';
import { Check, Download, FileText, MessageSquare, ShieldCheck, X } from 'lucide-react';
import type { WordDocState } from '../../types/geminiAgent';

interface WordSimulatorProps {
  doc: WordDocState;
  onAcceptRevision: (sectionId: string, revId: string) => void;
  onRejectRevision: (sectionId: string, revId: string) => void;
  onResolveComment: (commentId: string) => void;
  onExportDocx: () => void;
}

export const WordSimulator: React.FC<WordSimulatorProps> = ({
  doc,
  onAcceptRevision,
  onRejectRevision,
  onResolveComment,
  onExportDocx,
}) => {
  return (
    <section className="office-canvas-pane" aria-label="Microsoft Word Document">
      <header className="office-app-header">
        <div className="office-app-title">
          <FileText size={18} color="var(--app-word)" aria-hidden="true" />
          <span>{doc.fileName}</span>
          <span className="badge badge-word">{doc.templateStyle}</span>
          <span className="badge badge-teal">
            <ShieldCheck size={11} aria-hidden="true" /> Tracked Changes: ON
          </span>
        </div>
        <button type="button" className="btn btn-sm" onClick={onExportDocx}>
          <Download size={13} aria-hidden="true" /> Export .docx
        </button>
      </header>

      <div className="word-workspace">
        {/* Document Page */}
        <article className="word-page">
          <div style={{ borderBottom: '2px solid var(--app-word)', paddingBottom: 10 }}>
            <div style={{ fontSize: 11, fontWeight: 700, letterSpacing: '0.06em', color: 'var(--app-word)' }}>
              INVESTMENT COMMITTEE MEMORANDUM · CONFIDENTIAL
            </div>
            <h1 style={{ margin: '4px 0 4px', fontSize: 21 }}>One Midtown Plaza — Austin CBD Class-A Acquisition</h1>
            <div style={{ fontSize: 12, color: 'var(--text-muted)' }}>
              Styles Preserved: Corporate Heading 1–4 · Auto-Numbering Intact · Native Tracked Changes Active
            </div>
          </div>

          {doc.sections.map((sec) => (
            <section key={sec.id}>
              <h2 className="word-sec-heading">
                {sec.number} {sec.heading}
              </h2>
              <p style={{ margin: '0 0 8px', lineHeight: 1.62, color: 'var(--text-primary)' }}>{sec.text}</p>

              {/* Inline Native Tracked Changes Redlines */}
              {sec.revisions.map((rev) => (
                <div
                  key={rev.id}
                  style={{
                    marginTop: 8,
                    padding: '10px 12px',
                    borderRadius: 8,
                    border: '1px solid var(--border-strong)',
                    borderLeft: `4px solid ${
                      rev.status === 'accepted'
                        ? 'var(--app-excel)'
                        : rev.status === 'rejected'
                        ? 'var(--diff-red-text)'
                        : 'var(--app-word)'
                    }`,
                    background: 'var(--bg-subtle)',
                    display: 'flex',
                    flexDirection: 'column',
                    gap: 6,
                  }}
                >
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
                    <span style={{ fontSize: 11, fontWeight: 700, color: 'var(--app-word)' }}>
                      GeminiAgent Tracked Change · {rev.status.toUpperCase()}
                    </span>
                    {rev.status === 'pending' && (
                      <div style={{ display: 'flex', gap: 6 }}>
                        <button
                          type="button"
                          className="btn btn-success btn-sm"
                          onClick={() => onAcceptRevision(sec.id, rev.id)}
                        >
                          <Check size={12} /> Accept
                        </button>
                        <button
                          type="button"
                          className="btn btn-sm"
                          onClick={() => onRejectRevision(sec.id, rev.id)}
                        >
                          <X size={12} /> Reject
                        </button>
                      </div>
                    )}
                  </div>
                  {rev.deletedText && (
                    <div style={{ fontSize: 12.5 }}>
                      <span className="redline-del">{rev.deletedText}</span>
                    </div>
                  )}
                  <div style={{ fontSize: 12.5 }}>
                    <span className="redline-ins">{rev.insertedText}</span>
                  </div>
                  <div style={{ fontSize: 11, color: 'var(--text-muted)' }}>Rationale: {rev.rationale}</div>
                </div>
              ))}
            </section>
          ))}
        </article>

        {/* Margin Comments Column */}
        <aside style={{ display: 'flex', flexDirection: 'column', gap: 10 }} aria-label="Word Margin Comments">
          <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontWeight: 700, fontSize: 12.5 }}>
            <MessageSquare size={15} color="var(--app-word)" />
            Reviewer Comments ({doc.comments.length})
          </div>
          {doc.comments.map((cmt) => (
            <div key={cmt.id} className="word-comment-card" style={{ opacity: cmt.resolved ? 0.65 : 1 }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', gap: 6 }}>
                <strong>{cmt.author}</strong>
                <span style={{ fontSize: 10.5, color: 'var(--text-muted)' }}>{cmt.timestamp}</span>
              </div>
              <span className="badge badge-word" style={{ width: 'fit-content', fontSize: 10 }}>
                {cmt.role} · {cmt.sectionId.toUpperCase()}
              </span>
              <div style={{ color: 'var(--text-secondary)' }}>{cmt.text}</div>

              {cmt.replies.map((rep) => (
                <div
                  key={rep.id}
                  style={{
                    marginTop: 4,
                    padding: '7px 9px',
                    borderRadius: 6,
                    background: 'var(--gemini-agent-blue-soft)',
                    fontSize: 11.5,
                  }}
                >
                  <div style={{ fontWeight: 700, color: 'var(--gemini-agent-blue)', marginBottom: 2 }}>
                    {rep.author} · {rep.timestamp}
                  </div>
                  <div>{rep.text}</div>
                </div>
              ))}

              <div style={{ display: 'flex', justifyContent: 'flex-end' }}>
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={() => onResolveComment(cmt.id)}
                >
                  {cmt.resolved ? 'Reopen' : 'Resolve Thread'}
                </button>
              </div>
            </div>
          ))}
        </aside>
      </div>
    </section>
  );
};
