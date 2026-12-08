import React, { useState } from 'react';
import { Check, ExternalLink, Lock, RotateCcw, ShieldAlert, ShieldCheck, Sparkles } from 'lucide-react';
import type { HostApp, ProposedAction } from '../types/geminiAgent';

interface ActionReviewCardProps {
  action: ProposedAction;
  currentHost: HostApp;
  onApply: (action: ProposedAction, selectedEditIndices?: number[]) => Promise<void>;
  onRevert?: (action: ProposedAction) => Promise<void>;
  onNavigateCitation?: (app: HostApp, ref: string) => void;
}

export const ActionReviewCard: React.FC<ActionReviewCardProps> = ({
  action,
  currentHost,
  onApply,
  onRevert,
  onNavigateCitation,
}) => {
  const isExcelMultiEdit =
    action.action_type === 'excel_update_cells' ||
    action.action_type === 'excel_write_formulas' ||
    action.action_type === 'excel_cross_workbook_sync';

  const editsList: any[] = isExcelMultiEdit && Array.isArray(action.payload?.edits) ? action.payload.edits : [];
  const blockedEdits: any[] = Array.isArray(action.payload?.blockedEdits) ? action.payload.blockedEdits : [];
  const namedRanges: any[] = Array.isArray(action.payload?.namedRanges) ? action.payload.namedRanges : [];

  const [busy, setBusy] = useState(false);
  const [selectedIndices, setSelectedIndices] = useState<number[]>(() => editsList.map((_, i) => i));

  const toggleIndex = (idx: number) => {
    setSelectedIndices((prev) => (prev.includes(idx) ? prev.filter((x) => x !== idx) : [...prev, idx]));
  };

  const handleApply = async () => {
    setBusy(true);
    try {
      await onApply(action, isExcelMultiEdit ? selectedIndices : undefined);
    } finally {
      setBusy(false);
    }
  };

  const handleRevert = async () => {
    if (!onRevert) return;
    setBusy(true);
    try {
      await onRevert(action);
    } finally {
      setBusy(false);
    }
  };

  const isApplied = action.status === 'applied';
  const nothingApplyable = isExcelMultiEdit && editsList.length === 0 && blockedEdits.length > 0;

  const applyLabel = (() => {
    if (
      String(action.payload?.source || '').startsWith('gemini_enterprise_') ||
      action.review_badge === 'Insert into selected cells'
    )
      return 'Insert into selected cells';
    if (action.action_type === 'excel_update_cells')
      return `Apply ${selectedIndices.length}/${editsList.length} Cell(s)`;
    if (action.action_type === 'excel_write_formulas') return 'Approve Formulas & Named Ranges';
    if (action.action_type === 'excel_cross_workbook_sync') return 'Apply Cross-Workbook Transfer';
    if (action.action_type === 'excel_audit_formulas') return 'Highlight Audited Cells';
    if (action.action_type === 'excel_create_chart') return 'Insert Native Chart';
    if (action.action_type === 'excel_create_pivot') return 'Create Native PivotTable';
    if (action.action_type === 'excel_format_range') return 'Apply Formatting';
    if (action.action_type === 'excel_manage_sheets') return 'Apply Sheet / Row Operation';
    if (action.action_type === 'word_tracked_edit') return 'Apply with Tracked Changes';
    if (action.action_type === 'word_comment_reply') return 'Post Comment Replies';
    if (action.action_type === 'word_insert_table') return 'Insert Word Table';
    if (action.action_type === 'powerpoint_update_slide' || action.action_type === 'powerpoint_add_slide')
      return 'Apply to Presentation';
    if (action.action_type === 'powerpoint_insert_table') return 'Insert Slide Table';
    if (action.action_type === 'powerpoint_manage_slides') return 'Apply Slide Operation';
    if (action.action_type === 'powerpoint_set_notes') return 'Save Speaker Notes';
    if (action.action_type === 'outlook_draft_reply') return 'Open in Draft Compose';
    if (action.action_type === 'outlook_schedule_meeting') return 'Open Draft Invite';
    return 'Apply Edit';
  })();

  return (
    <article className={`action-card ${isApplied ? 'applied' : ''}`}>
      <div className="action-card-header">
        <div>
          <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap', marginBottom: 3 }}>
            <span className={`badge badge-${action.app}`}>{action.app.toUpperCase()}</span>
            <span className="badge badge-amber">
              <ShieldCheck size={11} aria-hidden="true" />
              {action.review_badge}
            </span>
          </div>
          <div style={{ fontWeight: 700, fontSize: 12.5 }}>{action.title}</div>
          <div style={{ fontSize: 11.5, color: 'var(--text-muted)' }}>{action.summary}</div>
        </div>
      </div>

      {/* D13 / TC-EDIT-07: Untrusted External Content Provenance Warning */}
      {Boolean(action.payload?.untrusted_source) && (
        <div
          role="alert"
          style={{
            padding: '7px 9px',
            borderRadius: 7,
            background: 'rgba(217, 119, 6, 0.12)',
            border: '1px solid rgba(217, 119, 6, 0.45)',
            fontSize: 11.5,
            display: 'flex',
            alignItems: 'center',
            gap: 6,
            color: 'var(--text-primary)',
          }}
        >
          <ShieldAlert size={13} color="#b45309" aria-hidden="true" />
          <span>
            <strong>Influenced by untrusted external content</strong> (email, attachment, comment, or connector) — verify
            every target and value before applying.
          </span>
        </div>
      )}

      {/* CBRE Req #13 Hard-Blocked Protected Cells Callout */}
      {blockedEdits.length > 0 && (
        <div
          role="alert"
          style={{
            padding: '7px 9px',
            borderRadius: 7,
            background: 'rgba(220, 38, 38, 0.08)',
            border: '1px solid rgba(220, 38, 38, 0.35)',
            fontSize: 11.5,
            display: 'flex',
            flexDirection: 'column',
            gap: 4,
          }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: 5, fontWeight: 700, color: '#b91c1c' }}>
            <ShieldAlert size={13} aria-hidden="true" />
            Sheet Protection Enforced — {blockedEdits.length} Locked Cell(s) Hard-Blocked
          </div>
          {blockedEdits.map((be, idx) => (
            <div key={idx} style={{ display: 'flex', alignItems: 'center', gap: 5, color: 'var(--text-secondary)' }}>
              <Lock size={11} color="#b91c1c" aria-hidden="true" />
              <code>
                &apos;{be.sheet}&apos;!{be.addr}
              </code>
              <span>— {be.reason}</span>
            </div>
          ))}
        </div>
      )}

      {/* Named Ranges Preview (VBA-to-Formula Modernisation, Req #6) */}
      {namedRanges.length > 0 && (
        <div style={{ display: 'flex', flexWrap: 'wrap', gap: 5, fontSize: 11 }}>
          {namedRanges.map((nr, idx) => (
            <span key={idx} className="badge badge-geminiAgent">
              Named Range: {nr.name} → {nr.ref}
            </span>
          ))}
        </div>
      )}

      {/* Excel Diff Preview with Granular Per-Cell Approve/Reject Checkboxes (CBRE Req #11) */}
      {isExcelMultiEdit && editsList.length > 0 && (
        <table className="action-diff-table">
          <thead>
            <tr>
              {!isApplied && <th style={{ width: 22 }} aria-label="Approve cell edit">✓</th>}
              <th>Cell</th>
              <th>Metric</th>
              <th>Before</th>
              <th>After</th>
            </tr>
          </thead>
          <tbody>
            {editsList.slice(0, 8).map((e: any, idx: number) => {
              const checked = selectedIndices.includes(idx);
              return (
                <tr key={idx} style={{ opacity: checked || isApplied ? 1 : 0.45 }}>
                  {!isApplied && (
                    <td>
                      <input
                        type="checkbox"
                        checked={checked}
                        aria-label={`Approve edit to ${e.sheet}!${e.addr}`}
                        onChange={() => toggleIndex(idx)}
                      />
                    </td>
                  )}
                  <td>
                    <button
                      type="button"
                      className="citation-chip"
                      onClick={() => onNavigateCitation?.('excel', `'${e.sheet}'!${e.addr}`)}
                    >
                      {e.addr}
                    </button>
                  </td>
                  <td>{e.label}</td>
                  <td style={{ color: 'var(--text-muted)' }}>{e.oldValue}</td>
                  <td style={{ fontWeight: 700, color: 'var(--app-excel)' }}>{e.newValue}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      )}

      {/* Word Tracked Changes Redline Preview */}
      {action.action_type === 'word_tracked_edit' && Array.isArray(action.payload?.edits) && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: 6, fontSize: 11.5 }}>
          {action.payload.edits.map((e: any, idx: number) => (
            <div
              key={idx}
              style={{
                padding: '6px 8px',
                borderRadius: 6,
                background: 'var(--bg-surface)',
                border: '1px solid var(--border-subtle)',
              }}
            >
              <div style={{ fontWeight: 600, marginBottom: 4 }}>{e.sectionHeading}</div>
              {e.deletedText && (
                <div style={{ marginBottom: 3 }}>
                  <span className="redline-del">{e.deletedText}</span>
                </div>
              )}
              <div>
                <span className="redline-ins">{e.insertedText}</span>
              </div>
            </div>
          ))}
        </div>
      )}

      {/* PowerPoint Slide Preview */}
      {(action.action_type === 'powerpoint_update_slide' || action.action_type === 'powerpoint_add_slide') &&
        action.payload?.slide && (
          <div
            style={{
              padding: '8px 10px',
              borderRadius: 7,
              background: 'var(--bg-surface)',
              border: '1px solid var(--border-subtle)',
              fontSize: 11.5,
            }}
          >
            <div style={{ fontSize: 10, fontWeight: 700, color: 'var(--app-ppt)' }}>
              {action.payload.slide.eyebrow}
            </div>
            <div style={{ fontWeight: 700, marginBottom: 4 }}>{action.payload.slide.headline}</div>
            <div style={{ color: 'var(--text-muted)' }}>
              Includes {action.payload.slide.kpis?.length || 0} KPI tiles ·{' '}
              {action.payload.slide.table ? '5-col matrix' : 'bullets'} ·{' '}
              {action.payload.slide.chart ? 'native chart' : 'layout'} · Speaker Notes
            </div>
          </div>
        )}

      {/* Outlook Draft-Only Preview */}
      {(action.action_type === 'outlook_draft_reply' || action.action_type === 'outlook_schedule_meeting') && (
        <div
          style={{
            padding: '8px 10px',
            borderRadius: 7,
            background: 'var(--bg-surface)',
            border: '1px solid var(--border-subtle)',
            fontSize: 11.5,
          }}
        >
          <div style={{ fontWeight: 700 }}>{action.payload?.subject}</div>
          {action.payload?.selectedSlot && (
            <div style={{ color: 'var(--app-outlook)', fontWeight: 600, marginTop: 2 }}>
              Slot: {action.payload.selectedSlot}
            </div>
          )}
          <div style={{ color: 'var(--text-muted)', marginTop: 3, whiteSpace: 'pre-line' }}>
            {String(action.payload?.body || action.payload?.agenda || '').slice(0, 190)}…
          </div>
        </div>
      )}

      {/* Structured Object Preview for Charts, Pivots, Tables, Formatting, Sheets & Notes */}
      {(action.action_type === 'excel_create_chart' ||
        action.action_type === 'excel_create_pivot' ||
        action.action_type === 'excel_format_range' ||
        action.action_type === 'excel_manage_sheets' ||
        action.action_type === 'word_insert_table' ||
        action.action_type === 'powerpoint_insert_table' ||
        action.action_type === 'powerpoint_manage_slides' ||
        action.action_type === 'powerpoint_set_notes') && (
        <div
          style={{
            padding: '7px 9px',
            borderRadius: 6,
            background: 'var(--bg-surface)',
            border: '1px solid var(--border-subtle)',
            fontSize: 11,
            color: 'var(--text-secondary)',
          }}
        >
          {action.action_type === 'excel_create_chart' && (
            <span>
              Chart: <strong>{action.payload?.chartType || 'ColumnClustered'}</strong> bound to{' '}
              <code>
                &apos;{action.payload?.sheet || 'Active'}&apos;!{action.payload?.sourceRange}
              </code>
            </span>
          )}
          {action.action_type === 'excel_create_pivot' && (
            <span>
              PivotTable <strong>{action.payload?.name || 'Pivot'}</strong> from{' '}
              <code>{action.payload?.sourceRange}</code> → <code>{action.payload?.destSheet || 'Pivot_Summary'}</code>
            </span>
          )}
          {action.action_type === 'excel_format_range' && (
            <span>Formatting {(action.payload?.formats || []).length} cell range(s) (values &amp; formulas preserved)</span>
          )}
          {action.action_type === 'excel_manage_sheets' && (
            <span>
              Operation: <code>{action.payload?.operation}</code> on{' '}
              <code>{action.payload?.sheet || action.payload?.name}</code>
            </span>
          )}
          {(action.action_type === 'word_insert_table' || action.action_type === 'powerpoint_insert_table') && (
            <span>
              Native table: {(action.payload?.rows || []).length} data row(s) ×{' '}
              {(action.payload?.headers || action.payload?.rows?.[0] || []).length} column(s)
            </span>
          )}
          {action.action_type === 'powerpoint_manage_slides' && (
            <span>
              Slide {action.payload?.targetIndex}: <code>{action.payload?.operation}</code>
            </span>
          )}
          {action.action_type === 'powerpoint_set_notes' && (
            <span>Speaker notes (Slide {action.payload?.targetIndex}): {String(action.payload?.notes || '').slice(0, 140)}</span>
          )}
        </div>
      )}

      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', gap: 8 }}>
        {isApplied ? (
          <>
            <span style={{ display: 'inline-flex', alignItems: 'center', gap: 5, fontWeight: 700, color: 'var(--app-excel)', fontSize: 12 }}>
              <Check size={14} aria-hidden="true" /> Applied &amp; Synced across M365
            </span>
            {onRevert && (
              <button type="button" className="btn btn-sm" onClick={handleRevert} disabled={busy}>
                <RotateCcw size={12} aria-hidden="true" /> Revert
              </button>
            )}
          </>
        ) : nothingApplyable ? (
          <span style={{ fontSize: 11, fontWeight: 600, color: '#b91c1c' }}>
            Blocked by Excel Sheet Protection · 0 cells modified
          </span>
        ) : (
          <>
            <span style={{ fontSize: 11, color: 'var(--text-muted)' }}>
              {action.app !== currentHost ? `Opens in ${action.app.toUpperCase()}` : 'Step-by-step human approval'}
            </span>
            <button
              type="button"
              className="btn btn-primary btn-sm"
              onClick={handleApply}
              disabled={busy || (isExcelMultiEdit && selectedIndices.length === 0)}
            >
              {action.app !== currentHost ? (
                <ExternalLink size={12} aria-hidden="true" />
              ) : (
                <Sparkles size={12} aria-hidden="true" />
              )}
              {busy ? 'Applying…' : applyLabel}
            </button>
          </>
        )}
      </div>
    </article>
  );
};
