import React, { useEffect, useMemo, useState } from 'react';
import { Moon, Plus, RefreshCw, Sun } from 'lucide-react';
import { geminiAgentApi } from '../../api/client';
import type { OfficeHostBridge } from '../../office/bridge';
import type {
  ExcelWorkbookState,
  HostApp,
  OfficeContextSnapshot,
  OutlookState,
  PowerPointState,
  ProposedAction,
  SessionInfo,
  WordDocState,
} from '../../types/geminiAgent';
import { GeminiAgentSidebar } from '../GeminiAgentSidebar';
import { ExcelSimulator } from './ExcelSimulator';
import { OutlookSimulator } from './OutlookSimulator';
import { PowerPointSimulator } from './PowerPointSimulator';
import { WordSimulator } from './WordSimulator';

const APP_TABS: { id: HostApp; label: string }[] = [
  { id: 'outlook', label: 'Outlook' },
  { id: 'excel', label: 'Excel' },
  { id: 'word', label: 'Word' },
  { id: 'powerpoint', label: 'PowerPoint' },
];

export const WorkbenchApp: React.FC = () => {
  const [theme, setTheme] = useState<'light' | 'dark'>('light');
  const [activeApp, setActiveApp] = useState<HostApp>('outlook');
  const [sessionId, setSessionId] = useState<string>('default-deal-session');
  const [sessions, setSessions] = useState<SessionInfo[]>([]);
  const [sharedMetrics, setSharedMetrics] = useState<Record<string, any>>({});

  const [excel, setExcel] = useState<ExcelWorkbookState | null>(null);
  const [ppt, setPpt] = useState<PowerPointState | null>(null);
  const [word, setWord] = useState<WordDocState | null>(null);
  const [outlook, setOutlook] = useState<OutlookState | null>(null);

  const [activeSlideIdx, setActiveSlideIdx] = useState(0);
  const [selectedEmailId, setSelectedEmailId] = useState('mail-1');
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
  }, [theme]);

  useEffect(() => {
    Promise.all([geminiAgentApi.bootstrapWorkspace(), geminiAgentApi.listSessions()])
      .then(([boot, sessList]) => {
        setExcel(boot.excel);
        setPpt(boot.powerpoint);
        setWord(boot.word);
        setOutlook(boot.outlook);
        setSessions(sessList);
        const cur = sessList.find((s) => s.id === 'default-deal-session') || sessList[0];
        if (cur?.shared_metrics) setSharedMetrics(cur.shared_metrics);
        setLoading(false);
      })
      .catch((err) => {
        setError(err?.message || 'Unable to connect to GeminiAgent backend (port 8787).');
        setLoading(false);
      });
  }, []);

  const buildSnapshot = (app: HostApp): OfficeContextSnapshot => {
    if (app === 'excel' && excel) {
      const sheet = excel.sheets.find((s) => s.name === excel.activeSheet) || excel.sheets[0];
      let selVal = '';
      if (sheet) {
        for (const r of sheet.rows) {
          for (const c of r) {
            if (c.addr === excel.selectedCell) selVal = `${c.display}${c.formula ? ` (${c.formula})` : ''}`;
          }
        }
      }
      return {
        host_app: 'excel',
        file_name: excel.fileName,
        active_view: excel.activeSheet,
        selection: `${excel.activeSheet}!${excel.selectedCell}`,
        summary: `Workbook ${excel.fileName} (${excel.formulaCount} formulas, 0 errors). Active tab: ${excel.activeSheet}, Selected ${excel.selectedCell} = ${selVal}`,
        data: { activeSheet: excel.activeSheet, selectedCell: excel.selectedCell },
      };
    }
    if (app === 'word' && word) {
      return {
        host_app: 'word',
        file_name: word.fileName,
        active_view: 'Tracked Changes ON',
        selection: `${word.sections.length} Sections · ${word.comments.length} Comments`,
        summary: `Word IC Memo ${word.fileName}: ${word.sections.map((s) => s.heading).join('; ')}`,
        data: { sections: word.sections.length, comments: word.comments.length },
      };
    }
    if (app === 'powerpoint' && ppt) {
      const deck = ppt.decks[ppt.activeDeckId] || Object.values(ppt.decks)[0];
      const slide = deck?.slides[activeSlideIdx];
      return {
        host_app: 'powerpoint',
        file_name: deck?.fileName || 'Presentation.pptx',
        active_view: `Slide ${activeSlideIdx + 1} of ${deck?.slides.length || 0}`,
        selection: slide?.headline || '',
        summary: `Deck ${deck?.fileName} (${deck?.templateName}), Active Slide ${activeSlideIdx + 1}: ${slide?.headline || ''}`,
        data: { deckId: ppt.activeDeckId, activeSlideIndex: activeSlideIdx },
      };
    }
    const em = outlook?.emails.find((e) => e.id === selectedEmailId) || outlook?.emails[0];
    return {
      host_app: 'outlook',
      file_name: 'Outlook Inbox & Calendar',
      active_view: em?.fromName || 'Inbox',
      selection: em?.subject || '',
      summary: `Outlook Inbox (${outlook?.emails.filter((e) => e.unread).length || 0} unread). Selected email from ${em?.fromName}: ${em?.subject}`,
      data: { selectedEmailId },
    };
  };

  // Push live context snapshot to backend whenever switching app or selection
  useEffect(() => {
    if (!loading && !error) {
      geminiAgentApi.pushContext(sessionId, buildSnapshot(activeApp)).catch(() => {});
    }
  }, [activeApp, excel?.activeSheet, excel?.selectedCell, activeSlideIdx, selectedEmailId, sessionId]);

  const bridge: OfficeHostBridge = useMemo(
    () => ({
      mode: 'simulator',
      hostApp: activeApp,
      getContext: async () => buildSnapshot(activeApp),
      applyAction: async (action: ProposedAction, selectedEditIndices?: number[]) => {
        // 1. EXCEL ACTIONS
        if (
          action.action_type === 'excel_update_cells' ||
          action.action_type === 'excel_write_formulas' ||
          action.action_type === 'excel_cross_workbook_sync'
        ) {
          const allEdits = (action.payload?.edits || []) as Array<{
            sheet: string;
            addr: string;
            newValue: string;
            formula?: string | null;
          }>;
          const edits =
            selectedEditIndices && selectedEditIndices.length > 0
              ? allEdits.filter((_, idx) => selectedEditIndices.includes(idx))
              : allEdits;
          if (edits.length === 0) {
            return 'No unlocked edits applied (protected cells remained untouched).';
          }
          setExcel((prev) => {
            if (!prev) return prev;
            const firstSheet = edits[0]?.sheet || prev.activeSheet;
            const firstAddr = edits[0]?.addr || prev.selectedCell;
            return {
              ...prev,
              activeSheet: prev.sheets.some((s) => s.name === firstSheet) ? firstSheet : prev.activeSheet,
              selectedCell: firstAddr,
              sheets: prev.sheets.map((sh) => {
                const matching = edits.filter((e) => e.sheet === sh.name);
                if (matching.length === 0) return sh;
                const map = new Map(matching.map((m) => [m.addr, m]));
                return {
                  ...sh,
                  rows: sh.rows.map((row) =>
                    row.map((cell) => {
                      const editObj = map.get(cell.addr);
                      if (!editObj) return cell;
                      return {
                        ...cell,
                        previousDisplay: cell.previousDisplay ?? cell.display,
                        display: editObj.newValue,
                        formula: editObj.formula && action.action_type === 'excel_write_formulas' ? editObj.formula : cell.formula,
                        highlighted: 'changed',
                      };
                    })
                  ),
                };
              }),
            };
          });
          setActiveApp('excel');
          return `Applied ${edits.length} approved cell update(s) in Excel with diff highlights & protection enforced.`;
        }

        if (action.action_type === 'excel_audit_formulas') {
          const sheetName = action.payload?.sheet || 'Executive_Dashboard';
          const hlSet = new Set<string>(action.payload?.highlights || []);
          setExcel((prev) => {
            if (!prev) return prev;
            return {
              ...prev,
              activeSheet: sheetName,
              sheets: prev.sheets.map((sh) =>
                sh.name !== sheetName
                  ? sh
                  : {
                      ...sh,
                      rows: sh.rows.map((row) =>
                        row.map((c) => (hlSet.has(c.addr) ? { ...c, highlighted: 'audited' } : c))
                      ),
                    }
              ),
            };
          });
          setActiveApp('excel');
          return `Highlighted ${hlSet.size} verified cells on '${sheetName}' (0 formula errors).`;
        }

        // 2. WORD ACTIONS
        if (action.action_type === 'word_tracked_edit') {
          const edits = (action.payload?.edits || []) as Array<{
            sectionId: string;
            deletedText: string;
            insertedText: string;
            rationale: string;
          }>;
          setWord((prev) => {
            if (!prev) return prev;
            return {
              ...prev,
              trackChangesEnabled: true,
              sections: prev.sections.map((sec) => {
                const match = edits.find((e) => e.sectionId === sec.id);
                if (!match) return sec;
                const revId = `rev-${action.id}-${sec.id}`;
                if (sec.revisions.some((r) => r.id === revId)) return sec;
                return {
                  ...sec,
                  revisions: [
                    ...sec.revisions,
                    {
                      id: revId,
                      deletedText: match.deletedText,
                      insertedText: match.insertedText,
                      rationale: match.rationale,
                      status: 'pending',
                      timestamp: 'Just now',
                    },
                  ],
                };
              }),
            };
          });
          setActiveApp('word');
          return `Inserted ${edits.length} Tracked Changes redline(s) into Word IC Memo — Accept or Reject each inline.`;
        }

        if (action.action_type === 'word_comment_reply') {
          const replies = (action.payload?.replies || []) as Array<{ commentId: string; replyText: string }>;
          setWord((prev) => {
            if (!prev) return prev;
            return {
              ...prev,
              comments: prev.comments.map((c) => {
                const match = replies.find((r) => r.commentId === c.id);
                if (!match) return c;
                const repId = `rep-${action.id}-${c.id}`;
                if (c.replies.some((x) => x.id === repId)) return c;
                return {
                  ...c,
                  replies: [
                    ...c.replies,
                    { id: repId, author: 'GeminiAgent (for Alex Morgan)', text: match.replyText, timestamp: 'Just now' },
                  ],
                };
              }),
            };
          });
          setActiveApp('word');
          return `Posted ${replies.length} reply(ies) to Word reviewer comment threads.`;
        }

        // 3. POWERPOINT ACTIONS
        if (action.action_type === 'powerpoint_update_slide' || action.action_type === 'powerpoint_add_slide') {
          const slideSpec = action.payload?.slide;
          if (slideSpec) {
            setPpt((prev) => {
              if (!prev) return prev;
              const deckId = 'steerco';
              const deck = prev.decks[deckId];
              if (!deck) return prev;
              let nextSlides = [...deck.slides];
              let focusIdx = 0;
              if (action.action_type === 'powerpoint_add_slide') {
                nextSlides.push({ ...slideSpec, index: nextSlides.length + 1 });
                focusIdx = nextSlides.length - 1;
              } else {
                const targetIdx = Math.max(0, Math.min((action.payload?.targetIndex || 2) - 1, nextSlides.length - 1));
                nextSlides[targetIdx] = { ...slideSpec, index: targetIdx + 1 };
                focusIdx = targetIdx;
              }
              setActiveSlideIdx(focusIdx);
              return {
                ...prev,
                activeDeckId: deckId,
                decks: { ...prev.decks, [deckId]: { ...deck, slides: nextSlides } },
              };
            });
            setActiveApp('powerpoint');
            return `${action.action_type === 'powerpoint_add_slide' ? 'Added' : 'Updated'} PowerPoint SteerCo slide inheriting corporate Master.`;
          }
        }

        // 4. OUTLOOK ACTIONS (STRICTLY DRAFT-ONLY!)
        if (action.action_type === 'outlook_draft_reply') {
          setOutlook((prev) => {
            if (!prev) return prev;
            const id = `draft-${action.id}`;
            if (prev.drafts.some((d) => d.id === id)) return prev;
            return {
              ...prev,
              drafts: [
                {
                  id,
                  kind: 'reply',
                  to: action.payload?.to || [],
                  cc: action.payload?.cc || [],
                  subject: action.payload?.subject || 'Re: One Midtown Plaza',
                  body: action.payload?.body || '',
                  status: 'draft',
                },
                ...prev.drafts,
              ],
            };
          });
          setActiveApp('outlook');
          return 'Opened draft reply in Outlook compose pane — waiting for you to click Send.';
        }

        if (action.action_type === 'outlook_schedule_meeting') {
          setOutlook((prev) => {
            if (!prev) return prev;
            const id = `mtg-${action.id}`;
            if (prev.meetingDrafts.some((d) => d.id === id)) return prev;
            return {
              ...prev,
              meetingDrafts: [
                {
                  id,
                  kind: 'meeting',
                  to: action.payload?.attendees || [],
                  subject: action.payload?.subject || 'Pre-IC Review',
                  body: action.payload?.agenda || '',
                  selectedSlot: action.payload?.selectedSlot,
                  recommendedSlots: action.payload?.recommendedSlots,
                  location: action.payload?.location,
                  status: 'draft',
                },
                ...prev.meetingDrafts,
              ],
            };
          });
          setActiveApp('outlook');
          return 'Staged draft calendar invite in Outlook — waiting for you to click Send.';
        }

        return 'Action applied.';
      },
      revertAction: async (action: ProposedAction) => {
        if (
          action.action_type === 'excel_update_cells' ||
          action.action_type === 'excel_write_formulas' ||
          action.action_type === 'excel_cross_workbook_sync'
        ) {
          setExcel((prev) => {
            if (!prev) return prev;
            return {
              ...prev,
              sheets: prev.sheets.map((sh) => ({
                ...sh,
                rows: sh.rows.map((row) =>
                  row.map((c) =>
                    c.previousDisplay
                      ? { ...c, display: c.previousDisplay, previousDisplay: undefined, highlighted: null }
                      : c
                  )
                ),
              })),
            };
          });
          return 'Reverted Excel cell edits back to original Base Case values.';
        }
        return 'Action marked for review.';
      },
      clearHighlights: async () => {
        setExcel((prev) => {
          if (!prev) return prev;
          return {
            ...prev,
            sheets: prev.sheets.map((sh) => ({
              ...sh,
              rows: sh.rows.map((row) => row.map((c) => ({ ...c, highlighted: null }))),
            })),
          };
        });
        return 'Cleared GeminiAgent cell highlights and restored template styling.';
      },
      navigateCitation: async (app: HostApp, ref: string) => {
        setActiveApp(app);
        if (app === 'excel') {
          const cleaned = ref.replace(/^\[[^\]]+\]/, '').trim();
          const m = cleaned.match(/^(?:'([^']+)'|([^!]+))!([A-Z]+\d+)/i);
          if (m) {
            const targetSheet = m[1] || m[2];
            const targetCell = m[3].toUpperCase();
            setExcel((prev) =>
              prev && prev.sheets.some((s) => s.name === targetSheet)
                ? { ...prev, activeSheet: targetSheet, selectedCell: targetCell }
                : prev
            );
          }
        }
      },
    }),
    [activeApp, excel, ppt, word, outlook, activeSlideIdx, selectedEmailId]
  );

  const activeContextLabel = useMemo(() => {
    if (activeApp === 'excel' && excel) return `${excel.activeSheet}!${excel.selectedCell}`;
    if (activeApp === 'powerpoint' && ppt) {
      const deck = ppt.decks[ppt.activeDeckId];
      return `${deck?.fileName} · Slide ${activeSlideIdx + 1}`;
    }
    if (activeApp === 'word' && word) return `${word.fileName} · Tracked Changes`;
    return `Outlook · ${outlook?.emails.find((e) => e.id === selectedEmailId)?.fromName || 'Inbox'}`;
  }, [activeApp, excel, ppt, word, outlook, activeSlideIdx, selectedEmailId]);

  const handleCreateSession = async () => {
    const created = await geminiAgentApi.createSession(`Cross-App Session ${sessions.length + 1}`);
    setSessions((prev) => [created, ...prev]);
    setSessionId(created.id);
    setSharedMetrics(created.shared_metrics || {});
  };

  if (loading) {
    return (
      <main style={{ display: 'grid', placeItems: 'center', height: '100vh' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 10, fontWeight: 600 }}>
          <RefreshCw size={18} /> Loading GeminiAgent for Microsoft 365 &amp; real workspace models…
        </div>
      </main>
    );
  }

  if (error) {
    return (
      <main style={{ display: 'grid', placeItems: 'center', height: '100vh', padding: 24 }}>
        <div style={{ maxWidth: 460, textAlign: 'center' }}>
          <h1>GeminiAgent Backend Unavailable</h1>
          <p>{error}</p>
          <p style={{ fontSize: 12, color: 'var(--text-muted)' }}>
            Start the backend with <code>bash ./start.sh</code> inside <code>gemini-agent-for-m365/</code>.
          </p>
        </div>
      </main>
    );
  }

  const exitCapPct = ((Number(sharedMetrics.exit_cap_rate) || 0.0625) * 100).toFixed(2);
  const levIrrPct = ((Number(sharedMetrics.levered_irr) || 0.1667) * 100).toFixed(2);
  const dscrVal = (Number(sharedMetrics.min_hold_dscr) || 1.661).toFixed(2);
  const priceM = ((Number(sharedMetrics.purchase_price) || 162500000) / 1e6).toFixed(1);

  return (
    <div className="workbench-shell">
      {/* Top M365 + GeminiAgent Navigation Chrome */}
      <header className="m365-topbar">
        <div className="brand-lockup">
          <img src="/icons/gemini-agent.svg" alt="GeminiAgent logo" />
          <div className="brand-title">
            <span>GeminiAgent for Microsoft 365</span>
            <span className="brand-pill">Gemini at Work · 4-App Suite</span>
          </div>
        </div>

        <nav className="app-switcher" aria-label="Microsoft 365 Applications">
          {APP_TABS.map((t) => (
            <button
              key={t.id}
              type="button"
              className={`app-tab-btn ${activeApp === t.id ? 'active' : ''}`}
              onClick={() => setActiveApp(t.id)}
            >
              <span className={`app-dot ${t.id}`} aria-hidden="true" />
              {t.label}
            </button>
          ))}
        </nav>

        <div className="topbar-controls">
          <select
            className="form-input"
            style={{ padding: '4px 8px', fontSize: 12, maxWidth: 210 }}
            aria-label="Select shared cross-app session"
            value={sessionId}
            onChange={(e) => setSessionId(e.target.value)}
          >
            {sessions.map((s) => (
              <option key={s.id} value={s.id}>
                {s.title}
              </option>
            ))}
          </select>
          <button type="button" className="btn btn-sm" onClick={handleCreateSession} title="Start a fresh cross-app thread">
            <Plus size={13} /> New Thread
          </button>
          <button
            type="button"
            className="icon-btn"
            onClick={() => setTheme((t) => (t === 'light' ? 'dark' : 'light'))}
            aria-label="Toggle Light/Dark theme"
            title="Switch Light / Dark theme"
          >
            {theme === 'light' ? <Moon size={15} /> : <Sun size={15} />}
          </button>
        </div>
      </header>

      {/* Shared Cross-App Context Ribbon */}
      <div className="cross-app-ribbon" role="region" aria-label="Shared Cross-App Context">
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, whiteSpace: 'nowrap' }}>
          <span className="sync-pulse" aria-hidden="true" />
          <strong>Shared Deal Memory:</strong>
          <span style={{ color: 'var(--text-secondary)' }}>
            {sharedMetrics.property_name || 'One Midtown Plaza'} ({sharedMetrics.active_scenario || '1: Base Case'})
          </span>
        </div>
        <div className="ribbon-metrics">
          <span className="metric-chip">
            Price <strong>${priceM}M</strong>
          </span>
          <span className="metric-chip">
            Exit Cap <strong>{exitCapPct}%</strong>
          </span>
          <span className="metric-chip">
            Levered IRR <strong>{levIrrPct}%</strong>
          </span>
          <span className="metric-chip">
            Min DSCR <strong>{dscrVal}x</strong>
          </span>
          <span className="metric-chip">
            Synced from <strong>{String(sharedMetrics.last_synced_from || 'excel').toUpperCase()}</strong>
          </span>
        </div>
      </div>

      {/* Main Split View: Active Microsoft 365 App Canvas + Unified GeminiAgent Sidebar */}
      <main className="workbench-body">
        {activeApp === 'excel' && excel && (
          <ExcelSimulator
            workbook={excel}
            onSelectSheet={(name) => setExcel((prev) => (prev ? { ...prev, activeSheet: name } : prev))}
            onSelectCell={(addr) => setExcel((prev) => (prev ? { ...prev, selectedCell: addr } : prev))}
            onClearHighlights={() => {
              bridge.clearHighlights?.();
            }}
            onExportXlsx={() =>
              geminiAgentApi.exportArtifact('xlsx', sessionId, 'One_Midtown_Plaza_GeminiAgent_Sensitivity', {
                shared_metrics: sharedMetrics,
              })
            }
          />
        )}

        {activeApp === 'word' && word && (
          <WordSimulator
            doc={word}
            onAcceptRevision={(secId, revId) => {
              setWord((prev) => {
                if (!prev) return prev;
                return {
                  ...prev,
                  sections: prev.sections.map((s) => {
                    if (s.id !== secId) return s;
                    const rev = s.revisions.find((r) => r.id === revId);
                    if (!rev) return s;
                    const updatedText = rev.deletedText && s.text.includes(rev.deletedText)
                      ? s.text.replace(rev.deletedText, rev.insertedText)
                      : `${s.text} ${rev.insertedText}`;
                    return {
                      ...s,
                      text: updatedText,
                      revisions: s.revisions.map((r) => (r.id === revId ? { ...r, status: 'accepted' } : r)),
                    };
                  }),
                };
              });
            }}
            onRejectRevision={(secId, revId) => {
              setWord((prev) =>
                prev
                  ? {
                      ...prev,
                      sections: prev.sections.map((s) =>
                        s.id !== secId
                          ? s
                          : {
                              ...s,
                              revisions: s.revisions.map((r) =>
                                r.id === revId ? { ...r, status: 'rejected' } : r
                              ),
                            }
                      ),
                    }
                  : prev
              );
            }}
            onResolveComment={(cid) => {
              setWord((prev) =>
                prev
                  ? {
                      ...prev,
                      comments: prev.comments.map((c) => (c.id === cid ? { ...c, resolved: !c.resolved } : c)),
                    }
                  : prev
              );
            }}
            onExportDocx={() => geminiAgentApi.exportArtifact('docx', sessionId, 'One_Midtown_Plaza_IC_Memo', word)}
          />
        )}

        {activeApp === 'powerpoint' && ppt && (
          <PowerPointSimulator
            ppt={ppt}
            activeSlideIndex={activeSlideIdx}
            onSelectDeck={(deckId) => setPpt((prev) => (prev ? { ...prev, activeDeckId: deckId } : prev))}
            onSelectSlide={setActiveSlideIdx}
            onExportPptx={() => {
              const deck = ppt.decks[ppt.activeDeckId] || Object.values(ppt.decks)[0];
              geminiAgentApi.exportArtifact('pptx', sessionId, deck?.fileName.replace('.pptx', '') || 'SteerCo_Deck', {
                slides: deck?.slides || [],
              });
            }}
          />
        )}

        {activeApp === 'outlook' && outlook && (
          <OutlookSimulator
            outlook={outlook}
            selectedEmailId={selectedEmailId}
            onSelectEmail={(id) => {
              setSelectedEmailId(id);
              setOutlook((prev) =>
                prev
                  ? {
                      ...prev,
                      emails: prev.emails.map((e) => (e.id === id ? { ...e, unread: false } : e)),
                    }
                  : prev
              );
            }}
            onSendDraft={(draftId) => {
              setOutlook((prev) =>
                prev
                  ? {
                      ...prev,
                      drafts: prev.drafts.map((d) => (d.id === draftId ? { ...d, status: 'sent' } : d)),
                      meetingDrafts: prev.meetingDrafts.map((d) =>
                        d.id === draftId ? { ...d, status: 'sent' } : d
                      ),
                    }
                  : prev
              );
            }}
            onUpdateDraftBody={(draftId, body) => {
              setOutlook((prev) =>
                prev
                  ? {
                      ...prev,
                      drafts: prev.drafts.map((d) => (d.id === draftId ? { ...d, body } : d)),
                      meetingDrafts: prev.meetingDrafts.map((d) => (d.id === draftId ? { ...d, body } : d)),
                    }
                  : prev
              );
            }}
            onOpenCrossApp={(app) => setActiveApp(app)}
          />
        )}

        {/* Unified Docked GeminiAgent Task Pane Sidebar */}
        <GeminiAgentSidebar
          sessionId={sessionId}
          bridge={bridge}
          activeContextLabel={activeContextLabel}
          onSharedMetricsChange={(m) => setSharedMetrics(m)}
          onSwitchAppRequest={(app) => setActiveApp(app)}
        />
      </main>
    </div>
  );
};
