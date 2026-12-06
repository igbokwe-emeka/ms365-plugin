import React from 'react';
import { Download, Presentation, StickyNote } from 'lucide-react';
import type { PowerPointState, SlideSpec } from '../../types/geminiAgent';

interface PowerPointSimulatorProps {
  ppt: PowerPointState;
  activeSlideIndex: number;
  onSelectDeck: (deckId: string) => void;
  onSelectSlide: (idx: number) => void;
  onExportPptx: () => void;
}

const NativeBarChart: React.FC<{ chart: NonNullable<SlideSpec['chart']> }> = ({ chart }) => {
  const maxVal = Math.max(
    1,
    ...chart.series.flatMap((s) => [Math.abs(s.primary), Math.abs(s.secondary)])
  );
  return (
    <div
      style={{
        padding: '10px 12px',
        borderRadius: 8,
        background: 'var(--bg-subtle)',
        border: '1px solid var(--border-subtle)',
      }}
    >
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: 8 }}>
        <strong style={{ fontSize: 11.5 }}>{chart.title}</strong>
        <div style={{ display: 'flex', gap: 10, fontSize: 10.5 }}>
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
            <span style={{ width: 9, height: 9, background: '#0B57D0', borderRadius: 2 }} /> Levered IRR
          </span>
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 4 }}>
            <span style={{ width: 9, height: 9, background: '#0D9488', borderRadius: 2 }} /> Unlevered IRR
          </span>
        </div>
      </div>
      <svg viewBox="0 0 460 118" style={{ width: '100%', height: 112 }} role="img" aria-label={chart.title}>
        <line x1="20" y1="92" x2="445" y2="92" stroke="#cbd5e1" strokeWidth="1" />
        {chart.series.map((s, idx) => {
          const groupW = 420 / chart.series.length;
          const x = 32 + idx * groupW;
          const h1 = Math.max(4, (Math.max(0, s.primary) / maxVal) * 70);
          const h2 = Math.max(4, (Math.max(0, s.secondary) / maxVal) * 70);
          return (
            <g key={s.label}>
              <rect x={x} y={92 - h1} width="26" height={h1} rx="3" fill={s.primary < 0 ? '#dc2626' : '#0B57D0'} />
              <text x={x + 13} y={92 - h1 - 4} fontSize="9.5" fontWeight="700" textAnchor="middle" fill="currentColor">
                {s.primary.toFixed(1)}%
              </text>
              <rect x={x + 30} y={92 - h2} width="26" height={h2} rx="3" fill="#0D9488" />
              <text x={x + 43} y={92 - h2 - 4} fontSize="9.5" fontWeight="600" textAnchor="middle" fill="currentColor">
                {s.secondary.toFixed(1)}%
              </text>
              <text x={x + 28} y="108" fontSize="10" textAnchor="middle" fill="#64748b">
                {s.label}
              </text>
            </g>
          );
        })}
      </svg>
    </div>
  );
};

export const PowerPointSimulator: React.FC<PowerPointSimulatorProps> = ({
  ppt,
  activeSlideIndex,
  onSelectDeck,
  onSelectSlide,
  onExportPptx,
}) => {
  const deck = ppt.decks[ppt.activeDeckId] || Object.values(ppt.decks)[0];
  if (!deck) return null;
  const slide = deck.slides[activeSlideIndex] || deck.slides[0];

  return (
    <section className="office-canvas-pane" aria-label="Microsoft PowerPoint Presentation">
      <header className="office-app-header">
        <div className="office-app-title">
          <Presentation size={18} color="var(--app-ppt)" aria-hidden="true" />
          <span>{deck.fileName}</span>
          <span className="badge badge-powerpoint">{deck.templateName}</span>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
          <select
            className="form-input"
            style={{ padding: '4px 8px', fontSize: 12 }}
            aria-label="Switch active PowerPoint deck"
            value={ppt.activeDeckId}
            onChange={(e) => {
              onSelectDeck(e.target.value);
              onSelectSlide(0);
            }}
          >
            {Object.values(ppt.decks).map((d) => (
              <option key={d.id} value={d.id}>
                {d.fileName} ({d.slides.length} slides)
              </option>
            ))}
          </select>
          <button type="button" className="btn btn-sm" onClick={onExportPptx}>
            <Download size={13} aria-hidden="true" /> Export .pptx
          </button>
        </div>
      </header>

      <div className="ppt-workspace">
        {/* Slide Filmstrip */}
        <nav className="ppt-filmstrip" aria-label="Slide Thumbnails">
          {deck.slides.map((sl, idx) => (
            <button
              key={sl.id}
              type="button"
              className={`ppt-thumb ${idx === activeSlideIndex ? 'active' : ''}`}
              onClick={() => onSelectSlide(idx)}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', fontSize: 10, color: 'var(--text-muted)' }}>
                <strong>Slide {idx + 1}</strong>
                <span>16:9</span>
              </div>
              <div style={{ fontSize: 11, fontWeight: 700, lineHeight: 1.3 }}>{sl.headline}</div>
            </button>
          ))}
        </nav>

        {/* Main 16:9 Canvas + Speaker Notes */}
        <div className="ppt-stage-wrap">
          {slide && (
            <>
              <article className="ppt-slide-canvas">
                <div
                  style={{
                    position: 'absolute',
                    top: 0,
                    left: 0,
                    right: 0,
                    height: 6,
                    background: slide.themeAccent || 'var(--gemini-agent-blue)',
                  }}
                />
                <div>
                  <div
                    style={{
                      fontSize: 10.5,
                      fontWeight: 700,
                      letterSpacing: '0.07em',
                      color: slide.themeAccent || 'var(--gemini-agent-blue)',
                    }}
                  >
                    {slide.eyebrow}
                  </div>
                  <h1 style={{ margin: '2px 0 3px', fontSize: 20, lineHeight: 1.2 }}>{slide.headline}</h1>
                  <div style={{ fontSize: 12, color: 'var(--text-muted)' }}>{slide.subtitle}</div>
                </div>

                {slide.kpis && slide.kpis.length > 0 && (
                  <div className="ppt-kpi-grid">
                    {slide.kpis.map((k, idx) => (
                      <div key={idx} className="ppt-kpi-card">
                        <div style={{ fontSize: 10.5, color: 'var(--text-muted)', fontWeight: 600 }}>{k.label}</div>
                        <div style={{ fontSize: 19, fontWeight: 800, color: slide.themeAccent || 'var(--gemini-agent-blue)' }}>
                          {k.value}
                        </div>
                        <div style={{ fontSize: 10.5, color: 'var(--gemini-agent-teal)', fontWeight: 600 }}>{k.delta}</div>
                      </div>
                    ))}
                  </div>
                )}

                <div
                  style={{
                    display: 'grid',
                    gridTemplateColumns: slide.chart && slide.table ? '1.1fr 0.9fr' : '1fr',
                    gap: 12,
                    alignItems: 'start',
                  }}
                >
                  {slide.table && (
                    <div className="md-table-wrap" style={{ margin: 0 }}>
                      <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 11 }}>
                        <thead>
                          <tr>
                            {slide.table.headers.map((h, i) => (
                              <th
                                key={i}
                                style={{
                                  background: slide.themeAccent || 'var(--gemini-agent-blue)',
                                  color: '#fff',
                                  padding: '5px 7px',
                                  textAlign: 'left',
                                }}
                              >
                                {h}
                              </th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {slide.table.rows.map((r, ri) => (
                            <tr key={ri}>
                              {r.map((c, ci) => (
                                <td
                                  key={ci}
                                  style={{
                                    padding: '4px 7px',
                                    borderBottom: '1px solid var(--border-subtle)',
                                    fontWeight: ci === 0 ? 600 : 500,
                                  }}
                                >
                                  {c}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}

                  {slide.chart && <NativeBarChart chart={slide.chart} />}
                </div>

                {slide.bullets && slide.bullets.length > 0 && (
                  <ul style={{ margin: '2px 0 0', paddingLeft: 18, fontSize: 12.2, color: 'var(--text-secondary)' }}>
                    {slide.bullets.map((b, i) => (
                      <li key={i} style={{ marginBottom: 4 }}>
                        {b}
                      </li>
                    ))}
                  </ul>
                )}
              </article>

              {/* Native Speaker Notes Drawer */}
              <div className="ppt-notes-box">
                <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontWeight: 700, marginBottom: 4 }}>
                  <StickyNote size={14} color="var(--app-ppt)" />
                  Native Speaker Notes (exported to <code>ppt/notesSlides/notesSlide{activeSlideIndex + 1}.xml</code>)
                </div>
                <div style={{ color: 'var(--text-secondary)', lineHeight: 1.5 }}>{slide.speakerNotes}</div>
              </div>
            </>
          )}
        </div>
      </div>
    </section>
  );
};
