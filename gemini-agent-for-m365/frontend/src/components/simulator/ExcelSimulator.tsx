import React from 'react';
import { Download, Eraser, FileSpreadsheet, ShieldCheck } from 'lucide-react';
import type { ExcelWorkbookState } from '../../types/geminiAgent';

interface ExcelSimulatorProps {
  workbook: ExcelWorkbookState;
  onSelectSheet: (name: string) => void;
  onSelectCell: (addr: string) => void;
  onExportXlsx: () => void;
  onClearHighlights?: () => void;
}

function colLetter(idx: number): string {
  let n = idx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export const ExcelSimulator: React.FC<ExcelSimulatorProps> = ({
  workbook,
  onSelectSheet,
  onSelectCell,
  onExportXlsx,
  onClearHighlights,
}) => {
  const sheet = workbook.sheets.find((s) => s.name === workbook.activeSheet) || workbook.sheets[0];
  if (!sheet) return null;

  let selectedCellObj = null as any;
  let hasHighlights = false;
  for (const sh of workbook.sheets) {
    for (const row of sh.rows) {
      for (const c of row) {
        if (c.highlighted) hasHighlights = true;
      }
    }
  }
  for (const row of sheet.rows) {
    for (const c of row) {
      if (c.addr === workbook.selectedCell) {
        selectedCellObj = c;
        break;
      }
    }
  }

  return (
    <section className="office-canvas-pane" aria-label="Microsoft Excel Workbook">
      <header className="office-app-header">
        <div className="office-app-title">
          <FileSpreadsheet size={18} color="var(--app-excel)" aria-hidden="true" />
          <span>{workbook.fileName}</span>
          <span className="badge badge-excel">
            {workbook.isRealWorkspaceFile ? 'Live Workspace .xlsm' : 'Workbook'}
          </span>
          <span className="badge badge-teal">
            <ShieldCheck size={11} aria-hidden="true" />
            {workbook.formulaCount} Live Formulas · {workbook.errorCells.length} Errors
          </span>
        </div>
        <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
          {hasHighlights && onClearHighlights && (
            <button type="button" className="btn btn-sm" onClick={onClearHighlights} title="Restore original corporate cell fills">
              <Eraser size={13} aria-hidden="true" /> Clear Highlights
            </button>
          )}
          <button type="button" className="btn btn-sm" onClick={onExportXlsx}>
            <Download size={13} aria-hidden="true" /> Export .xlsx
          </button>
        </div>
      </header>

      {/* Formula Bar */}
      <div className="excel-formula-bar">
        <span className="excel-addr-box">{workbook.selectedCell}</span>
        <span style={{ color: 'var(--text-muted)', fontWeight: 700 }}>fx</span>
        <div
          style={{
            flex: 1,
            padding: '3px 8px',
            borderRadius: 5,
            background: 'var(--bg-subtle)',
            border: '1px solid var(--border-subtle)',
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
          }}
        >
          {selectedCellObj?.formula
            ? selectedCellObj.formula
            : selectedCellObj?.display || '(empty cell)'}
        </div>
        {selectedCellObj?.isInput && (
          <span className="badge badge-geminiAgent" style={{ fontSize: 10.5 }}>
            Blue Input
          </span>
        )}
        {selectedCellObj?.formula && (
          <span className="badge badge-excel" style={{ fontSize: 10.5 }}>
            Protected Formula
          </span>
        )}
      </div>

      {/* Spreadsheet Grid */}
      <div className="excel-grid-scroll">
        <table className="excel-table">
          <thead>
            <tr>
              <th style={{ width: 36 }}>#</th>
              {Array.from({ length: sheet.colCount }).map((_, cIdx) => (
                <th key={cIdx}>{colLetter(cIdx)}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {sheet.rows.map((row, rIdx) => (
              <tr key={rIdx}>
                <td className="excel-row-num">{rIdx + 1}</td>
                {row.map((cell) => {
                  const isSel = cell.addr === workbook.selectedCell;
                  const cls = [
                    isSel ? 'excel-cell-selected' : '',
                    cell.isInput ? 'excel-cell-input' : '',
                    cell.highlighted === 'changed' ? 'excel-cell-changed' : '',
                    cell.highlighted === 'audited' ? 'excel-cell-audited' : '',
                  ]
                    .filter(Boolean)
                    .join(' ');
                  const isNum = typeof cell.value === 'number';
                  return (
                    <td
                      key={cell.addr}
                      className={cls}
                      style={{ textAlign: isNum ? 'right' : 'left' }}
                      title={
                        cell.previousDisplay
                          ? `${cell.addr}: ${cell.previousDisplay} -> ${cell.display} ${cell.formula ? `(${cell.formula})` : ''}`
                          : cell.formula
                          ? `${cell.addr}: ${cell.display} (${cell.formula})`
                          : `${cell.addr}: ${cell.display}`
                      }
                      onClick={() => onSelectCell(cell.addr)}
                    >
                      {cell.display}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Bottom Sheet Tabs */}
      <nav className="excel-tabs-bar" aria-label="Excel Worksheets">
        {workbook.sheets.map((s) => (
          <button
            key={s.name}
            type="button"
            className={`sheet-tab ${s.name === workbook.activeSheet ? 'active' : ''}`}
            onClick={() => onSelectSheet(s.name)}
          >
            {s.name}
          </button>
        ))}
        <span style={{ marginLeft: 'auto', fontSize: 11, color: 'var(--text-muted)' }}>
          Showing 5 primary tabs of {workbook.totalWorkbookSheets} total sheets
        </span>
      </nav>
    </section>
  );
};
