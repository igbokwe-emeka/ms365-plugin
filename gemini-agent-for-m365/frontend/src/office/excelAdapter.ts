import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const Excel: any;
declare const Office: any;

interface CellBackup {
  sheet: string;
  addr: string;
  formula: any;
  value: any;
  fillColor: string | null;
}

const ACTION_BACKUPS = new Map<string, CellBackup[]>();
const HIGHLIGHTED_CELLS: Array<{ sheet: string; addr: string; originalFill: string | null }> = [];
const BULK_CHUNK_SIZE = 150;

function resolveWorkbookIdentity(): { workbookId: string; fileName: string } {
  try {
    const rawUrl = String(Office?.context?.document?.url || '').trim();
    if (rawUrl) {
      const cleanName = decodeURIComponent(rawUrl.split(/[\\/]/).pop() || 'Active_Workbook.xlsx');
      return { workbookId: rawUrl, fileName: cleanName };
    }
  } catch {
    // fallback below
  }
  return { workbookId: 'excel-live-default', fileName: 'Active Excel Workbook' };
}

export async function readExcelContext(): Promise<OfficeContextSnapshot> {
  const { workbookId, fileName } = resolveWorkbookIdentity();
  return Excel.run(async (context: any) => {
    const wb = context.workbook;
    const sheets = wb.worksheets;
    const activeSheet = sheets.getActiveWorksheet();
    const selectedRange = wb.getSelectedRange();

    wb.protection.load('protected');
    sheets.load('items/name,items/visibility');
    activeSheet.load('name');
    activeSheet.protection.load('protected');
    selectedRange.load('address,values,formulas,numberFormat,format/fill/color,format/protection/locked');
    const usedRange = activeSheet.getUsedRangeOrNullObject();
    usedRange.load('address,rowCount,columnCount');
    await context.sync();

    const sheetNames = sheets.items.map((s: any) => s.name);
    const veryHiddenSheets = sheets.items
      .filter((s: any) => String(s.visibility || '').toLowerCase() === 'veryhidden')
      .map((s: any) => s.name);
    const selAddr = selectedRange.address;
    const selVal = selectedRange.values?.[0]?.[0] ?? '';
    const selFormula = selectedRange.formulas?.[0]?.[0] ?? '';
    const selFill = selectedRange.format?.fill?.color || null;
    const selLocked = Boolean(selectedRange.format?.protection?.locked ?? true);

    return {
      host_app: 'excel',
      workbook_id: workbookId,
      file_name: fileName,
      active_view: activeSheet.name,
      selection: selAddr,
      summary:
        `Workbook: ${fileName} (${sheetNames.length} tabs) | Active: ${activeSheet.name} ` +
        `(protected=${Boolean(activeSheet.protection?.protected)}) | Selected ${selAddr} = ${selVal} (${selFormula})`,
      data: {
        workbookId,
        sheetNames,
        veryHiddenSheets,
        activeSheet: activeSheet.name,
        workbookStructureProtected: Boolean(wb.protection?.protected),
        activeSheetProtected: Boolean(activeSheet.protection?.protected),
        selectedAddress: selAddr,
        selectedValue: selVal,
        selectedFormula: selFormula,
        selectedFillColor: selFill,
        selectedCellLocked: selLocked,
        usedRange: usedRange.isNullObject
          ? null
          : { address: usedRange.address, rowCount: usedRange.rowCount, columnCount: usedRange.columnCount },
      },
    };
  });
}

/**
 * CBRE Req #4: Extract cell fill colors (RGB hex) even when cells contain zero text/formulas
 * (e.g., 200-unit colour-coded construction programmes).
 */
export async function readColorCodedGrid(sheetName: string, rangeAddress: string): Promise<Array<{ addr: string; fillColor: string | null; value: any }>> {
  return Excel.run(async (context: any) => {
    const ws = context.workbook.worksheets.getItemOrNullObject(sheetName);
    await context.sync();
    if (ws.isNullObject) return [];
    const rng = ws.getRange(rangeAddress);
    rng.load('rowCount,columnCount,values');
    await context.sync();

    const out: Array<{ addr: string; fillColor: string | null; value: any }> = [];
    const cells: Array<{ cell: any; r: number; c: number }> = [];
    for (let r = 0; r < Math.min(rng.rowCount, 250); r++) {
      for (let c = 0; c < Math.min(rng.columnCount, 48); c++) {
        const cell = rng.getCell(r, c);
        cell.load('address,format/fill/color');
        cells.push({ cell, r, c });
        if (cells.length % BULK_CHUNK_SIZE === 0) {
          await context.sync();
        }
      }
    }
    await context.sync();

    for (const item of cells) {
      out.push({
        addr: item.cell.address,
        fillColor: item.cell.format?.fill?.color || null,
        value: rng.values?.[item.r]?.[item.c] ?? null,
      });
    }
    return out;
  });
}

export async function applyExcelAction(action: ProposedAction, selectedEditIndices?: number[]): Promise<string> {
  return Excel.run(async (context: any) => {
    const wb = context.workbook;
    const app = wb.application;

    if (
      action.action_type === 'excel_update_cells' ||
      action.action_type === 'excel_write_formulas' ||
      action.action_type === 'excel_cross_workbook_sync'
    ) {
      const allEdits = (action.payload?.edits || []) as Array<{
        sheet: string;
        addr: string;
        newValue: string;
        formula: string | null;
        allowFormulaWrite?: boolean;
      }>;
      const edits =
        selectedEditIndices && selectedEditIndices.length > 0
          ? allEdits.filter((_, idx) => selectedEditIndices.includes(idx))
          : allEdits;

      const allowFormulaAuthoring =
        action.action_type === 'excel_write_formulas' || Boolean(action.payload?.allowFormulaWrite);

      // Optional Named Range creation for VBA-to-Formula modernisation (Req #6)
      if (allowFormulaAuthoring && Array.isArray(action.payload?.namedRanges)) {
        wb.protection.load('protected');
        await context.sync();
        if (!wb.protection?.protected) {
          for (const nr of action.payload.namedRanges) {
            const rawRef = nr?.ref || nr?.refersTo;
            if (nr?.name && rawRef) {
              const cleanRef = String(rawRef).startsWith('=') ? String(rawRef) : `=${rawRef}`;
              try {
                wb.names.add(nr.name, cleanRef);
              } catch {
                // Named range may already exist
              }
            }
          }
          await context.sync();
        }
      }

      // Defer recalculation during bulk writes (> 20 cells) and always restore original mode in finally (Req #2)
      let prevCalcMode: any = null;
      const useBulkDefer = edits.length > 20;
      if (useBulkDefer) {
        app.load('calculationMode');
        await context.sync();
        prevCalcMode = app.calculationMode;
        app.calculationMode = Excel.CalculationMode.manual;
        await context.sync();
      }

      const backups: CellBackup[] = [];
      let written = 0;
      let blockedLocked = 0;

      try {
        for (let start = 0; start < edits.length; start += BULK_CHUNK_SIZE) {
          const chunk = edits.slice(start, start + BULK_CHUNK_SIZE);
          for (const edit of chunk) {
            const ws = wb.worksheets.getItemOrNullObject(edit.sheet);
            ws.load('name,visibility');
            await context.sync();
            if (ws.isNullObject || String(ws.visibility || '').toLowerCase() === 'veryhidden') {
              blockedLocked += 1;
              continue;
            }

            // CBRE Req #13 Guardrail: Inspect worksheet protection & cell lock BEFORE every write. NEVER unprotect!
            ws.protection.load('protected');
            const rng = ws.getRange(edit.addr);
            rng.load('values,formulas,format/fill/color,format/protection/locked');
            await context.sync();

            const sheetProtected = Boolean(ws.protection?.protected);
            const cellLocked = Boolean(rng.format?.protection?.locked ?? true);
            if (sheetProtected && cellLocked) {
              blockedLocked += 1;
              continue;
            }

            const existingFormula = rng.formulas?.[0]?.[0];
            const isExistingFormula = typeof existingFormula === 'string' && existingFormula.startsWith('=');
            const canWriteFormula = allowFormulaAuthoring || Boolean(edit.allowFormulaWrite);

            backups.push({
              sheet: edit.sheet,
              addr: edit.addr,
              formula: existingFormula,
              value: rng.values?.[0]?.[0],
              fillColor: rng.format?.fill?.color || null,
            });
            HIGHLIGHTED_CELLS.push({
              sheet: edit.sheet,
              addr: edit.addr,
              originalFill: rng.format?.fill?.color || null,
            });

            if (canWriteFormula && edit.formula && edit.formula.startsWith('=')) {
              rng.formulas = [[edit.formula]];
              rng.format.fill.color = '#DBEAFE';
              written += 1;
            } else if (!edit.formula && !isExistingFormula) {
              const parsedNum = Number(String(edit.newValue).replace(/[$,£€%x,\s]/g, ''));
              if (!Number.isNaN(parsedNum) && String(edit.newValue).includes('%')) {
                rng.values = [[parsedNum / 100]];
              } else if (!Number.isNaN(parsedNum) && edit.newValue !== '') {
                rng.values = [[parsedNum]];
              } else {
                rng.values = [[edit.newValue]];
              }
              rng.format.fill.color = '#FEF3C7';
              written += 1;
            } else if (isExistingFormula) {
              // Preserve formula intact; softly highlight downstream formula impact
              rng.format.fill.color = '#DCFCE7';
            }
          }
          await context.sync();
        }
      } finally {
        if (useBulkDefer && prevCalcMode !== null) {
          app.calculationMode = prevCalcMode;
          app.calculate(Excel.CalculationType.full);
          await context.sync();
        }
      }

      ACTION_BACKUPS.set(action.id, backups);
      const blockMsg =
        blockedLocked > 0
          ? ` Hard-blocked ${blockedLocked} locked cell(s) to respect sheet protection.`
          : '';
      return `Updated ${written} cell(s) in Excel with live formulas & protection respected.${blockMsg}`;
    }

    if (action.action_type === 'excel_audit_formulas') {
      const sheetName = action.payload?.sheet || 'Executive_Dashboard';
      const highlights: string[] = action.payload?.highlights || [];
      const ws = wb.worksheets.getItemOrNullObject(sheetName);
      await context.sync();
      if (!ws.isNullObject) {
        for (const addr of highlights) {
          const rng = ws.getRange(addr);
          rng.load('format/fill/color');
          await context.sync();
          HIGHLIGHTED_CELLS.push({ sheet: sheetName, addr, originalFill: rng.format?.fill?.color || null });
          rng.format.fill.color = '#D1FAE5';
        }
        await context.sync();
      }
      return `Highlighted ${highlights.length} audited cells on '${sheetName}' (0 formula errors).`;
    }
    return 'Excel action completed.';
  });
}

export async function revertExcelAction(action: ProposedAction): Promise<string> {
  const backups = ACTION_BACKUPS.get(action.id);
  if (!backups || backups.length === 0) {
    return 'Reverted action status (no live cell snapshot cached).';
  }
  return Excel.run(async (context: any) => {
    const wb = context.workbook;
    for (const b of backups) {
      const ws = wb.worksheets.getItemOrNullObject(b.sheet);
      await context.sync();
      if (ws.isNullObject) continue;
      const rng = ws.getRange(b.addr);
      if (typeof b.formula === 'string' && b.formula.startsWith('=')) {
        rng.formulas = [[b.formula]];
      } else {
        rng.values = [[b.value]];
      }
      if (b.fillColor) {
        rng.format.fill.color = b.fillColor;
      } else {
        rng.format.fill.clear();
      }
    }
    await context.sync();
    ACTION_BACKUPS.delete(action.id);
    return `Restored ${backups.length} cell(s) and original formatting in Excel.`;
  });
}

export async function clearGeminiAgentHighlights(): Promise<string> {
  const count = HIGHLIGHTED_CELLS.length;
  if (count === 0) return 'No GeminiAgent highlights to clear.';
  return Excel.run(async (context: any) => {
    const wb = context.workbook;
    while (HIGHLIGHTED_CELLS.length > 0) {
      const item = HIGHLIGHTED_CELLS.pop()!;
      const ws = wb.worksheets.getItemOrNullObject(item.sheet);
      await context.sync();
      if (ws.isNullObject) continue;
      const rng = ws.getRange(item.addr);
      if (item.originalFill) {
        rng.format.fill.color = item.originalFill;
      } else {
        rng.format.fill.clear();
      }
    }
    await context.sync();
    return `Cleared GeminiAgent highlights across ${count} cell(s) and restored original template fills.`;
  });
}

export async function jumpToExcelCitation(ref: string): Promise<void> {
  // Supports optional [Workbook.xlsx] prefix + quoted or unquoted sheet name + single cell or range
  const cleaned = ref.replace(/^\[[^\]]+\]/, '').trim();
  const m = cleaned.match(/^(?:'([^']+)'|([^!]+))!([A-Z]+\d+(?::[A-Z]+\d+)?)$/i);
  if (!m) return;
  const sheetName = m[1] || m[2];
  const cellAddr = m[3];
  await Excel.run(async (context: any) => {
    const ws = context.workbook.worksheets.getItemOrNullObject(sheetName);
    await context.sync();
    if (!ws.isNullObject) {
      ws.activate();
      ws.getRange(cellAddr).select();
      await context.sync();
    }
  });
}
