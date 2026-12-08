import type { OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';

declare const Excel: any;
declare const Office: any;

interface CellBackup {
  sheet: string;
  addr: string;
  formula: any;
  value: any;
  fillColor: string | null;
  /** Structural & object undo kinds alongside cell-level snapshots. */
  kind?:
    | 'cell'
    | 'deleted_rows'
    | 'inserted_rows'
    | 'renamed_sheet'
    | 'added_sheet'
    | 'reordered_sheet'
    | 'added_chart'
    | 'added_pivot'
    | 'formatted_range'
    | 'added_name';
  dataAddr?: string;
  formulas?: any[][];
  numberFormats?: any[][];
  formatRestore?: {
    numberFormat?: any[][];
    bold?: boolean | null;
    italic?: boolean | null;
    fontColor?: string | null;
    fillColor?: string | null;
  };
  prevPosition?: number;
  createdSheet?: boolean;
}

/** Row deletes larger than this are refused: their snapshot would not fit the undo store. */
const MAX_DELETE_SNAPSHOT_CELLS = 20000;

const ACTION_BACKUPS = new Map<string, CellBackup[]>();
const HIGHLIGHTED_CELLS: Array<{ sheet: string; addr: string; originalFill: string | null }> = [];
const BULK_CHUNK_SIZE = 150;
const SETTINGS_BACKUP_KEY = 'geminiAgentActionBackupsV1';
const MAX_PERSISTED_BACKUPS = 20;
const MAX_SELECTION_ROWS = 40;
const MAX_SELECTION_COLS = 16;
const MAX_PREVIEW_ROWS = 40;
const MAX_PREVIEW_COLS = 14;

const STRICT_NUMBER_RE = /^[+-]?\s*[$£€]?\s*(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?\s*%?$/;

function parseExcelInputValue(rawValue: unknown, newValue: unknown): string | number | boolean {
  if (typeof rawValue === 'number' && Number.isFinite(rawValue)) {
    return rawValue;
  }
  if (typeof rawValue === 'boolean') {
    return rawValue;
  }
  const str = String(newValue ?? '');
  const trimmed = str.trim();
  if (!trimmed) return '';
  if (STRICT_NUMBER_RE.test(trimmed)) {
    const isPct = trimmed.endsWith('%');
    const numeric = Number(trimmed.replace(/[$£€%,\s]/g, ''));
    if (Number.isFinite(numeric)) {
      return isPct ? numeric / 100 : numeric;
    }
  }
  return str;
}

// Document settings hold ~2 MB per file; keep undo snapshots well below that.
const MAX_PERSISTED_BACKUP_BYTES = 256 * 1024;
const SINGLE_CELL_RE = /^\$?[A-Za-z]{1,3}\$?\d+$/;

function excelApiSupported(version: string): boolean {
  try {
    return Boolean(Office?.context?.requirements?.isSetSupported?.('ExcelApi', version));
  } catch {
    return false;
  }
}

/** Inline list rules ("A,B,C") can be checked client-side; range-sourced lists ("=Lists!A1:A5") cannot. */
function violatesInlineListValidation(dv: any, value: unknown): boolean {
  if (String(dv?.type || '').toLowerCase() !== 'list') return false;
  const source = String(dv?.rule?.list?.source ?? '');
  if (!source || source.startsWith('=')) return false;
  const allowed = source.split(',').map((s) => s.trim().toLowerCase());
  return !allowed.includes(String(value ?? '').trim().toLowerCase());
}

/** Returns true when the backup was saved into the document (survives reload); false = session-only. */
function persistBackupToDocumentSettings(actionId: string, backups: CellBackup[]): boolean {
  ACTION_BACKUPS.set(actionId, backups);
  try {
    if (JSON.stringify(backups).length > MAX_PERSISTED_BACKUP_BYTES) return false;
    const settings = Office?.context?.document?.settings;
    if (!settings?.get || !settings?.set) return false;
    const raw = settings.get(SETTINGS_BACKUP_KEY);
    const store: Record<string, CellBackup[]> = raw && typeof raw === 'object' ? { ...raw } : {};
    store[actionId] = backups;
    const keys = Object.keys(store);
    if (keys.length > MAX_PERSISTED_BACKUPS) {
      for (const oldKey of keys.slice(0, keys.length - MAX_PERSISTED_BACKUPS)) {
        delete store[oldKey];
      }
    }
    settings.set(SETTINGS_BACKUP_KEY, store);
    settings.saveAsync?.(() => {});
    return true;
  } catch {
    // In-memory backup remains available
    return false;
  }
}

function loadBackupFromDocumentSettings(actionId: string): CellBackup[] | undefined {
  const mem = ACTION_BACKUPS.get(actionId);
  if (mem) return mem;
  try {
    const settings = Office?.context?.document?.settings;
    const raw = settings?.get?.(SETTINGS_BACKUP_KEY);
    if (raw && typeof raw === 'object' && Array.isArray(raw[actionId])) {
      return raw[actionId] as CellBackup[];
    }
  } catch {
    // ignore
  }
  return undefined;
}

function deleteBackupFromDocumentSettings(actionId: string): void {
  ACTION_BACKUPS.delete(actionId);
  try {
    const settings = Office?.context?.document?.settings;
    const raw = settings?.get?.(SETTINGS_BACKUP_KEY);
    if (raw && typeof raw === 'object' && actionId in raw) {
      const store = { ...raw };
      delete store[actionId];
      settings.set(SETTINGS_BACKUP_KEY, store);
      settings.saveAsync?.(() => {});
    }
  } catch {
    // ignore
  }
}

function sliceGrid(grid: any[][] | undefined, maxR: number, maxC: number): any[][] {
  if (!Array.isArray(grid)) return [];
  return grid.slice(0, maxR).map((row) => (Array.isArray(row) ? row.slice(0, maxC) : []));
}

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
    selectedRange.load('address,rowCount,columnCount,format/fill/color,format/protection/locked');
    const usedRange = activeSheet.getUsedRangeOrNullObject();
    usedRange.load('address,rowCount,columnCount');
    await context.sync();

    const selR = Math.min(Math.max(1, selectedRange.rowCount || 1), MAX_SELECTION_ROWS);
    const selC = Math.min(Math.max(1, selectedRange.columnCount || 1), MAX_SELECTION_COLS);
    const selBoundedRng =
      typeof selectedRange.getResizedRange === 'function' &&
      (selR < (selectedRange.rowCount || 1) || selC < (selectedRange.columnCount || 1))
        ? selectedRange.getResizedRange(selR - selectedRange.rowCount, selC - selectedRange.columnCount)
        : selectedRange;
    selBoundedRng.load('values,formulas,numberFormat');

    let previewRng: any = null;
    if (!usedRange.isNullObject && usedRange.rowCount > 0 && usedRange.columnCount > 0) {
      const previewR = Math.min(usedRange.rowCount, MAX_PREVIEW_ROWS);
      const previewC = Math.min(usedRange.columnCount, MAX_PREVIEW_COLS);
      previewRng = usedRange.getResizedRange(previewR - usedRange.rowCount, previewC - usedRange.columnCount);
      previewRng.load('address,values,formulas');
    }
    await context.sync();

    const usedPreviewAddress: string | null = previewRng ? previewRng.address : null;
    const usedPreviewValues: any[][] = previewRng ? sliceGrid(previewRng.values, MAX_PREVIEW_ROWS, MAX_PREVIEW_COLS) : [];
    const usedPreviewFormulas: any[][] = previewRng ? sliceGrid(previewRng.formulas, MAX_PREVIEW_ROWS, MAX_PREVIEW_COLS) : [];

    const sheetNames = sheets.items.map((s: any) => s.name);
    const veryHiddenSheets = sheets.items
      .filter((s: any) => String(s.visibility || '').toLowerCase() === 'veryhidden')
      .map((s: any) => s.name);
    const selAddr = selectedRange.address;
    const selVal = selBoundedRng.values?.[0]?.[0] ?? '';
    const selFormula = selBoundedRng.formulas?.[0]?.[0] ?? '';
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
        `(protected=${Boolean(activeSheet.protection?.protected)}) | Selected ${selAddr} ` +
        `(${selectedRange.rowCount}x${selectedRange.columnCount}) = ${selVal} (${selFormula})`,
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
        selectionGrid: {
          address: selAddr,
          rowCount: selectedRange.rowCount,
          columnCount: selectedRange.columnCount,
          values: sliceGrid(selBoundedRng.values, MAX_SELECTION_ROWS, MAX_SELECTION_COLS),
          formulas: sliceGrid(selBoundedRng.formulas, MAX_SELECTION_ROWS, MAX_SELECTION_COLS),
          numberFormat: sliceGrid(selBoundedRng.numberFormat, MAX_SELECTION_ROWS, MAX_SELECTION_COLS),
        },
        usedRange: usedRange.isNullObject
          ? null
          : {
              address: usedRange.address,
              rowCount: usedRange.rowCount,
              columnCount: usedRange.columnCount,
              previewAddress: usedPreviewAddress,
              previewValues: usedPreviewValues,
              previewFormulas: usedPreviewFormulas,
            },
      },
    };
  });
}

/**
 * Extract cell fill colors (RGB hex) even when cells contain zero text/formulas
 * (e.g., colour-coded construction programmes).
 */
export async function readColorCodedGrid(
  sheetName: string,
  rangeAddress: string
): Promise<Array<{ addr: string; fillColor: string | null; value: any }>> {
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
        rawValue?: unknown;
        formula: string | null;
        allowFormulaWrite?: boolean;
      }>;
      const edits =
        selectedEditIndices && selectedEditIndices.length > 0
          ? allEdits.filter((_, idx) => selectedEditIndices.includes(idx))
          : allEdits;

      const allowFormulaAuthoring =
        action.action_type === 'excel_write_formulas' || Boolean(action.payload?.allowFormulaWrite);

      const backups: CellBackup[] = [];

      // Optional Named Range creation for VBA-to-Formula modernisation (D04: Range resolution + inner sync try/catch)
      if (allowFormulaAuthoring && Array.isArray(action.payload?.namedRanges)) {
        wb.protection.load('protected');
        await context.sync();
        if (!wb.protection?.protected) {
          for (const nr of action.payload.namedRanges) {
            const rawRef = String(nr?.ref || nr?.refersTo || '').trim();
            if (!nr?.name || !rawRef) continue;
            const cleanRef = rawRef.startsWith('=') ? rawRef : `=${rawRef}`;
            const noEq = rawRef.replace(/^=/, '').trim();
            const refMatch = noEq.match(/^(?:'([^']+)'|([^!]+))!(.+)$/);
            if (typeof wb.names?.getItemOrNullObject === 'function') {
              try {
                const existing = wb.names.getItemOrNullObject(nr.name);
                existing.load('isNullObject');
                await context.sync();
                if (!existing.isNullObject) continue;
              } catch {
                // proceed to add
              }
              let addedRange = false;
              if (refMatch) {
                const refSheet = refMatch[1] || refMatch[2] || '';
                const refCell = refMatch[3] || '';
                try {
                  const nws = wb.worksheets.getItemOrNullObject(refSheet);
                  await context.sync();
                  if (!nws.isNullObject) {
                    wb.names.add(nr.name, nws.getRange(refCell));
                    await context.sync();
                    addedRange = true;
                    backups.push({ kind: 'added_name', sheet: '', addr: String(nr.name), formula: null, value: null, fillColor: null });
                  }
                } catch {
                  // fall back to string reference below
                }
              }
              if (!addedRange) {
                try {
                  wb.names.add(nr.name, cleanRef);
                  await context.sync();
                  backups.push({ kind: 'added_name', sheet: '', addr: String(nr.name), formula: null, value: null, fillColor: null });
                } catch {
                  // Named range may already exist or reference syntax unsupported on host
                }
              }
            } else {
              try {
                wb.names.add(nr.name, cleanRef);
                await context.sync();
                backups.push({ kind: 'added_name', sheet: '', addr: String(nr.name), formula: null, value: null, fillColor: null });
              } catch {
                // Named range may already exist
              }
            }
          }
        }
      }

      // Defer recalculation during bulk writes (> 20 cells) and always restore original mode in finally
      let prevCalcMode: any = null;
      const useBulkDefer = edits.length > 20;
      if (useBulkDefer) {
        app.load('calculationMode');
        await context.sync();
        prevCalcMode = app.calculationMode;
        app.calculationMode = Excel.CalculationMode.manual;
        await context.sync();
      }

      let written = 0;
      let blockedLocked = 0;
      let blockedValidation = 0;
      let blockedAddress = 0;
      const checkValidation = excelApiSupported('1.8');

      // Group edits by sheet to batch Office.js load/sync round trips
      const editsBySheet = new Map<string, typeof edits>();
      for (const edit of edits) {
        const list = editsBySheet.get(edit.sheet) || [];
        list.push(edit);
        editsBySheet.set(edit.sheet, list);
      }

      try {
        // Phase 1: Batch-resolve all referenced worksheets in one sync
        const sheetHandles = new Map<string, any>();
        for (const sheetName of editsBySheet.keys()) {
          const ws = wb.worksheets.getItemOrNullObject(sheetName);
          ws.load('name,visibility');
          ws.protection.load('protected');
          sheetHandles.set(sheetName, ws);
        }
        await context.sync();

        // Phase 2: Per sheet, batch-load ranges in chunks, check protection/locks, then write in one sync
        for (const [sheetName, sheetEdits] of editsBySheet.entries()) {
          const ws = sheetHandles.get(sheetName);
          if (!ws || ws.isNullObject || String(ws.visibility || '').toLowerCase() === 'veryhidden') {
            blockedLocked += sheetEdits.length;
            continue;
          }
          const sheetProtected = Boolean(ws.protection?.protected);

          for (let start = 0; start < sheetEdits.length; start += BULK_CHUNK_SIZE) {
            const rawChunk = sheetEdits.slice(start, start + BULK_CHUNK_SIZE);
            // Edits write one value per cell; a range address ("A1:B2") would throw on assignment.
            const chunk = rawChunk.filter((edit) => SINGLE_CELL_RE.test(String(edit.addr || '').trim()));
            blockedAddress += rawChunk.length - chunk.length;
            const loaded = chunk.map((edit) => {
              const rng = ws.getRange(edit.addr);
              rng.load('values,formulas,format/fill/color,format/protection/locked');
              return { edit, rng };
            });
            if (loaded.length === 0) continue;
            await context.sync();

            let dvAvailable = false;
            if (checkValidation) {
              try {
                for (const { rng } of loaded) {
                  if (rng.dataValidation?.load) rng.dataValidation.load('type,rule');
                }
                await context.sync();
                dvAvailable = true;
              } catch {
                dvAvailable = false;
              }
            }

            for (const { edit, rng } of loaded) {
              const cellLocked = Boolean(rng.format?.protection?.locked ?? true);
              if (sheetProtected && cellLocked) {
                blockedLocked += 1;
                continue;
              }
              const isValueWrite = !(edit.formula && String(edit.formula).startsWith('='));
              if (
                dvAvailable &&
                isValueWrite &&
                violatesInlineListValidation(rng.dataValidation, parseExcelInputValue(edit.rawValue, edit.newValue))
              ) {
                blockedValidation += 1;
                continue;
              }

              const existingFormula = rng.formulas?.[0]?.[0];
              const isExistingFormula = typeof existingFormula === 'string' && existingFormula.startsWith('=');
              const canWriteFormula = allowFormulaAuthoring || Boolean(edit.allowFormulaWrite);

              backups.push({
                kind: 'cell',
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
                rng.values = [[parseExcelInputValue(edit.rawValue, edit.newValue)]];
                rng.format.fill.color = '#FEF3C7';
                written += 1;
              } else if (isExistingFormula) {
                // Preserve formula intact; softly highlight downstream formula impact
                rng.format.fill.color = '#DCFCE7';
              }
            }
            await context.sync();
          }
        }
      } finally {
        if (useBulkDefer && prevCalcMode !== null) {
          app.calculationMode = prevCalcMode;
          app.calculate(Excel.CalculationType.full);
          await context.sync();
        }
      }

      const persisted = persistBackupToDocumentSettings(action.id, backups);
      const notes: string[] = [];
      if (blockedLocked > 0) notes.push(`Hard-blocked ${blockedLocked} locked cell(s) to respect sheet protection.`);
      if (blockedValidation > 0) notes.push(`Skipped ${blockedValidation} value(s) not allowed by the cell's dropdown list.`);
      if (blockedAddress > 0) notes.push(`Skipped ${blockedAddress} edit(s) with a range address (single cells only).`);
      if (backups.length > 0 && !persisted) notes.push('Undo is available until this pane is closed (snapshot too large to store in the file).');
      if (written === 0 && edits.length > 0 && blockedLocked + blockedValidation + blockedAddress > 0) {
        throw new Error(`No cells were changed. ${notes.join(' ')}`);
      }

      // FR-XL-10: Post-write recalculate & verify optional check cells for newly introduced formula errors
      const verifyCells = Array.isArray(action.payload?.verifyCells) ? (action.payload.verifyCells as Array<{ sheet: string; addr: string }>) : [];
      if (written > 0 && verifyCells.length > 0) {
        app.calculate(Excel.CalculationType.full);
        await context.sync();
        const errHits: string[] = [];
        for (const vc of verifyCells.slice(0, 12)) {
          const vws = wb.worksheets.getItemOrNullObject(vc.sheet);
          await context.sync();
          if (vws.isNullObject) continue;
          const vrng = vws.getRange(vc.addr);
          vrng.load('values');
          await context.sync();
          const val = String(vrng.values?.[0]?.[0] ?? '');
          if (/#REF!|#DIV\/0!|#VALUE!|#NAME\?|#N\/A|#NUM!|#SPILL!/.test(val)) {
            errHits.push(`'${vc.sheet}'!${vc.addr}=${val}`);
          }
        }
        if (errHits.length > 0) {
          notes.push(`WARNING: Post-write recalculation detected formula error(s): ${errHits.join(', ')}.`);
        }
      }
      return `Updated ${written} cell(s) in Excel with live formulas & protection respected.${notes.length ? ' ' + notes.join(' ') : ''}`;
    }

    if (action.action_type === 'excel_create_chart') {
      const sheetName = String(action.payload?.sheet || '');
      const sourceRange = String(action.payload?.sourceRange || '');
      const chartType = String(action.payload?.chartType || 'ColumnClustered');
      const title = String(action.payload?.title || 'Chart');
      if (!sourceRange) throw new Error('excel_create_chart requires payload.sourceRange.');
      const ws = sheetName ? wb.worksheets.getItemOrNullObject(sheetName) : wb.worksheets.getActiveWorksheet();
      ws.load('name');
      ws.protection.load('protected');
      await context.sync();
      if (ws.isNullObject) throw new Error(`Sheet '${sheetName}' not found.`);
      if (ws.protection?.protected) throw new Error(`Sheet '${ws.name}' is protected; cannot insert chart.`);
      const rng = ws.getRange(sourceRange);
      const chart = ws.charts.add(chartType, rng, 'Auto');
      chart.title.text = title;
      chart.setPosition(String(action.payload?.topLeftCell || 'H2'), String(action.payload?.bottomRightCell || 'O18'));
      if (typeof chart.load === 'function') chart.load('name');
      await context.sync();
      persistBackupToDocumentSettings(action.id, [
        { kind: 'added_chart', sheet: String(ws.name), addr: String(chart.name || title), formula: null, value: null, fillColor: null },
      ]);
      return `Inserted native ${chartType} chart "${title}" bound to '${ws.name}'!${sourceRange}.`;
    }

    if (action.action_type === 'excel_create_pivot') {
      const name = String(action.payload?.name || `Pivot_${Date.now().toString().slice(-4)}`);
      const sourceSheet = String(action.payload?.sourceSheet || '');
      const sourceRange = String(action.payload?.sourceRange || '');
      const destSheetName = String(action.payload?.destSheet || 'Pivot_Summary');
      const destCell = String(action.payload?.destCell || 'A3');
      if (!sourceRange) throw new Error('excel_create_pivot requires payload.sourceRange.');
      wb.protection.load('protected');
      const srcWs = sourceSheet ? wb.worksheets.getItemOrNullObject(sourceSheet) : wb.worksheets.getActiveWorksheet();
      srcWs.load('name');
      let dstWs = wb.worksheets.getItemOrNullObject(destSheetName);
      dstWs.load('name');
      await context.sync();
      if (srcWs.isNullObject) throw new Error(`Source sheet '${sourceSheet}' not found.`);
      let createdDestSheet = false;
      if (dstWs.isNullObject) {
        if (wb.protection?.protected) throw new Error('Workbook structure is protected; cannot add pivot sheet.');
        dstWs = wb.worksheets.add(destSheetName);
        createdDestSheet = true;
      }
      const pt = wb.pivotTables.add(name, srcWs.getRange(sourceRange), dstWs.getRange(destCell));
      for (const rField of (action.payload?.rowFields || []) as string[]) {
        pt.rowHierarchies.add(pt.hierarchies.getItem(rField));
      }
      for (const cField of (action.payload?.columnFields || []) as string[]) {
        pt.columnHierarchies.add(pt.hierarchies.getItem(cField));
      }
      for (const dField of (action.payload?.dataFields || []) as string[]) {
        pt.dataHierarchies.add(pt.hierarchies.getItem(dField));
      }
      await context.sync();
      persistBackupToDocumentSettings(action.id, [
        {
          kind: 'added_pivot',
          sheet: destSheetName,
          addr: name,
          formula: null,
          value: null,
          fillColor: null,
          createdSheet: createdDestSheet,
        },
      ]);
      return `Created native PivotTable "${name}" on '${destSheetName}'!${destCell}.`;
    }

    if (action.action_type === 'excel_format_range') {
      const formats = (action.payload?.formats || []) as Array<{
        sheet: string;
        range: string;
        numberFormat?: string;
        bold?: boolean;
        italic?: boolean;
        fontColor?: string;
        fillColor?: string;
      }>;
      let styled = 0;
      const fmtBackups: CellBackup[] = [];
      for (const fmt of formats) {
        const ws = wb.worksheets.getItemOrNullObject(fmt.sheet);
        ws.protection.load('protected');
        await context.sync();
        if (ws.isNullObject || ws.protection?.protected) continue;
        const rng = ws.getRange(fmt.range);
        rng.load('rowCount,columnCount,numberFormat,format/font/bold,format/font/italic,format/font/color,format/fill/color');
        await context.sync();
        if (rng.rowCount * rng.columnCount > 200000) {
          throw new Error(`Range ${fmt.range} is too large for a formatting change; target the populated cells instead.`);
        }
        fmtBackups.push({
          kind: 'formatted_range',
          sheet: fmt.sheet,
          addr: fmt.range,
          formula: null,
          value: null,
          fillColor: null,
          formatRestore: {
            numberFormat: fmt.numberFormat ? rng.numberFormat : undefined,
            bold: typeof fmt.bold === 'boolean' ? Boolean(rng.format?.font?.bold ?? false) : undefined,
            italic: typeof fmt.italic === 'boolean' ? Boolean(rng.format?.font?.italic ?? false) : undefined,
            fontColor: fmt.fontColor ? String(rng.format?.font?.color || '#000000') : undefined,
            fillColor: fmt.fillColor ? (rng.format?.fill?.color || null) : undefined,
          },
        });
        if (fmt.numberFormat) {
          const nf = fmt.numberFormat;
          rng.numberFormat = Array.from({ length: rng.rowCount }, () => Array(rng.columnCount).fill(nf));
        }
        if (typeof fmt.bold === 'boolean') rng.format.font.bold = fmt.bold;
        if (typeof fmt.italic === 'boolean') rng.format.font.italic = fmt.italic;
        if (fmt.fontColor) rng.format.font.color = fmt.fontColor;
        if (fmt.fillColor) rng.format.fill.color = fmt.fillColor;
        styled += 1;
      }
      await context.sync();
      if (fmtBackups.length > 0) persistBackupToDocumentSettings(action.id, fmtBackups);
      return `Applied formatting to ${styled} range(s) without modifying values or formulas.`;
    }

    if (action.action_type === 'excel_manage_sheets') {
      wb.protection.load('protected');
      await context.sync();
      if (wb.protection?.protected) {
        throw new Error('Workbook structure is protected; cannot add, rename, or reorder sheets.');
      }
      const op = String(action.payload?.operation || '');
      if (op === 'add') {
        const name = String(action.payload?.name || 'New_Sheet');
        wb.worksheets.add(name);
        await context.sync();
        persistBackupToDocumentSettings(action.id, [
          { kind: 'added_sheet', sheet: name, addr: '', formula: null, value: null, fillColor: null },
        ]);
        return `Added worksheet '${name}'.`;
      }
      if (op === 'rename') {
        const ws = wb.worksheets.getItemOrNullObject(String(action.payload?.sheet || ''));
        await context.sync();
        if (ws.isNullObject) throw new Error(`Sheet '${action.payload?.sheet}' not found.`);
        const oldName = String(action.payload?.sheet || '');
        ws.name = String(action.payload?.newName || ws.name);
        await context.sync();
        persistBackupToDocumentSettings(action.id, [
          { kind: 'renamed_sheet', sheet: String(ws.name), addr: '', formula: null, value: oldName, fillColor: null },
        ]);
        return `Renamed worksheet '${oldName}' to '${ws.name}'. Undo restores the old name.`;
      }
      if (op === 'reorder' || op === 'move') {
        const ws = wb.worksheets.getItemOrNullObject(String(action.payload?.sheet || ''));
        ws.load('name,position');
        await context.sync();
        if (ws.isNullObject) throw new Error(`Sheet '${action.payload?.sheet}' not found.`);
        const prevPos = Number(ws.position ?? 0);
        const nextPos = Math.max(0, Number(action.payload?.position ?? action.payload?.toIndex ?? 0));
        ws.position = nextPos;
        await context.sync();
        persistBackupToDocumentSettings(action.id, [
          { kind: 'reordered_sheet', sheet: String(ws.name), addr: '', formula: null, value: null, fillColor: null, prevPosition: prevPos },
        ]);
        return `Moved worksheet '${ws.name}' to position ${nextPos}.`;
      }
      if (op === 'insert_rows' || op === 'delete_rows') {
        const ws = wb.worksheets.getItemOrNullObject(String(action.payload?.sheet || ''));
        ws.protection.load('protected');
        await context.sync();
        if (ws.isNullObject || ws.protection?.protected) throw new Error('Sheet not found or protected.');
        const sheetName = String(action.payload?.sheet || '');
        const rowsAddr = String(action.payload?.range || '2:2');
        const rng = ws.getRange(rowsAddr);
        if (op === 'insert_rows') {
          rng.insert(Excel.InsertShiftDirection.down);
          await context.sync();
          persistBackupToDocumentSettings(action.id, [
            { kind: 'inserted_rows', sheet: sheetName, addr: rowsAddr, formula: null, value: null, fillColor: null },
          ]);
          return `Inserted rows ${rowsAddr} on '${sheetName}'.`;
        }
        // Snapshot the populated part of the rows (formulas + number formats) before deleting, so Undo can re-insert them.
        const rowsWhole = rng.getEntireRow();
        rowsWhole.load('address');
        const populated = rowsWhole.getIntersectionOrNullObject(ws.getUsedRange(true));
        populated.load('address,rowCount,columnCount');
        await context.sync();
        const backup: CellBackup = {
          kind: 'deleted_rows',
          sheet: sheetName,
          addr: String(rowsWhole.address).split('!').pop() || rowsAddr,
          formula: null,
          value: null,
          fillColor: null,
        };
        if (!populated.isNullObject) {
          if (populated.rowCount * populated.columnCount > MAX_DELETE_SNAPSHOT_CELLS) {
            throw new Error(
              `Refusing to delete ${populated.rowCount} populated row(s): too large to snapshot for undo. Delete them manually or in smaller batches.`
            );
          }
          populated.load('formulas,numberFormat');
          await context.sync();
          backup.dataAddr = String(populated.address).split('!').pop();
          backup.formulas = populated.formulas;
          backup.numberFormats = populated.numberFormat;
        }
        rng.delete(Excel.DeleteShiftDirection.up);
        await context.sync();
        const persisted = persistBackupToDocumentSettings(action.id, [backup]);
        return (
          `Deleted rows ${rowsAddr} on '${sheetName}'. Undo re-inserts them with their formulas and number formats` +
          `${persisted ? '' : ' (until this pane is closed)'}; references elsewhere that already turned into #REF! are not repaired.`
        );
      }
      return 'Sheet management operation completed.';
    }

    if (action.action_type === 'excel_audit_formulas') {
      const sheetName = action.payload?.sheet || 'Executive_Dashboard';
      const highlights: string[] = action.payload?.highlights || [];
      const ws = wb.worksheets.getItemOrNullObject(sheetName);
      await context.sync();
      if (!ws.isNullObject && highlights.length > 0) {
        const loaded = highlights.map((addr) => {
          const rng = ws.getRange(addr);
          rng.load('format/fill/color');
          return { addr, rng };
        });
        await context.sync();
        for (const { addr, rng } of loaded) {
          HIGHLIGHTED_CELLS.push({ sheet: sheetName, addr, originalFill: rng.format?.fill?.color || null });
          rng.format.fill.color = '#D1FAE5';
        }
        await context.sync();
      }
      return `Highlighted ${highlights.length} audited cells on '${sheetName}'.`;
    }
    return 'Excel action completed.';
  });
}

export async function revertExcelAction(action: ProposedAction): Promise<string> {
  const backups = loadBackupFromDocumentSettings(action.id);
  if (!backups || backups.length === 0) {
    return 'Reverted action status (no live cell snapshot cached).';
  }
  return Excel.run(async (context: any) => {
    const wb = context.workbook;
    const structural = backups.filter((b) => b.kind && b.kind !== 'cell');
    const cellBackups = backups.filter((b) => !b.kind || b.kind === 'cell');
    const notes: string[] = [];

    for (const b of structural) {
      if (b.kind === 'added_name') {
        try {
          const nm = wb.names?.getItemOrNullObject?.(b.addr);
          if (nm) {
            nm.load('isNullObject');
            await context.sync();
            if (!nm.isNullObject && typeof nm.delete === 'function') {
              nm.delete();
              await context.sync();
              notes.push(`Removed named range '${b.addr}'.`);
            }
          }
        } catch {
          // ignore if host lacks NamedItem.delete
        }
        continue;
      }

      const ws = wb.worksheets.getItemOrNullObject(b.sheet);
      await context.sync();
      if (ws.isNullObject) {
        if (b.kind === 'added_pivot') {
          const pt = wb.pivotTables?.getItemOrNullObject?.(b.addr);
          if (pt) {
            await context.sync();
            if (!pt.isNullObject) {
              pt.delete();
              await context.sync();
              notes.push(`Removed PivotTable '${b.addr}'.`);
            }
          }
          continue;
        }
        throw new Error(`Cannot undo: sheet '${b.sheet}' no longer exists.`);
      }

      if (b.kind === 'renamed_sheet') {
        ws.name = String(b.value);
        await context.sync();
        notes.push(`Renamed sheet back to '${b.value}'.`);
      } else if (b.kind === 'added_sheet') {
        ws.delete();
        await context.sync();
        notes.push(`Removed added sheet '${b.sheet}'.`);
      } else if (b.kind === 'reordered_sheet') {
        ws.position = Number(b.prevPosition ?? 0);
        await context.sync();
        notes.push(`Restored '${b.sheet}' to position ${b.prevPosition ?? 0}.`);
      } else if (b.kind === 'inserted_rows') {
        ws.getRange(b.addr).delete(Excel.DeleteShiftDirection?.up || 'Up');
        await context.sync();
        notes.push(`Deleted inserted rows ${b.addr} on '${b.sheet}'.`);
      } else if (b.kind === 'deleted_rows') {
        ws.getRange(b.addr).insert(Excel.InsertShiftDirection.down);
        if (b.dataAddr && b.formulas) {
          const target = ws.getRange(b.dataAddr);
          target.formulas = b.formulas;
          if (b.numberFormats) target.numberFormat = b.numberFormats;
        }
        await context.sync();
        notes.push(`Re-inserted rows ${b.addr} with their formulas and number formats.`);
      } else if (b.kind === 'added_chart') {
        const ch = ws.charts.getItemOrNullObject(b.addr);
        await context.sync();
        if (!ch.isNullObject) {
          ch.delete();
          await context.sync();
          notes.push(`Removed chart '${b.addr}' from '${b.sheet}'.`);
        }
      } else if (b.kind === 'added_pivot') {
        if (b.createdSheet) {
          ws.delete();
          await context.sync();
          notes.push(`Removed PivotTable '${b.addr}' and destination sheet '${b.sheet}'.`);
        } else {
          const pt = wb.pivotTables.getItemOrNullObject(b.addr);
          await context.sync();
          if (!pt.isNullObject) {
            pt.delete();
            await context.sync();
          }
          notes.push(`Removed PivotTable '${b.addr}'.`);
        }
      } else if (b.kind === 'formatted_range' && b.formatRestore) {
        const rng = ws.getRange(b.addr);
        const fr = b.formatRestore;
        if (fr.numberFormat) rng.numberFormat = fr.numberFormat;
        if (typeof fr.bold === 'boolean') rng.format.font.bold = fr.bold;
        if (typeof fr.italic === 'boolean') rng.format.font.italic = fr.italic;
        if (typeof fr.fontColor === 'string') rng.format.font.color = fr.fontColor;
        if (fr.fillColor !== undefined) {
          if (fr.fillColor && !/^#?ffffff$/i.test(fr.fillColor)) rng.format.fill.color = fr.fillColor;
          else rng.format.fill.clear();
        }
        await context.sync();
        notes.push(`Restored formatting on '${b.sheet}'!${b.addr}.`);
      }
    }

    if (cellBackups.length === 0) {
      deleteBackupFromDocumentSettings(action.id);
      return notes.join(' ') || 'Reverted Excel action.';
    }

    const bySheet = new Map<string, CellBackup[]>();
    for (const b of cellBackups) {
      const list = bySheet.get(b.sheet) || [];
      list.push(b);
      bySheet.set(b.sheet, list);
    }

    const sheets = new Map<string, any>();
    for (const sname of bySheet.keys()) {
      sheets.set(sname, wb.worksheets.getItemOrNullObject(sname));
    }
    await context.sync();

    for (const [sname, list] of bySheet.entries()) {
      const ws = sheets.get(sname);
      if (!ws || ws.isNullObject) continue;
      for (const b of list) {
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
    }
    await context.sync();
    deleteBackupFromDocumentSettings(action.id);
    return `Restored ${cellBackups.length} cell(s) and original formatting in Excel.${notes.length ? ' ' + notes.join(' ') : ''}`;
  });
}

export async function clearGeminiAgentHighlights(): Promise<string> {
  const count = HIGHLIGHTED_CELLS.length;
  if (count === 0) return 'No GeminiAgent highlights to clear.';
  return Excel.run(async (context: any) => {
    const wb = context.workbook;
    const items = HIGHLIGHTED_CELLS.splice(0, HIGHLIGHTED_CELLS.length);
    const sheetNames = Array.from(new Set(items.map((i) => i.sheet)));
    const sheets = new Map<string, any>();
    for (const sname of sheetNames) {
      sheets.set(sname, wb.worksheets.getItemOrNullObject(sname));
    }
    await context.sync();

    for (const item of items) {
      const ws = sheets.get(item.sheet);
      if (!ws || ws.isNullObject) continue;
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
