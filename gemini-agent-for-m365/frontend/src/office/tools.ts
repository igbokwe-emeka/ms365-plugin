import type { HostApp } from '../types/geminiAgent';
import { readOutlookContext } from './outlookAdapter';
import { readPowerPointContext } from './powerpointAdapter';
import { readWordContext } from './wordAdapter';

declare const Excel: any;

function isLiveOfficeHost(): boolean {
  const g = globalThis as any;
  return typeof g.Office !== 'undefined' && Boolean(g.Office?.context?.host);
}

function excelApiSupported(version: string): boolean {
  try {
    const g = globalThis as any;
    return Boolean(g.Office?.context?.requirements?.isSetSupported?.('ExcelApi', version));
  } catch {
    return false;
  }
}

const MAX_TOOL_ROWS = 50;
const MAX_TOOL_COLS = 20;

function slice2d(grid: any[][] | undefined, maxR = MAX_TOOL_ROWS, maxC = MAX_TOOL_COLS): any[][] {
  if (!Array.isArray(grid)) return [];
  return grid.slice(0, maxR).map((row) => (Array.isArray(row) ? row.slice(0, maxC) : []));
}

/**
 * Executes a live read-only or protection-preflight Office.js tool requested by the backend agent loop
 * over the session WebSocket. Never mutates user documents.
 */
export async function executeLiveOfficeTool(
  hostApp: HostApp,
  toolName: string,
  args: Record<string, any>
): Promise<Record<string, any>> {
  if (!isLiveOfficeHost()) {
    return { ok: false, error: 'Live Office.js host not active (browser simulator mode).' };
  }

  try {
    if (hostApp === 'excel' && typeof Excel !== 'undefined') {
      if (toolName === 'list_sheets') {
        return await Excel.run(async (context: any) => {
          const sheets = context.workbook.worksheets;
          sheets.load('items/name,items/visibility');
          await context.sync();
          for (const s of sheets.items) {
            s.protection.load('protected');
          }
          await context.sync();
          return {
            ok: true,
            sheets: sheets.items.map((s: any) => ({
              name: s.name,
              visibility: String(s.visibility || 'Visible'),
              protected: Boolean(s.protection?.protected),
            })),
          };
        });
      }

      if (toolName === 'read_range') {
        const sheetName = String(args.sheet || '');
        const rangeAddr = String(args.range_address || 'A1:J20');
        return await Excel.run(async (context: any) => {
          const ws = sheetName
            ? context.workbook.worksheets.getItemOrNullObject(sheetName)
            : context.workbook.worksheets.getActiveWorksheet();
          ws.load('name,visibility');
          await context.sync();
          if (ws.isNullObject || String(ws.visibility || '').toLowerCase() === 'veryhidden') {
            return { ok: false, error: `Sheet '${sheetName}' not found or VeryHidden.` };
          }
          const rng = ws.getRange(rangeAddr);
          rng.load('address,rowCount,columnCount,values,formulas,numberFormat,format/protection/locked');
          await context.sync();
          return {
            ok: true,
            sheet: ws.name,
            range_address: rng.address,
            rowCount: rng.rowCount,
            columnCount: rng.columnCount,
            locked: Boolean(rng.format?.protection?.locked ?? true),
            values: slice2d(rng.values),
            formulas: slice2d(rng.formulas),
            numberFormat: slice2d(rng.numberFormat),
          };
        });
      }

      if (toolName === 'get_formulas') {
        const sheetName = String(args.sheet || '');
        const rangeAddr = String(args.range_address || 'A1:J30');
        return await Excel.run(async (context: any) => {
          const ws = sheetName
            ? context.workbook.worksheets.getItemOrNullObject(sheetName)
            : context.workbook.worksheets.getActiveWorksheet();
          ws.load('name,visibility');
          await context.sync();
          if (ws.isNullObject || String(ws.visibility || '').toLowerCase() === 'veryhidden') {
            return { ok: false, error: `Sheet '${sheetName}' not found or VeryHidden.` };
          }
          const rng = ws.getRange(rangeAddr);
          rng.load('address,rowIndex,columnIndex,values,formulas');
          await context.sync();
          const formulas: Array<{ row: number; col: number; formula: string; value: any }> = [];
          const fGrid = slice2d(rng.formulas);
          const vGrid = slice2d(rng.values);
          for (let r = 0; r < fGrid.length; r++) {
            for (let c = 0; c < fGrid[r].length; c++) {
              const f = fGrid[r][c];
              if (typeof f === 'string' && f.startsWith('=')) {
                formulas.push({
                  row: rng.rowIndex + r + 1,
                  col: rng.columnIndex + c + 1,
                  formula: f,
                  value: vGrid[r]?.[c] ?? null,
                });
              }
            }
          }
          return { ok: true, sheet: ws.name, range_address: rng.address, formulas };
        });
      }

      if (toolName === 'preflight_protection') {
        const sheetName = String(args.sheet || '');
        const addresses: string[] = Array.isArray(args.addresses) ? args.addresses.map(String) : [];
        return await Excel.run(async (context: any) => {
          const ws = sheetName
            ? context.workbook.worksheets.getItemOrNullObject(sheetName)
            : context.workbook.worksheets.getActiveWorksheet();
          ws.load('name,visibility');
          ws.protection.load('protected');
          await context.sync();
          if (ws.isNullObject || String(ws.visibility || '').toLowerCase() === 'veryhidden') {
            return { ok: false, error: `Sheet '${sheetName}' not found or VeryHidden.` };
          }
          const sheetProtected = Boolean(ws.protection?.protected);
          const checkValidation = excelApiSupported('1.8');
          const loaded = addresses.slice(0, 50).map((addr) => {
            const rng = ws.getRange(addr);
            rng.load('address,formulas,format/protection/locked');
            if (checkValidation) rng.dataValidation.load('type,rule');
            return { addr, rng };
          });
          await context.sync();
          return {
            ok: true,
            sheet: ws.name,
            sheetProtected,
            cells: loaded.map(({ addr, rng }) => {
              const locked = Boolean(rng.format?.protection?.locked ?? true);
              const f = rng.formulas?.[0]?.[0];
              const isFormula = typeof f === 'string' && f.startsWith('=');
              return {
                addr,
                locked,
                isFormula,
                canEdit: !(sheetProtected && locked) && !isFormula,
                dataValidationType: checkValidation ? (rng.dataValidation?.type || 'None') : 'Unsupported',
              };
            }),
          };
        });
      }
    }

    if (hostApp === 'powerpoint' && toolName === 'read_slide') {
      const ctx = await readPowerPointContext();
      const slides = (ctx.data?.slides || []) as Array<{ index: number; texts: string[] }>;
      const idx = Number(args.slide_index || 1);
      return { ok: true, slide: slides.find((s) => s.index === idx) || null, slideCount: ctx.data?.slideCount || slides.length };
    }

    if (hostApp === 'word' && toolName === 'read_doc_section') {
      const ctx = await readWordContext();
      return { ok: true, excerpt: ctx.data?.excerpt || '', comments: ctx.data?.comments || [] };
    }

    if (hostApp === 'outlook' && toolName === 'read_mail_item') {
      const ctx = await readOutlookContext();
      return { ok: true, ...(ctx.data || {}) };
    }

    return { ok: false, error: `Tool '${toolName}' is not available in host '${hostApp}'.` };
  } catch (err: any) {
    return { ok: false, error: err?.message || String(err) };
  }
}
