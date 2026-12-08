import type { HostApp } from '../types/geminiAgent';
import { readOutlookContext } from './outlookAdapter';
import {
  graphFindMeetingTimes,
  graphReadMailAttachments,
  graphReadMailThread,
  graphSearchMailbox,
} from './outlookGraph';
import { readPowerPointContext } from './powerpointAdapter';
import { readWordContext } from './wordAdapter';

declare const Excel: any;
declare const Word: any;
declare const PowerPoint: any;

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
          // Load ONLY dimensions first so huge requests like A:Z never freeze Excel before bounding
          const rawRng = ws.getRange(rangeAddr);
          rawRng.load('address,rowCount,columnCount');
          await context.sync();

          const totalRows = Number(rawRng.rowCount || 0);
          const totalCols = Number(rawRng.columnCount || 0);
          const boundedRows = Math.min(totalRows, MAX_TOOL_ROWS);
          const boundedCols = Math.min(totalCols, MAX_TOOL_COLS);
          const truncated = totalRows > MAX_TOOL_ROWS || totalCols > MAX_TOOL_COLS;
          const rng = truncated
            ? rawRng.getResizedRange(boundedRows - totalRows, boundedCols - totalCols)
            : rawRng;
          rng.load('address,rowCount,columnCount,values,formulas,numberFormat,format/protection/locked');
          await context.sync();
          return {
            ok: true,
            sheet: ws.name,
            range_address: rng.address,
            rowCount: rng.rowCount,
            columnCount: rng.columnCount,
            totalRows,
            totalCols,
            truncated,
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
          const rawRng = ws.getRange(rangeAddr);
          rawRng.load('address,rowCount,columnCount');
          await context.sync();
          const totalRows = Number(rawRng.rowCount || 0);
          const totalCols = Number(rawRng.columnCount || 0);
          const truncated = totalRows > MAX_TOOL_ROWS || totalCols > MAX_TOOL_COLS;
          const rng = truncated
            ? rawRng.getResizedRange(Math.min(totalRows, MAX_TOOL_ROWS) - totalRows, Math.min(totalCols, MAX_TOOL_COLS) - totalCols)
            : rawRng;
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
          return { ok: true, sheet: ws.name, range_address: rng.address, truncated, totalRows, totalCols, formulas };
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

      if (toolName === 'search_workbook') {
        const query = String(args.query || '').trim().toLowerCase();
        const maxResults = Math.max(1, Math.min(50, Number(args.max_results || 25)));
        if (!query) return { ok: false, error: 'search_workbook requires a non-empty query.' };
        return await Excel.run(async (context: any) => {
          const sheets = context.workbook.worksheets;
          sheets.load('items/name,items/visibility');
          await context.sync();
          const visible = sheets.items.filter((s: any) => String(s.visibility || '').toLowerCase() === 'visible');
          // Scan every used cell in bounded row blocks (never load a whole sheet at once), under a total
          // cell budget; anything left unscanned is reported so the model never treats a miss as "absent".
          const BLOCK_CELLS = 50000;
          const TOTAL_CELL_BUDGET = 1000000;
          const colLetters = (idx0: number): string => {
            let s = '';
            let n = idx0 + 1;
            while (n > 0) {
              const rem = (n - 1) % 26;
              s = String.fromCharCode(65 + rem) + s;
              n = Math.floor((n - 1) / 26);
            }
            return s;
          };
          const matches: Array<{ sheet: string; addr: string; value: any; formula: any }> = [];
          const notFullyScanned: string[] = [];
          let scannedCells = 0;
          for (const ws of visible) {
            if (matches.length >= maxResults || scannedCells >= TOTAL_CELL_BUDGET) {
              notFullyScanned.push(ws.name);
              continue;
            }
            const used = ws.getUsedRangeOrNullObject(true);
            used.load('isNullObject,rowCount,columnCount,rowIndex,columnIndex');
            await context.sync();
            if (used.isNullObject) continue;
            const cols = used.columnCount;
            const blockRows = Math.max(1, Math.floor(BLOCK_CELLS / Math.max(1, cols)));
            let r0 = 0;
            for (; r0 < used.rowCount; r0 += blockRows) {
              if (matches.length >= maxResults || scannedCells >= TOTAL_CELL_BUDGET) break;
              const rows = Math.min(blockRows, used.rowCount - r0);
              const block = ws.getRangeByIndexes(used.rowIndex + r0, used.columnIndex, rows, cols);
              block.load('values,formulas');
              await context.sync();
              scannedCells += rows * cols;
              for (let r = 0; r < rows && matches.length < maxResults; r++) {
                for (let c = 0; c < cols && matches.length < maxResults; c++) {
                  const v = block.values?.[r]?.[c];
                  const f = block.formulas?.[r]?.[c];
                  const hay = `${v ?? ''} ${f ?? ''}`.toLowerCase();
                  if (hay.includes(query)) {
                    matches.push({
                      sheet: ws.name,
                      addr: `${colLetters(used.columnIndex + c)}${used.rowIndex + r0 + r + 1}`,
                      value: v,
                      formula: typeof f === 'string' && f.startsWith('=') ? f : null,
                    });
                  }
                }
              }
            }
            if (r0 < used.rowCount && matches.length < maxResults) notFullyScanned.push(ws.name);
          }
          const truncated = matches.length >= maxResults || notFullyScanned.length > 0;
          return {
            ok: true,
            query,
            count: matches.length,
            matches,
            truncated,
            sheetsNotFullyScanned: notFullyScanned,
            scannedCells,
          };
        });
      }

      if (toolName === 'list_named_ranges_and_tables') {
        return await Excel.run(async (context: any) => {
          const wb = context.workbook;
          const names = wb.names;
          const sheets = wb.worksheets;
          names.load('items/name,items/formula,items/value');
          sheets.load('items/name,items/visibility');
          await context.sync();
          const visible = sheets.items.filter((s: any) => String(s.visibility || '').toLowerCase() === 'visible');
          const tableLoads = visible.map((ws: any) => {
            const tbls = ws.tables;
            tbls.load('items/name');
            return { ws, tbls };
          });
          await context.sync();
          const tables: Array<{ sheet: string; name: string }> = [];
          for (const { ws, tbls } of tableLoads) {
            for (const t of tbls.items || []) {
              tables.push({ sheet: ws.name, name: String(t.name || '') });
            }
          }
          return {
            ok: true,
            namedRanges: (names.items || []).slice(0, 100).map((n: any) => ({
              name: n.name,
              formula: n.formula,
              value: n.value,
            })),
            tables,
          };
        });
      }

      if (toolName === 'trace_precedents') {
        const sheetName = String(args.sheet || '');
        const addr = String(args.addr || 'A1');
        return await Excel.run(async (context: any) => {
          const ws = sheetName
            ? context.workbook.worksheets.getItemOrNullObject(sheetName)
            : context.workbook.worksheets.getActiveWorksheet();
          ws.load('name,visibility');
          await context.sync();
          if (ws.isNullObject || String(ws.visibility || '').toLowerCase() === 'veryhidden') {
            return { ok: false, error: `Sheet '${sheetName}' not found or VeryHidden.` };
          }
          const cell = ws.getRange(addr);
          cell.load('address,values,formulas');
          const supportsTrace = excelApiSupported('1.12');
          let precObj: any = null;
          if (supportsTrace) {
            precObj = cell.getDirectPrecedents();
            precObj.areas.load('items/address');
          }
          await context.sync();
          const formula = cell.formulas?.[0]?.[0];
          const precedents: string[] = supportsTrace
            ? (precObj?.areas?.items || []).map((a: any) => String(a.address || ''))
            : Array.from(
                new Set(
                  String(formula || '').match(/(?:'[^']+'|[A-Za-z0-9_]+)?!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}\$?\d+/g) || []
                )
              );
          return {
            ok: true,
            sheet: ws.name,
            addr: cell.address,
            value: cell.values?.[0]?.[0] ?? null,
            formula: typeof formula === 'string' && formula.startsWith('=') ? formula : null,
            precedents,
            method: supportsTrace ? 'ExcelApi_1.12_getDirectPrecedents' : 'formula_reference_parse',
          };
        });
      }
    }

    if (hostApp === 'powerpoint' && toolName === 'read_slide') {
      const idx = Math.max(1, Number(args.slide_index || 1));
      if (typeof PowerPoint !== 'undefined') {
        return await PowerPoint.run(async (context: any) => {
          const slides = context.presentation.slides;
          slides.load('items/id');
          await context.sync();
          const total = slides.items.length;
          if (idx > total) {
            return { ok: false, error: `Slide ${idx} is out of range (presentation has ${total} slide(s)).` };
          }
          const sl = slides.items[idx - 1];
          sl.shapes.load('items/id,items/name,items/type');
          await context.sync();
          const textShapeTypes = new Set(['geometricshape', 'textbox', 'placeholder']);
          const textShapes = (sl.shapes.items || []).filter((sh: any) =>
            textShapeTypes.has(String(sh?.type || '').toLowerCase())
          );
          for (const sh of textShapes) sh.textFrame.textRange.load('text');
          if (textShapes.length > 0) await context.sync();
          const texts = textShapes
            .map((sh: any) => String(sh.textFrame?.textRange?.text || '').trim())
            .filter(Boolean)
            .map((t: string) => t.slice(0, 800));
          return { ok: true, slide: { index: idx, id: String(sl.id || ''), texts }, slideCount: total };
        });
      }
      const ctx = await readPowerPointContext();
      const slides = (ctx.data?.slides || []) as Array<{ index: number; texts: string[] }>;
      const found = slides.find((s) => s.index === idx);
      if (!found) {
        return { ok: false, error: `Slide ${idx} not available in snapshot.` };
      }
      return { ok: true, slide: found, slideCount: ctx.data?.slideCount || slides.length };
    }

    if (hostApp === 'word' && toolName === 'read_doc_section') {
      const query = String(args.query || '').trim();
      if (typeof Word !== 'undefined') {
        return await Word.run(async (context: any) => {
          const paragraphs = context.document.body.paragraphs;
          paragraphs.load('items/text,items/style');
          await context.sync();
          const allParas: Array<{ index: number; style: string; text: string }> = (paragraphs.items || [])
            .map((p: any, i: number) => ({
              index: i,
              style: String(p.style || ''),
              text: String(p.text || '').trim(),
            }))
            .filter((p: any) => p.text.length > 0);

          const headings = allParas
            .filter((p) => /heading/i.test(p.style))
            .slice(0, 40)
            .map((p) => ({ index: p.index, style: p.style, text: p.text.slice(0, 160) }));

          if (query) {
            const qLower = query.toLowerCase();
            const matchIndices = allParas
              .map((p, idx) => (p.text.toLowerCase().includes(qLower) ? idx : -1))
              .filter((idx) => idx >= 0)
              .slice(0, 8);
            const sections = matchIndices.map((idx) => ({
              matchParagraphIndex: allParas[idx].index,
              heading: headings.filter((h) => h.index <= allParas[idx].index).pop()?.text || '',
              paragraphs: allParas
                .slice(Math.max(0, idx - 1), Math.min(allParas.length, idx + 4))
                .map((p) => p.text.slice(0, 800)),
            }));
            return {
              ok: true,
              query,
              matchCount: sections.length,
              totalParagraphs: allParas.length,
              headings,
              sections,
            };
          }

          const joined = allParas.map((p) => p.text).join('\n');
          return {
            ok: true,
            totalParagraphs: allParas.length,
            truncated: joined.length > 4500,
            headings,
            excerpt: joined.slice(0, 4500),
          };
        });
      }
      const ctx = await readWordContext();
      return {
        ok: true,
        excerpt: ctx.data?.excerpt || '',
        headings: ctx.data?.headings || [],
        tables: ctx.data?.tables || [],
        comments: ctx.data?.comments || [],
      };
    }

    if (hostApp === 'outlook') {
      if (toolName === 'read_mail_item') {
        const ctx = await readOutlookContext();
        return { ok: true, ...(ctx.data || {}) };
      }
      if (toolName === 'search_mailbox') {
        return await graphSearchMailbox(String(args.query || ''), Number(args.top || 15));
      }
      if (toolName === 'read_mail_thread') {
        const g = globalThis as any;
        const convId = String(args.conversation_id || g.Office?.context?.mailbox?.item?.conversationId || '');
        return await graphReadMailThread(convId);
      }
      if (toolName === 'find_meeting_times') {
        return await graphFindMeetingTimes(
          Array.isArray(args.attendees) ? args.attendees.map(String) : [],
          Number(args.duration_minutes || 30),
          args.start_iso ? String(args.start_iso) : undefined,
          args.end_iso ? String(args.end_iso) : undefined
        );
      }
      if (toolName === 'read_mail_attachments') {
        // Ids from Graph results are already REST ids; the open item's id is EWS-format and must be converted.
        let itemId = String(args.message_id || '');
        if (!itemId) {
          const g = globalThis as any;
          const mailbox = g.Office?.context?.mailbox;
          const ewsId = String(mailbox?.item?.itemId || '');
          if (ewsId && typeof mailbox?.convertToRestId === 'function') {
            itemId = mailbox.convertToRestId(ewsId, g.Office.MailboxEnums.RestVersion.v2_0);
          } else if (ewsId) {
            return { ok: false, error: 'Cannot convert the open item id for Microsoft Graph on this Outlook host.' };
          }
        }
        return await graphReadMailAttachments(itemId);
      }
    }

    return { ok: false, error: `Tool '${toolName}' is not available in host '${hostApp}'.` };
  } catch (err: any) {
    return { ok: false, error: err?.message || String(err) };
  }
}
