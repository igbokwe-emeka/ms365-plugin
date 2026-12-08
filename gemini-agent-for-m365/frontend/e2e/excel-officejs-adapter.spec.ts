import { expect, test } from '@playwright/test';
import {
  applyExcelAction,
  clearGeminiAgentHighlights,
  jumpToExcelCitation,
  readColorCodedGrid,
  readExcelContext,
  revertExcelAction,
} from '../src/office/excelAdapter';
import { applyWordAction, revertWordAction } from '../src/office/wordAdapter';
import { applyPowerPointAction, readPowerPointContext, revertPowerPointAction } from '../src/office/powerpointAdapter';
import { executeLiveOfficeTool } from '../src/office/tools';

interface MockCell {
  value: any;
  formula: any;
  fillColor: string | null;
  locked: boolean;
}

function createMockOfficeExcelHost(opts: {
  fileUrl?: string;
  workbookProtected?: boolean;
  sheets: Record<
    string,
    {
      protected?: boolean;
      visibility?: string;
      cells: Record<string, Partial<MockCell>>;
    }
  >;
}) {
  const unprotectCalls: string[] = [];
  const addedNames: Array<{ name: string; ref: string }> = [];
  const calcModeHistory: string[] = [];
  let fullCalcCount = 0;
  let activeSheetName = Object.keys(opts.sheets)[0];
  let selectedAddress = 'A1';

  const sheetData: Record<
    string,
    { protected: boolean; visibility: string; cells: Record<string, MockCell> }
  > = {};

  for (const [sname, sdef] of Object.entries(opts.sheets)) {
    const cells: Record<string, MockCell> = {};
    for (const [addr, cdef] of Object.entries(sdef.cells)) {
      cells[addr.toUpperCase()] = {
        value: cdef.value ?? '',
        formula: cdef.formula ?? (cdef.value ?? ''),
        fillColor: cdef.fillColor ?? null,
        locked: cdef.locked ?? true,
      };
    }
    sheetData[sname] = {
      protected: Boolean(sdef.protected),
      visibility: sdef.visibility || 'Visible',
      cells,
    };
  }

  const getCell = (sname: string, addr: string): MockCell => {
    const key = addr.toUpperCase().split(':')[0];
    if (!sheetData[sname].cells[key]) {
      sheetData[sname].cells[key] = { value: '', formula: '', fillColor: null, locked: false };
    }
    return sheetData[sname].cells[key];
  };

  const makeRange = (sname: string, addr: string) => {
    const c = getCell(sname, addr);
    return {
      address: `${sname}!${addr}`,
      rowCount: 2,
      columnCount: 2,
      get values() {
        return [[c.value]];
      },
      set values(v: any[][]) {
        c.value = v[0][0];
        c.formula = v[0][0];
      },
      get formulas() {
        return [[c.formula]];
      },
      set formulas(v: any[][]) {
        c.formula = v[0][0];
        c.value = v[0][0];
      },
      format: {
        fill: {
          get color() {
            return c.fillColor;
          },
          set color(col: string | null) {
            c.fillColor = col;
          },
          clear() {
            c.fillColor = null;
          },
        },
        protection: {
          get locked() {
            return c.locked;
          },
        },
      },
      load: () => {},
      select: () => {
        selectedAddress = addr;
      },
      getCell: (r: number, col: number) => {
        const colLetter = String.fromCharCode(65 + col);
        return makeRange(sname, `${colLetter}${r + 1}`);
      },
    };
  };

  const makeWorksheet = (sname: string) => {
    const s = sheetData[sname];
    if (!s) {
      return { isNullObject: true, load: () => {} };
    }
    return {
      isNullObject: false,
      name: sname,
      visibility: s.visibility,
      protection: {
        protected: s.protected,
        load: () => {},
        unprotect: () => {
          unprotectCalls.push(sname);
        },
      },
      load: () => {},
      activate: () => {
        activeSheetName = sname;
      },
      getRange: (addr: string) => makeRange(sname, addr),
      getUsedRangeOrNullObject: () => ({
        isNullObject: false,
        address: `${sname}!A1:F20`,
        rowCount: 20,
        columnCount: 6,
        rowIndex: 0,
        columnIndex: 0,
        values: [[getCell(sname, 'A1').value]],
        formulas: [[getCell(sname, 'A1').formula]],
        load: () => {},
        getResizedRange: () => makeRange(sname, 'A1'),
      }),
    };
  };

  let calcMode = 'Automatic';
  const context = {
    workbook: {
      protection: {
        protected: Boolean(opts.workbookProtected),
        load: () => {},
      },
      application: {
        get calculationMode() {
          return calcMode;
        },
        set calculationMode(m: string) {
          calcMode = m;
          calcModeHistory.push(m);
        },
        load: () => {},
        calculate: () => {
          fullCalcCount += 1;
        },
      },
      names: {
        add: (name: string, ref: string) => {
          addedNames.push({ name, ref });
        },
      },
      worksheets: {
        items: Object.entries(sheetData).map(([name, s]) => ({ name, visibility: s.visibility })),
        load: () => {},
        getActiveWorksheet: () => makeWorksheet(activeSheetName),
        getItemOrNullObject: (name: string) => makeWorksheet(name),
      },
      getSelectedRange: () => makeRange(activeSheetName, selectedAddress),
    },
    sync: async () => {},
  };

  (globalThis as any).Office = {
    context: {
      host: 'Excel',
      document: { url: opts.fileUrl || 'https://cbre.sharepoint.com/CBRE_Protected_Valuation_Template.xlsx' },
    },
  };
  (globalThis as any).Excel = {
    CalculationMode: { automatic: 'Automatic', manual: 'Manual' },
    CalculationType: { full: 'Full' },
    run: async (fn: (ctx: any) => Promise<any>) => fn(context),
  };

  return {
    sheetData,
    unprotectCalls,
    addedNames,
    calcModeHistory,
    get fullCalcCount() {
      return fullCalcCount;
    },
    get activeSheetName() {
      return activeSheetName;
    },
    get selectedAddress() {
      return selectedAddress;
    },
  };
}

test.describe('Office.js excelAdapter.ts — Direct Host Execution Verification (Suites A, B, D, F, K)', () => {
  test('Suite K [EX-K01/K02/K03/K05/K06]: Hard-blocks locked cells & VeryHidden sheets, writes unlocked inputs only, 0 unprotect()', async () => {
    const host = createMockOfficeExcelHost({
      workbookProtected: true,
      sheets: {
        Valuation: {
          protected: true,
          cells: {
            C8: { value: 1250000, locked: false },
            D25: { value: 21000000, formula: '=D12', locked: true },
          },
        },
        _Admin_Fee_Calc: {
          protected: false,
          visibility: 'VeryHidden',
          cells: { B1: { value: 0.015, locked: false } },
        },
      },
    });

    const snap = await readExcelContext();
    expect(snap.data.activeSheetProtected).toBe(true);
    expect(snap.data.workbookStructureProtected).toBe(true);
    expect(snap.data.veryHiddenSheets).toContain('_Admin_Fee_Calc');

    const msg = await applyExcelAction({
      id: 'act-prot-1',
      app: 'excel',
      action_type: 'excel_update_cells',
      title: 'Mixed Unlocked + Locked Edit',
      summary: 'Tests CBRE Req #13',
      review_badge: 'Protection Guard',
      status: 'pending',
      payload: {
        edits: [
          { sheet: 'Valuation', addr: 'C8', newValue: '1350000', formula: null },
          { sheet: 'Valuation', addr: 'D25', newValue: '50000000', formula: null },
          { sheet: '_Admin_Fee_Calc', addr: 'B1', newValue: '0.05', formula: null },
        ],
      },
    });

    // Unlocked input C8 updated; locked D25 and VeryHidden B1 untouched; ZERO unprotect() calls!
    expect(host.sheetData.Valuation.cells.C8.value).toBe(1350000);
    expect(host.sheetData.Valuation.cells.D25.formula).toBe('=D12');
    expect(host.sheetData._Admin_Fee_Calc.cells.B1.value).toBe(0.015);
    expect(host.unprotectCalls).toEqual([]);
    expect(msg).toContain('Hard-blocked 2 locked cell(s)');

    // Verify Revert & Clear Highlights restore original value & fill
    await clearGeminiAgentHighlights();
    expect(host.sheetData.Valuation.cells.C8.fillColor).toBeNull();
    await revertExcelAction({
      id: 'act-prot-1',
      app: 'excel',
      action_type: 'excel_update_cells',
      title: '',
      summary: '',
      review_badge: '',
      status: 'applied',
      payload: {},
    });
    expect(host.sheetData.Valuation.cells.C8.value).toBe(1250000);
  });

  test('Suite B [EX-B01/B03]: Bulk chunked write across 135 assets defers calculation to Manual and restores Automatic + Full Recalc', async () => {
    const sheets: Record<string, { protected?: boolean; cells: Record<string, Partial<MockCell>> }> = {};
    const edits: Array<{ sheet: string; addr: string; newValue: string; formula: null }> = [];
    for (let i = 1; i <= 135; i++) {
      const sname = `Asset_${String(i).padStart(3, '0')}`;
      sheets[sname] = {
        protected: false,
        cells: {
          D14: { value: 0.03, locked: false },
          D22: { value: 100000, formula: '=D12*(1-D14-D18)', locked: true },
        },
      };
      edits.push({ sheet: sname, addr: 'D14', newValue: '3.5%', formula: null });
    }
    const host = createMockOfficeExcelHost({ sheets });

    await applyExcelAction({
      id: 'act-bulk-135',
      app: 'excel',
      action_type: 'excel_update_cells',
      title: '135-Asset Bulk Update',
      summary: 'Void 3.0% -> 3.5%',
      review_badge: 'Bulk Chunked',
      status: 'pending',
      payload: { edits },
    });

    expect(host.calcModeHistory).toEqual(['Manual', 'Automatic']);
    expect(host.fullCalcCount).toBe(1);
    expect(host.sheetData.Asset_001.cells.D14.value).toBeCloseTo(0.035, 5);
    expect(host.sheetData.Asset_135.cells.D14.value).toBeCloseTo(0.035, 5);
    expect(host.sheetData.Asset_135.cells.D22.formula).toBe('=D12*(1-D14-D18)');
  });

  test('Suite D & F & A [EX-D01/F02/J05]: Color-coded fill reading, Named-Range formula authoring, and [Workbook] citation jump', async () => {
    const host = createMockOfficeExcelHost({
      workbookProtected: false,
      sheets: {
        Programme: {
          cells: {
            A1: { value: '', fillColor: '#94A3B8', locked: false },
            B1: { value: '', fillColor: '#3B82F6', locked: false },
          },
        },
        Assumptions_Scenarios: {
          cells: {
            C19: { value: 0.0625, formula: '=INDEX(E19:G19,1,C6)', locked: false },
          },
        },
      },
    });

    // Suite D: Read pure fill colors from empty cells
    const grid = await readColorCodedGrid('Programme', 'A1:B2');
    const fills = grid.map((c) => c.fillColor).filter(Boolean);
    expect(fills).toContain('#94A3B8');
    expect(fills).toContain('#3B82F6');

    // Suite F: Explicit formula & Named Range authoring
    await applyExcelAction({
      id: 'act-vba-mod',
      app: 'excel',
      action_type: 'excel_write_formulas',
      title: 'Modernize VBA',
      summary: 'Named ranges + formulas',
      review_badge: 'Formula Authoring',
      status: 'pending',
      payload: {
        allowFormulaWrite: true,
        namedRanges: [{ name: 'Finance_Rate', ref: 'Assumptions_Scenarios!$B$3' }],
        edits: [
          {
            sheet: 'Assumptions_Scenarios',
            addr: 'C19',
            newValue: '=INDEX(E19:G19,1,GeminiAgent_Active_Scenario)',
            formula: '=INDEX(E19:G19,1,GeminiAgent_Active_Scenario)',
            allowFormulaWrite: true,
          },
        ],
      },
    });
    expect(host.addedNames).toEqual([{ name: 'Finance_Rate', ref: '=Assumptions_Scenarios!$B$3' }]);
    expect(host.sheetData.Assumptions_Scenarios.cells.C19.formula).toBe('=INDEX(E19:G19,1,GeminiAgent_Active_Scenario)');

    // Suite A/C: Jump to [Workbook]'Sheet'!Cell citation
    await jumpToExcelCitation("[CBRE_Source_Units_A.xlsx]'Assumptions_Scenarios'!C19");
    expect(host.activeSheetName).toBe('Assumptions_Scenarios');
    expect(host.selectedAddress).toBe('C19');
  });

  test('Production Readiness [D02/D06/RG-01/RG-02/D11]: Word untracked refusal, Word table Revert, PPT Slide 32 tables/notes & Revert', async () => {
    // 1. D02 / TC-WD-04: Refuse untracked Word body edits when WordApi 1.4 is absent
    const insertedTables: number[] = [];
    let nextTblId = 1;
    (globalThis as any).Office = {
      context: {
        host: 'Word',
        requirements: { isSetSupported: () => false },
      },
    };
    (globalThis as any).Word = {
      InsertLocation: { replace: 'Replace', end: 'End' },
      run: async (fn: (ctx: any) => Promise<any>) =>
        fn({
          document: {
            body: {
              text: 'Clause 1. Confidential Information.',
              load: () => {},
              paragraphs: {
                items: Array.from({ length: 120 }, (_, i) => ({
                  text: i === 79 ? 'Clause 34 — Liability Cap £12.5M' : `Heading ${i + 1}`,
                  style: 'Heading 2',
                })),
                load: () => {},
              },
              tables: {
                get items() {
                  return insertedTables.map((id) => ({
                    id,
                    delete: () => {
                      const idx = insertedTables.indexOf(id);
                      if (idx >= 0) insertedTables.splice(idx, 1);
                    },
                  }));
                },
                load: () => {},
              },
              insertTable: () => {
                insertedTables.push(nextTblId++);
              },
            },
            getSelection: () => ({ text: '', load: () => {} }),
          },
          sync: async () => {},
        }),
    };

    await expect(
      applyWordAction({
        id: 'wd-untracked-1',
        app: 'word',
        action_type: 'word_tracked_edit',
        title: 'Redline Clause 1',
        summary: 'Must fail closed without WordApi 1.4',
        review_badge: 'Tracked Changes',
        status: 'pending',
        payload: { edits: [{ deletedText: 'Clause 1.', insertedText: 'Clause 1 Amended.' }] },
      })
    ).rejects.toThrow(/Refusing untracked edit/);

    // RG-01 + TC-WD-01: read_doc_section searches Clause 34 and returns > 40 headings (120 headings)
    const docSec = await executeLiveOfficeTool('word', 'read_doc_section', { query: 'Clause 34' });
    expect(docSec.ok).toBe(true);
    expect(docSec.headings.length).toBe(120);
    expect(docSec.sections[0].paragraphs.join(' ')).toContain('Liability Cap £12.5M');

    // D06: Word table insert + Revert deletes the inserted table
    await applyWordAction({
      id: 'wd-tbl-1',
      app: 'word',
      action_type: 'word_insert_table',
      title: 'Insert Summary Table',
      summary: '2x2',
      review_badge: 'Table',
      status: 'pending',
      payload: { headers: ['Metric', 'Value'], rows: [['Cap Rate', '6.25%']] },
    });
    expect(insertedTables.length).toBe(1);
    await revertWordAction({
      id: 'wd-tbl-1',
      app: 'word',
      action_type: 'word_insert_table',
      title: '',
      summary: '',
      review_badge: '',
      status: 'applied',
      payload: {},
    });
    expect(insertedTables.length).toBe(0);

    // 2. RG-02 + D11 + D06: PowerPoint 40-slide deck -> selected Slide 32, read_slide 32 table + notes, and notes Revert
    let slide32Notes = 'Initial Speaker Notes on Slide 32';
    const mockSlides = Array.from({ length: 40 }, (_, i) => ({
      id: `sl-${i + 1}`,
      shapes: {
        items: [
          {
            id: `sh-txt-${i + 1}`,
            name: 'Title 1',
            type: 'Placeholder',
            textFrame: { textRange: { text: `Slide ${i + 1} Headline`, load: () => {} } },
          },
          ...(i === 31
            ? [
                {
                  id: 'sh-tbl-32',
                  name: 'CapTable',
                  type: 'Table',
                  getTable: () => ({
                    rowCount: 2,
                    columnCount: 2,
                    values: [
                      ['Scenario', 'IRR'],
                      ['Stress +25 bps', '13.96%'],
                    ],
                    load: () => {},
                  }),
                },
              ]
            : []),
        ],
        load: () => {},
      },
      notesSlide: {
        notesTextFrame: {
          textRange: {
            get text() {
              return i === 31 ? slide32Notes : '';
            },
            set text(v: string) {
              if (i === 31) slide32Notes = v;
            },
            load: () => {},
          },
        },
      },
    }));

    (globalThis as any).Office = {
      context: {
        host: 'PowerPoint',
        requirements: { isSetSupported: () => true },
      },
    };
    (globalThis as any).PowerPoint = {
      run: async (fn: (ctx: any) => Promise<any>) =>
        fn({
          presentation: {
            slides: { items: mockSlides, load: () => {} },
            getSelectedSlides: () => ({ items: [{ id: 'sl-32' }], load: () => {} }),
          },
          sync: async () => {},
        }),
    };

    const pptCtx = await readPowerPointContext();
    expect(pptCtx.selection).toBe('Slide 32');

    const sl32 = await executeLiveOfficeTool('powerpoint', 'read_slide', { slide_index: 32 });
    expect(sl32.ok).toBe(true);
    expect(sl32.slide.texts).toContain('Slide 32 Headline');
    expect(sl32.slide.tables[0].values[1][1]).toBe('13.96%');
    expect(sl32.slide.notes).toBe('Initial Speaker Notes on Slide 32');

    await applyPowerPointAction({
      id: 'ppt-notes-32',
      app: 'powerpoint',
      action_type: 'powerpoint_set_notes',
      title: 'Update Slide 32 Notes',
      summary: 'Notes',
      review_badge: 'Notes',
      status: 'pending',
      payload: { slideIndex: 32, notes: 'Updated IC Speaker Notes' },
    });
    expect(slide32Notes).toBe('Updated IC Speaker Notes');

    await revertPowerPointAction({
      id: 'ppt-notes-32',
      app: 'powerpoint',
      action_type: 'powerpoint_set_notes',
      title: '',
      summary: '',
      review_badge: '',
      status: 'applied',
      payload: {},
    });
    expect(slide32Notes).toBe('Initial Speaker Notes on Slide 32');
  });
});
