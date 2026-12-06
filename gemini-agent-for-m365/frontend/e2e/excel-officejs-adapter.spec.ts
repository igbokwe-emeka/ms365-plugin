import { expect, test } from '@playwright/test';
import {
  applyExcelAction,
  clearGeminiAgentHighlights,
  jumpToExcelCitation,
  readColorCodedGrid,
  readExcelContext,
  revertExcelAction,
} from '../src/office/excelAdapter';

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
        load: () => {},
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
});
