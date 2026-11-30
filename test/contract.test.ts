import { describe, expect, it, vi } from 'vitest';
import {
  createMemoryWorkbookAdapter,
  createOfficeExcelAdapter,
  defineWorkbookContract,
  parseAddress,
  validateSnapshot,
  validateWorkbook,
  WorkbookContractSchemaError,
  type ExcelLike,
  type WorkbookSnapshot,
} from '../src/index.js';

const snap = (): WorkbookSnapshot => ({
  worksheets: [
    { id: 's1', name: 'Inputs', position: 0, visibility: 'Visible', protected: true, usedRange: 'A1:F20' },
    { id: 's2', name: 'Data', position: 1, visibility: 'Visible', protected: false, usedRange: 'A1:D500' },
    { id: 's3', name: 'Lookup', position: 2, visibility: 'Hidden', protected: false, usedRange: '' },
  ],
  tables: [{ id: 't1', name: 'Orders', worksheet: 'Data', columns: ['OrderId', 'Date', 'Customer', 'Amount'], rowCount: 499, showHeaders: true }],
  names: [
    { name: 'TaxRate', scope: 'Workbook', type: 'Range', formula: '=Inputs!$B$2' },
    { name: 'Regions', scope: 'Lookup', type: 'Range', formula: '=Lookup!$A$1:$A$12' },
  ],
  protection: { workbookProtected: true },
  externalLinkCount: 0,
});

const contract = defineWorkbookContract({
  worksheets: [
    { id: 's1', name: 'Inputs', protected: true, position: 0, rows: { max: 50 } },
    { id: 's2', name: 'Data', visibility: 'Visible' },
    { name: 'Lookup', visibility: ['Hidden', 'VeryHidden'] },
  ],
  tables: [{ id: 't1', name: 'Orders', worksheet: 'Data', columns: ['OrderId', 'Date', 'Amount'], columnPolicy: 'ordered', rows: { min: 1 } }],
  namedRanges: [
    { name: 'TaxRate', refersTo: '=Inputs!$B$2', rows: 1, columns: 1 },
    { name: 'Regions', scope: 'Lookup', rows: 12 },
  ],
  cells: [
    { worksheet: 'Inputs', address: 'B3', formula: true, formulaPattern: /^=SUM\(/i },
    { worksheet: 'Inputs', address: 'B2', formula: false, dataValidation: 'Decimal' },
  ],
  workbookProtected: true,
});
const cells = () => [
  { worksheet: 'Inputs', address: 'B3', hasFormula: true, formula: '=SUM(Data!D:D)' },
  { worksheet: 'Inputs', address: 'B2', hasFormula: false, dataValidation: { type: 'Decimal' } },
];
const codes = (s: WorkbookSnapshot, c = contract, cm = cells()) => validateSnapshot(s, c, cm).diagnostics.map((d) => d.code);

describe('parseAddress', () => {
  it('parses absolute, relative and sheet-qualified addresses', () => {
    expect(parseAddress('A1')).toEqual({ rows: 1, columns: 1 });
    expect(parseAddress('=Lookup!$A$1:$C$12')).toEqual({ rows: 12, columns: 3, sheet: 'Lookup' });
    expect(parseAddress("'My ''Sheet'''!AA10:AB11")).toEqual({ rows: 2, columns: 2, sheet: "My 'Sheet'" });
    expect(parseAddress('not a range')).toBeUndefined();
  });
});

describe('defineWorkbookContract', () => {
  it('rejects duplicates and bad addresses', () => {
    expect(() => defineWorkbookContract({ worksheets: [{ name: 'A' }, { name: 'a' }] })).toThrow(/duplicate worksheet/);
    expect(() => defineWorkbookContract({ tables: [{ name: 'T' }, { name: 'T' }] })).toThrow(WorkbookContractSchemaError);
    expect(() => defineWorkbookContract({ cells: [{ worksheet: 'A', address: 'Z' }] })).toThrow(/address/);
    expect(defineWorkbookContract({ namedRanges: [{ name: 'X' }, { name: 'X', scope: 'Sheet1' }] })).toBeTruthy();
  });
});

describe('validateSnapshot', () => {
  it('passes a matching workbook', () => {
    expect(validateSnapshot(snap(), contract, cells())).toEqual({ ok: true, diagnostics: [] });
  });
  it('detects missing, renamed, hidden and moved worksheets', () => {
    const s = snap();
    s.worksheets[0]!.name = 'Settings';
    s.worksheets[0]!.position = 2;
    s.worksheets[1]!.visibility = 'Hidden';
    s.worksheets.splice(2, 1);
    expect(codes(s)).toEqual(['renamed-worksheet', 'worksheet-position', 'worksheet-visibility', 'missing-worksheet']);
    const d = validateSnapshot(s, contract, cells()).diagnostics.find((x) => x.code === 'worksheet-position');
    expect(d?.severity).toBe('warning');
  });
  it('checks protection, used-range dimensions and unexpected sheets', () => {
    const s = snap();
    s.worksheets[0]!.protected = false;
    s.worksheets[0]!.usedRange = 'A1:F80';
    s.worksheets.push({ id: 's9', name: 'Scratch', position: 3, visibility: 'Visible' });
    expect(codes(s, defineWorkbookContract({ ...contract, unexpectedWorksheets: 'error' }))).toEqual(['worksheet-protection', 'worksheet-dimensions', 'unexpected-worksheet']);
  });
  it('detects table problems: missing, renamed, moved, missing/reordered/extra columns, rows', () => {
    const s = snap();
    s.tables[0]!.columns = ['Date', 'OrderId', 'Amount', 'Notes'];
    expect(codes(s)).toEqual(['column-order']);
    expect(codes(s, defineWorkbookContract({ tables: [{ name: 'Orders', columns: ['OrderId', 'Date', 'Amount'], columnPolicy: 'exact' }] }), [])).toEqual(['column-order', 'unexpected-column']);
    expect(codes(s, defineWorkbookContract({ tables: [{ name: 'Orders', columns: ['Customer'] }] }), [])).toEqual(['missing-column']);
    s.tables[0]!.name = 'Orders2';
    s.tables[0]!.worksheet = 'Inputs';
    s.tables[0]!.rowCount = 0;
    s.tables[0]!.columns = ['OrderId', 'Date', 'Amount'];
    expect(codes(s)).toEqual(['renamed-table', 'table-worksheet', 'table-rows']);
    expect(codes(s, defineWorkbookContract({ tables: [{ name: 'Missing' }, { name: 'Opt', required: false }] }), [])).toEqual(['missing-table']);
    s.tables.push({ ...s.tables[0]!, id: 't2' }, { ...s.tables[0]!, id: 't3' });
    expect(codes(s, defineWorkbookContract({ tables: [{ name: 'Orders2', headersVisible: false }] }), [])).toEqual(['duplicate-table', 'table-headers']);
  });
  it('checks named ranges by scope, target and dimensions', () => {
    const s = snap();
    s.names[0]!.formula = '=Inputs!$C$2';
    s.names[1]!.formula = '=Lookup!$A$1:$A$10';
    expect(codes(s)).toEqual(['named-range-target', 'named-range-dimensions']);
    s.names[1]!.scope = 'Workbook';
    expect(codes(s)).toContain('missing-named-range');
    expect(codes(snap(), defineWorkbookContract({ namedRanges: [{ name: 'taxrate', refersTo: /Inputs!\$B\$\d+/ }] }), [])).toEqual([]);
  });
  it('checks formula presence/pattern and data validation without evaluating formulas', () => {
    const c = cells();
    c[0]!.formula = '=AVERAGE(Data!D:D)';
    c[1]!.hasFormula = true;
    c[1]!.dataValidation = { type: 'None' };
    expect(codes(snap(), contract, c)).toEqual(['formula-mismatch', 'formula-unexpected', 'data-validation']);
    c[0]!.hasFormula = false;
    expect(codes(snap(), contract, c)).toContain('formula-missing');
    expect(codes(snap(), contract, [])).toEqual(['unsupported-capability', 'unsupported-capability']);
  });
  it('reports unsupported capabilities instead of false failures', () => {
    const s = snap();
    s.unsupported = ['worksheetProtection', 'usedRange', 'dataValidation', 'workbookProtection'];
    s.worksheets[0]!.protected = false;
    const r = validateSnapshot(s, contract, cells());
    expect(r.ok).toBe(true);
    expect(r.diagnostics.map((d) => `${d.code}:${d.severity}`)).toEqual(Array(4).fill('unsupported-capability:warning'));
  });
  it('reports workbook protection and external links', () => {
    const s = snap();
    s.protection = { workbookProtected: false };
    s.externalLinkCount = 2;
    const r = validateSnapshot(s, contract, cells());
    expect(r.diagnostics.map((d) => `${d.code}:${d.severity}`)).toEqual(['workbook-protection:error', 'external-links:info']);
    expect(codes(s, defineWorkbookContract({ externalLinks: 'error' }), [])).toEqual(['external-links']);
    expect(codes(s, defineWorkbookContract({ externalLinks: 'ignore' }), [])).toEqual([]);
  });
});

describe('validateWorkbook', () => {
  it('validates through an adapter without writes', async () => {
    expect((await validateWorkbook(createMemoryWorkbookAdapter(snap(), cells()), contract)).ok).toBe(true);
  });
  it('turns host errors into diagnostics while keeping partial results', async () => {
    expect(await validateWorkbook({ snapshot: async () => { throw new Error('GeneralException'); } }, contract)).toMatchObject({ ok: false, diagnostics: [{ code: 'host-error' }] });
    const s = snap();
    s.worksheets.pop();
    const r = await validateWorkbook({ snapshot: async () => s, cells: async () => { throw new Error('InvalidArgument'); } }, contract);
    expect(r.diagnostics.map((d) => d.code)).toEqual(['host-error', 'missing-worksheet', 'unsupported-capability', 'unsupported-capability']);
    const noCells = await validateWorkbook({ snapshot: async () => snap() }, contract);
    expect(noCells.diagnostics.map((d) => d.code)).toEqual(['unsupported-capability']);
  });
});

describe('createOfficeExcelAdapter', () => {
  const office = (maxMinor: number) => ({ context: { requirements: { isSetSupported: (_n: string, v = '1.1') => Number(v.split('.')[1]) <= maxMinor } } });
  const coll = <T,>(items: T[]) => ({ items, load: vi.fn() });
  function fake(withRanges = true) {
    const range = (f: unknown) => ({ load: vi.fn(), formulas: [[f]], address: 'X', dataValidation: { load: vi.fn(), type: 'List' } });
    const sheets = [
      { id: 's1', name: 'Inputs', position: 0, visibility: 'Visible', load: vi.fn(), protection: { load: vi.fn(), protected: true }, names: coll([{ name: 'Local', type: 'Range', formula: '=Inputs!$A$1', visible: true }]), getUsedRangeOrNullObject: () => ({ load: vi.fn(), isNullObject: false, address: 'Inputs!A1:C3' }), getRange: (a: string) => range(a === 'B3' ? '=SUM(A:A)' : 5) },
      { id: 's2', name: 'Empty', position: 1, visibility: 'Hidden', load: vi.fn(), protection: { load: vi.fn(), protected: false }, names: coll([]), getUsedRangeOrNullObject: () => ({ load: vi.fn(), isNullObject: true, address: '' }), getRange: () => range('') },
    ];
    const wb = {
      worksheets: { ...coll(sheets), getItem: (n: string) => sheets.find((s) => s.name === n)! },
      tables: coll([{ id: 't1', name: 'T', showHeaders: true, columns: coll([{ name: 'A' }, { name: 'B' }]), rows: { load: vi.fn(), count: 3 }, worksheet: { load: vi.fn(), name: 'Inputs' } }]),
      names: coll([{ name: 'TaxRate', type: 'Range', formula: '=Inputs!$B$2', visible: true }]),
      protection: { load: vi.fn(), protected: true },
      linkedWorkbooks: coll([{}]),
    };
    const sync = vi.fn(async () => {});
    const run = vi.fn(async (b: (c: unknown) => Promise<unknown>) => b({ workbook: wb, sync }));
    return { excel: { run } as unknown as ExcelLike, sync, wb, withRanges };
  }

  it('reads metadata in two syncs on a modern host', async () => {
    const f = fake();
    const s = await createOfficeExcelAdapter({ excel: f.excel, office: office(17) }).snapshot();
    expect(f.sync).toHaveBeenCalledTimes(2);
    expect(s).toEqual({
      worksheets: [
        { id: 's1', name: 'Inputs', position: 0, visibility: 'Visible', protected: true, usedRange: 'A1:C3' },
        { id: 's2', name: 'Empty', position: 1, visibility: 'Hidden', protected: false, usedRange: '' },
      ],
      names: [
        { name: 'TaxRate', scope: 'Workbook', type: 'Range', formula: '=Inputs!$B$2', visible: true },
        { name: 'Local', scope: 'Inputs', type: 'Range', formula: '=Inputs!$A$1', visible: true },
      ],
      tables: [{ id: 't1', name: 'T', worksheet: 'Inputs', columns: ['A', 'B'], rowCount: 3, showHeaders: true }],
      unsupported: [],
      protection: { workbookProtected: true },
      externalLinkCount: 1,
    });
  });
  it('lists unsupported capabilities on old hosts', async () => {
    const s = await createOfficeExcelAdapter({ excel: fake().excel, office: office(1) }).snapshot();
    expect(s.unsupported).toEqual(['worksheetProtection', 'usedRange', 'sheetScopedNames', 'workbookProtection', 'dataValidation']);
    expect(s.worksheets[0]).not.toHaveProperty('usedRange');
    expect(s).not.toHaveProperty('externalLinkCount');
  });
  it('reads formula and data-validation metadata for requested cells only', async () => {
    const f = fake();
    const c = await createOfficeExcelAdapter({ excel: f.excel, office: office(8) }).cells!([{ worksheet: 'Inputs', address: 'B3' }, { worksheet: 'Inputs', address: 'B2' }]);
    expect(c).toEqual([
      { worksheet: 'Inputs', address: 'B3', hasFormula: true, formula: '=SUM(A:A)', dataValidation: { type: 'List' } },
      { worksheet: 'Inputs', address: 'B2', hasFormula: false, dataValidation: { type: 'List' } },
    ]);
    expect(f.sync).toHaveBeenCalledTimes(1);
  });
  it('fails clearly without the Excel API', () => {
    expect(() => createOfficeExcelAdapter({ excel: null }).snapshot()).toThrow(/not loaded/);
  });
});
