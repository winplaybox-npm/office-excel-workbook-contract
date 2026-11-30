import type { CellMeta, NamedItemInfo, TableInfo, WorkbookAdapter, WorkbookSnapshot, WorksheetInfo } from './types.js';

/* Minimal structural views of the Office.js Excel API. Office.js is never bundled or imported. */
type Loadable = { load(props?: string): unknown };
interface Collection<T> extends Loadable {
  items: T[];
}
export interface ExcelWorksheetLike extends Loadable {
  id: string;
  name: string;
  position: number;
  visibility: string;
  protection?: Loadable & { protected: boolean };
  names?: Collection<ExcelNamedItemLike>;
  getUsedRangeOrNullObject?(valuesOnly?: boolean): Loadable & { isNullObject: boolean; address: string };
  getRange(address: string): Loadable & { formulas: unknown[][]; address: string; dataValidation?: Loadable & { type: string } };
}
export interface ExcelNamedItemLike {
  name: string;
  type: string;
  formula: string;
  visible: boolean;
}
export interface ExcelTableLike {
  id: string;
  name: string;
  showHeaders: boolean;
  columns: Collection<{ name: string }>;
  rows: Loadable & { count: number };
  worksheet: Loadable & { name: string };
}
export interface ExcelContextLike {
  workbook: {
    worksheets: Collection<ExcelWorksheetLike> & { getItem(name: string): ExcelWorksheetLike };
    tables: Collection<ExcelTableLike>;
    names: Collection<ExcelNamedItemLike>;
    protection?: Loadable & { protected: boolean };
    linkedWorkbooks?: Collection<unknown>;
  };
  sync(): Promise<void>;
}
export interface ExcelLike {
  run<T>(batch: (context: ExcelContextLike) => Promise<T>): Promise<T>;
}
export interface OfficeRequirementsLike {
  context?: { requirements?: { isSetSupported(name: string, version?: string): boolean } };
}

export interface OfficeExcelAdapterOptions {
  excel?: ExcelLike | null;
  office?: OfficeRequirementsLike | null;
}

/**
 * Office.js adapter. Reads metadata only (no cell values) in two batched syncs.
 * Capabilities missing on the host are listed in `snapshot.unsupported` instead of throwing.
 */
export function createOfficeExcelAdapter(options: OfficeExcelAdapterOptions = {}): WorkbookAdapter {
  const g = globalThis as { Excel?: ExcelLike; Office?: OfficeRequirementsLike };
  const excel = (): ExcelLike => {
    const e = (options.excel === undefined ? g.Excel : options.excel) ?? null;
    if (!e) throw new Error('Excel JavaScript API is not loaded (not running in Excel?)');
    return e;
  };
  const supports = (v: string) => {
    const o = (options.office === undefined ? g.Office : options.office) ?? null;
    return o?.context?.requirements?.isSetSupported('ExcelApi', v) === true;
  };

  return {
    snapshot() {
      return excel().run(async (ctx) => {
        const wb = ctx.workbook;
        const unsupported: string[] = [];
        const sheetProtection = supports('1.2');
        const v14 = supports('1.4');
        const wbProtection = supports('1.7') && !!wb.protection;
        const links = !!wb.linkedWorkbooks && supports('1.17');
        if (!sheetProtection) unsupported.push('worksheetProtection');
        if (!v14) unsupported.push('usedRange', 'sheetScopedNames');
        if (!wbProtection) unsupported.push('workbookProtection');
        if (!supports('1.8')) unsupported.push('dataValidation');

        wb.worksheets.load(`items/id,items/name,items/position,items/visibility${sheetProtection ? ',items/protection/protected' : ''}`);
        wb.tables.load('items/id,items/name,items/showHeaders');
        wb.names.load('items/name,items/type,items/formula,items/visible');
        if (wbProtection) wb.protection!.load('protected');
        if (links) wb.linkedWorkbooks!.load('items');
        await ctx.sync();

        const used = v14 ? wb.worksheets.items.map((ws) => { const r = ws.getUsedRangeOrNullObject!(true); r.load('address'); ws.names!.load('items/name,items/type,items/formula,items/visible'); return r; }) : [];
        for (const t of wb.tables.items) {
          t.columns.load('items/name');
          t.rows.load('count');
          t.worksheet.load('name');
        }
        await ctx.sync();

        const worksheets: WorksheetInfo[] = wb.worksheets.items.map((ws, i) => {
          const r = used[i];
          return {
            id: ws.id,
            name: ws.name,
            position: ws.position,
            visibility: ws.visibility,
            ...(sheetProtection && ws.protection ? { protected: ws.protection.protected } : {}),
            ...(r ? { usedRange: r.isNullObject ? '' : r.address.replace(/^.*!/, '') } : {}),
          };
        });
        const names: NamedItemInfo[] = wb.names.items.map((n) => ({ name: n.name, scope: 'Workbook', type: n.type, formula: n.formula, visible: n.visible }));
        if (v14) for (const ws of wb.worksheets.items) for (const n of ws.names!.items) names.push({ name: n.name, scope: ws.name, type: n.type, formula: n.formula, visible: n.visible });
        const tables: TableInfo[] = wb.tables.items.map((t) => ({ id: t.id, name: t.name, worksheet: t.worksheet.name, columns: t.columns.items.map((c) => c.name), rowCount: t.rows.count, showHeaders: t.showHeaders }));
        const snap: WorkbookSnapshot = { worksheets, names, tables, unsupported };
        if (wbProtection) snap.protection = { workbookProtected: wb.protection!.protected };
        if (links) snap.externalLinkCount = wb.linkedWorkbooks!.items.length;
        return snap;
      });
    },
    cells(requests) {
      const dv = supports('1.8');
      return excel().run(async (ctx) => {
        const ranges = requests.map((r) => {
          const range = ctx.workbook.worksheets.getItem(r.worksheet).getRange(r.address);
          range.load('formulas');
          if (dv && range.dataValidation) range.dataValidation.load('type');
          return range;
        });
        await ctx.sync();
        return ranges.map((range, i): CellMeta & { worksheet: string } => {
          const f = range.formulas?.[0]?.[0];
          const formula = typeof f === 'string' ? f : undefined;
          return {
            worksheet: requests[i]!.worksheet,
            address: requests[i]!.address,
            hasFormula: !!formula && formula.startsWith('='),
            ...(formula?.startsWith('=') ? { formula } : {}),
            ...(dv && range.dataValidation ? { dataValidation: { type: range.dataValidation.type } } : {}),
          };
        });
      });
    },
  };
}

/** Fixture adapter for tests. */
export function createMemoryWorkbookAdapter(snapshot: WorkbookSnapshot, cells: Array<CellMeta & { worksheet: string }> = []): WorkbookAdapter {
  return {
    snapshot: async () => structuredClone(snapshot),
    cells: async (reqs) => cells.filter((c) => reqs.some((r) => r.worksheet === c.worksheet && r.address.toLowerCase() === c.address.toLowerCase())),
  };
}
