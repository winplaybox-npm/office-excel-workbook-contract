import type {
  CellMeta,
  CellRule,
  Diagnostic,
  NamedItemInfo,
  Range,
  Severity,
  TableInfo,
  ValidationResult,
  WorkbookAdapter,
  WorkbookContract,
  WorkbookSchema,
  WorkbookSnapshot,
  WorksheetInfo,
} from './types.js';

export class WorkbookContractSchemaError extends Error {
  override name = 'WorkbookContractSchemaError';
}

const lc = (s: string) => s.toLowerCase();

/** Checks the schema (unique sheets/tables/names) and returns a frozen contract. */
export function defineWorkbookContract(schema: WorkbookSchema): WorkbookContract {
  const uniq = (what: string, keys: string[]) => {
    const seen = new Set<string>();
    for (const k of keys) {
      if (!k) throw new WorkbookContractSchemaError(`${what} needs a non-empty name`);
      if (seen.has(lc(k))) throw new WorkbookContractSchemaError(`duplicate ${what} "${k}"`);
      seen.add(lc(k));
    }
  };
  uniq('worksheet', (schema.worksheets ?? []).map((w) => w.name));
  uniq('table', (schema.tables ?? []).map((t) => t.name));
  uniq('named range', (schema.namedRanges ?? []).map((n) => `${n.scope ?? 'Workbook'}!${n.name}`));
  for (const c of schema.cells ?? []) if (!parseAddress(c.address)) throw new WorkbookContractSchemaError(`invalid cell address "${c.address}"`);
  return Object.freeze({ ...schema, __contract: true as const });
}

function colNum(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

/** Parses "A1", "$A$1:$C$10" or "Sheet1!A1:C10" into 1-based bounds. */
export function parseAddress(address: string): { rows: number; columns: number; sheet?: string } | undefined {
  let a = address.trim().replace(/^=/, '');
  let sheet: string | undefined;
  const bang = a.lastIndexOf('!');
  if (bang >= 0) {
    sheet = a.slice(0, bang).replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
    a = a.slice(bang + 1);
  }
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(a);
  if (!m) return undefined;
  const c1 = colNum(m[1] as string);
  const r1 = Number(m[2]);
  const c2 = m[3] ? colNum(m[3]) : c1;
  const r2 = m[4] ? Number(m[4]) : r1;
  return { rows: Math.abs(r2 - r1) + 1, columns: Math.abs(c2 - c1) + 1, ...(sheet !== undefined ? { sheet } : {}) };
}

const inRange = (r: Range, n: number) => (r.min === undefined || n >= r.min) && (r.max === undefined || n <= r.max);
const asList = <T,>(v: T | T[]) => (Array.isArray(v) ? v : [v]);

function findById<T extends { id: string; name: string }>(items: T[], rule: { id?: string; name: string }) {
  const byId = rule.id ? items.find((i) => i.id === rule.id) : undefined;
  if (byId) return { item: byId, renamed: lc(byId.name) !== lc(rule.name) };
  const byName = items.filter((i) => lc(i.name) === lc(rule.name));
  return { item: byName[0], renamed: false, count: byName.length };
}

/** Pure, deterministic validation of a metadata snapshot (and optional cell metadata). */
export function validateSnapshot(snapshot: WorkbookSnapshot, schema: WorkbookSchema | WorkbookContract, cells: Array<CellMeta & { worksheet: string }> = []): ValidationResult {
  const d: Diagnostic[] = [];
  const unsupported = new Set(snapshot.unsupported ?? []);
  const needCap = (cap: string, where: Partial<Diagnostic>): boolean => {
    if (!unsupported.has(cap)) return true;
    d.push({ ...where, code: 'unsupported-capability', severity: 'warning', message: `host cannot report "${cap}"; rule not checked` });
    return false;
  };

  // Worksheets
  const matchedSheets = new Set<WorksheetInfo>();
  for (const rule of schema.worksheets ?? []) {
    const { item: ws, renamed } = findById(snapshot.worksheets, rule);
    const at = { worksheet: rule.name };
    if (!ws) {
      if (rule.required !== false) d.push({ ...at, code: 'missing-worksheet', severity: 'error', message: `worksheet "${rule.name}" is missing` });
      continue;
    }
    matchedSheets.add(ws);
    if (renamed) d.push({ ...at, code: 'renamed-worksheet', severity: 'error', expected: rule.name, actual: ws.name, message: `worksheet ${rule.id} was renamed from "${rule.name}" to "${ws.name}"` });
    if (rule.visibility !== undefined && !asList(rule.visibility).includes(ws.visibility as never))
      d.push({ ...at, code: 'worksheet-visibility', severity: 'error', expected: rule.visibility, actual: ws.visibility, message: `worksheet "${ws.name}" is ${ws.visibility}, expected ${asList(rule.visibility).join(' or ')}` });
    if (rule.protected !== undefined && needCap('worksheetProtection', at) && ws.protected !== rule.protected)
      d.push({ ...at, code: 'worksheet-protection', severity: 'error', expected: rule.protected, actual: ws.protected, message: `worksheet "${ws.name}" protection is ${ws.protected ?? 'unknown'}, expected ${rule.protected}` });
    if (rule.position !== undefined && ws.position !== rule.position)
      d.push({ ...at, code: 'worksheet-position', severity: schema.positionSeverity ?? 'warning', expected: rule.position, actual: ws.position, message: `worksheet "${ws.name}" is at position ${ws.position}, expected ${rule.position}` });
    if ((rule.rows || rule.columns) && needCap('usedRange', at)) {
      const dim = ws.usedRange ? parseAddress(ws.usedRange) : { rows: 0, columns: 0 };
      if (dim && ((rule.rows && !inRange(rule.rows, dim.rows)) || (rule.columns && !inRange(rule.columns, dim.columns))))
        d.push({ ...at, code: 'worksheet-dimensions', severity: 'error', expected: { rows: rule.rows, columns: rule.columns }, actual: { rows: dim.rows, columns: dim.columns }, message: `worksheet "${ws.name}" used range is ${dim.rows}x${dim.columns}` });
    }
  }
  const unexpected = schema.unexpectedWorksheets ?? 'ignore';
  if (unexpected !== 'ignore' && schema.worksheets)
    for (const ws of snapshot.worksheets)
      if (!matchedSheets.has(ws)) d.push({ code: 'unexpected-worksheet', severity: unexpected, worksheet: ws.name, message: `worksheet "${ws.name}" is not in the contract` });

  // Tables
  for (const rule of schema.tables ?? []) {
    const found = findById<TableInfo>(snapshot.tables, rule);
    const t = found.item;
    const at = { table: rule.name };
    if (!t) {
      if (rule.required !== false) d.push({ ...at, code: 'missing-table', severity: 'error', message: `table "${rule.name}" is missing` });
      continue;
    }
    if (found.renamed) d.push({ ...at, code: 'renamed-table', severity: 'error', expected: rule.name, actual: t.name, message: `table ${rule.id} was renamed from "${rule.name}" to "${t.name}"` });
    if ((found.count ?? 1) > 1) d.push({ ...at, code: 'duplicate-table', severity: 'error', actual: found.count, message: `${found.count} tables are named "${rule.name}"` });
    if (rule.worksheet !== undefined && lc(t.worksheet) !== lc(rule.worksheet))
      d.push({ ...at, worksheet: t.worksheet, code: 'table-worksheet', severity: 'error', expected: rule.worksheet, actual: t.worksheet, message: `table "${t.name}" is on "${t.worksheet}", expected "${rule.worksheet}"` });
    if (rule.columns) {
      const actual = t.columns;
      const missing = rule.columns.filter((c) => !actual.includes(c));
      for (const c of missing) d.push({ ...at, code: 'missing-column', severity: 'error', expected: c, message: `table "${t.name}" has no column "${c}"` });
      const policy = rule.columnPolicy ?? 'subset';
      if (policy !== 'subset' && missing.length === 0) {
        const present = actual.filter((c) => rule.columns!.includes(c));
        if (present.join('\u0000') !== rule.columns.join('\u0000'))
          d.push({ ...at, code: 'column-order', severity: 'error', expected: rule.columns, actual: present, message: `table "${t.name}" columns are out of order` });
      }
      if (policy === 'exact')
        for (const c of actual) if (!rule.columns.includes(c)) d.push({ ...at, code: 'unexpected-column', severity: 'error', actual: c, message: `table "${t.name}" has unexpected column "${c}"` });
    }
    if (rule.rows && t.rowCount !== undefined && !inRange(rule.rows, t.rowCount))
      d.push({ ...at, code: 'table-rows', severity: 'error', expected: rule.rows, actual: t.rowCount, message: `table "${t.name}" has ${t.rowCount} data rows` });
    if (rule.headersVisible !== undefined && t.showHeaders !== undefined && t.showHeaders !== rule.headersVisible)
      d.push({ ...at, code: 'table-headers', severity: 'error', expected: rule.headersVisible, actual: t.showHeaders, message: `table "${t.name}" header row visibility is ${t.showHeaders}` });
  }

  // Named ranges
  for (const rule of schema.namedRanges ?? []) {
    const scope = rule.scope ?? 'Workbook';
    const n: NamedItemInfo | undefined = snapshot.names.find((x) => lc(x.name) === lc(rule.name) && lc(x.scope) === lc(scope));
    const at = { namedRange: rule.name };
    if (!n) {
      if (rule.required !== false) d.push({ ...at, code: 'missing-named-range', severity: 'error', message: `named range "${rule.name}" (${scope}) is missing` });
      continue;
    }
    if (rule.refersTo !== undefined) {
      const ok = typeof rule.refersTo === 'string' ? lc(n.formula.replace(/^=/, '')) === lc(rule.refersTo.replace(/^=/, '')) : rule.refersTo.test(n.formula);
      if (!ok) d.push({ ...at, code: 'named-range-target', severity: 'error', expected: String(rule.refersTo), actual: n.formula, message: `named range "${rule.name}" refers to ${n.formula}` });
    }
    if (rule.rows !== undefined || rule.columns !== undefined) {
      const dim = parseAddress(n.formula);
      if (!dim || (rule.rows !== undefined && dim.rows !== rule.rows) || (rule.columns !== undefined && dim.columns !== rule.columns))
        d.push({ ...at, code: 'named-range-dimensions', severity: 'error', expected: { rows: rule.rows, columns: rule.columns }, actual: dim ? { rows: dim.rows, columns: dim.columns } : n.formula, message: `named range "${rule.name}" has unexpected dimensions` });
    }
  }

  // Cells (formula / data validation metadata)
  for (const rule of schema.cells ?? []) {
    const at = { worksheet: rule.worksheet, address: rule.address };
    const meta = cells.find((c) => lc(c.worksheet) === lc(rule.worksheet) && lc(c.address) === lc(rule.address));
    if (!meta) {
      d.push({ ...at, code: 'unsupported-capability', severity: 'warning', message: `no metadata for ${rule.worksheet}!${rule.address}; rule not checked` });
      continue;
    }
    if (rule.formula === true && !meta.hasFormula) d.push({ ...at, code: 'formula-missing', severity: 'error', message: `${rule.worksheet}!${rule.address} should contain a formula` });
    if (rule.formula === false && meta.hasFormula) d.push({ ...at, code: 'formula-unexpected', severity: 'error', message: `${rule.worksheet}!${rule.address} should be a constant, found a formula` });
    if (rule.formulaPattern !== undefined && meta.hasFormula) {
      const f = meta.formula ?? '';
      const ok = typeof rule.formulaPattern === 'string' ? lc(f) === lc(rule.formulaPattern) : rule.formulaPattern.test(f);
      if (!ok) d.push({ ...at, code: 'formula-mismatch', severity: 'error', expected: String(rule.formulaPattern), actual: f, message: `${rule.worksheet}!${rule.address} formula changed` });
    }
    if (rule.dataValidation !== undefined && needCap('dataValidation', at)) {
      const actual = meta.dataValidation && meta.dataValidation.type !== 'None' ? meta.dataValidation.type : null;
      if ((actual ?? null) !== rule.dataValidation)
        d.push({ ...at, code: 'data-validation', severity: 'error', expected: rule.dataValidation, actual, message: `${rule.worksheet}!${rule.address} data validation is ${actual ?? 'none'}, expected ${rule.dataValidation ?? 'none'}` });
    }
  }

  if (schema.workbookProtected !== undefined && needCap('workbookProtection', {}) && snapshot.protection?.workbookProtected !== schema.workbookProtected)
    d.push({ code: 'workbook-protection', severity: 'error', expected: schema.workbookProtected, actual: snapshot.protection?.workbookProtected, message: `workbook structure protection is ${snapshot.protection?.workbookProtected ?? 'unknown'}, expected ${schema.workbookProtected}` });

  const ext = schema.externalLinks ?? 'info';
  if (ext !== 'ignore' && (snapshot.externalLinkCount ?? 0) > 0)
    d.push({ code: 'external-links', severity: ext as Severity, actual: snapshot.externalLinkCount, message: `workbook has ${snapshot.externalLinkCount} external workbook link(s)` });

  return { ok: !d.some((x) => x.severity === 'error'), diagnostics: d };
}

/** Read-only validation through an adapter. Host errors are reported, not thrown, and never hide partial results. */
export async function validateWorkbook(adapter: WorkbookAdapter, schema: WorkbookSchema | WorkbookContract): Promise<ValidationResult> {
  let snapshot: WorkbookSnapshot;
  try {
    snapshot = await adapter.snapshot();
  } catch (e) {
    return { ok: false, diagnostics: [{ code: 'host-error', severity: 'error', message: `could not read workbook metadata: ${(e as Error).message}` }] };
  }
  const extra: Diagnostic[] = [];
  let cells: Array<CellMeta & { worksheet: string }> = [];
  const requests = (schema.cells ?? []).map((c) => ({ worksheet: c.worksheet, address: c.address }));
  if (requests.length) {
    if (!adapter.cells) extra.push({ code: 'unsupported-capability', severity: 'warning', message: 'adapter cannot read cell metadata; cell rules not checked' });
    else
      try {
        cells = await adapter.cells(requests);
      } catch (e) {
        extra.push({ code: 'host-error', severity: 'error', message: `could not read cell metadata: ${(e as Error).message}` });
      }
  }
  const r = validateSnapshot(snapshot, schema, cells);
  const diagnostics = adapter.cells || !requests.length ? [...extra, ...r.diagnostics] : [...extra, ...r.diagnostics.filter((x) => !(x.code === 'unsupported-capability' && x.address))];
  return { ok: !diagnostics.some((x) => x.severity === 'error'), diagnostics };
}

export type { CellRule };
