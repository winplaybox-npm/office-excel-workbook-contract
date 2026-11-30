export type Visibility = 'Visible' | 'Hidden' | 'VeryHidden';
export type Severity = 'error' | 'warning' | 'info';

/** Metadata-only snapshot of a workbook. Cell values are never part of it. */
export interface WorkbookSnapshot {
  worksheets: WorksheetInfo[];
  names: NamedItemInfo[];
  tables: TableInfo[];
  protection?: { workbookProtected?: boolean };
  /** Number of external workbook links, when the host exposes it. */
  externalLinkCount?: number;
  /** Capabilities the adapter could not read (e.g. "dataValidation"). */
  unsupported?: string[];
}

export interface WorksheetInfo {
  id: string;
  name: string;
  position: number;
  visibility: Visibility | string;
  protected?: boolean;
  /** Used range address without sheet name, e.g. "A1:F20". */
  usedRange?: string;
}

export interface NamedItemInfo {
  name: string;
  /** "Workbook" or the worksheet name for sheet-scoped names. */
  scope: string;
  type: string;
  /** e.g. "=Sheet1!$A$1:$B$4" */
  formula: string;
  visible?: boolean;
}

export interface TableInfo {
  id: string;
  name: string;
  worksheet: string;
  columns: string[];
  rowCount?: number;
  showHeaders?: boolean;
}

/** Formula/data-validation metadata for one cell, requested only for cells named in the contract. */
export interface CellMeta {
  address: string;
  formula?: string;
  hasFormula?: boolean;
  dataValidation?: { type: string; rule?: unknown } | null;
}

export interface WorkbookAdapter {
  snapshot(): Promise<WorkbookSnapshot>;
  /** Reads formula / data-validation metadata for specific cells. Optional. */
  cells?(requests: Array<{ worksheet: string; address: string }>): Promise<Array<CellMeta & { worksheet: string }>>;
}

export interface Range {
  min?: number;
  max?: number;
}

export interface WorksheetRule {
  /** Stable selector preferred over name when present. */
  id?: string;
  name: string;
  required?: boolean;
  visibility?: Visibility | Visibility[];
  protected?: boolean;
  position?: number;
  /** Bounds for the used range. */
  rows?: Range;
  columns?: Range;
}

export interface TableRule {
  id?: string;
  name: string;
  worksheet?: string;
  required?: boolean;
  /** Required headers. */
  columns?: string[];
  /** 'subset' (default): columns must exist; 'ordered': must appear in this relative order; 'exact': identical list. */
  columnPolicy?: 'subset' | 'ordered' | 'exact';
  rows?: Range;
  headersVisible?: boolean;
}

export interface NamedRangeRule {
  name: string;
  /** "Workbook" (default) or worksheet name. */
  scope?: string;
  required?: boolean;
  /** Exact formula (e.g. "=Inputs!$B$2") or pattern. */
  refersTo?: string | RegExp;
  /** Expected range dimensions. */
  rows?: number;
  columns?: number;
}

export interface CellRule {
  worksheet: string;
  address: string;
  /** true: must be a formula; false: must be a constant. */
  formula?: boolean;
  /** Formula text must match (exact string, case-insensitive, or RegExp). Formulas are never evaluated. */
  formulaPattern?: string | RegExp;
  /** Expected data-validation type ("List", "WholeNumber", ...) or null for none. */
  dataValidation?: string | null;
}

export interface WorkbookSchema {
  worksheets?: WorksheetRule[];
  tables?: TableRule[];
  namedRanges?: NamedRangeRule[];
  cells?: CellRule[];
  workbookProtected?: boolean;
  /** Severity for sheets not in the contract. Default 'ignore'. */
  unexpectedWorksheets?: 'ignore' | Severity;
  /** Severity for external links. Default 'info'. */
  externalLinks?: 'ignore' | Severity;
  /** Severity when a sheet is in a different position than declared. Default 'warning'. */
  positionSeverity?: Severity;
}

export interface WorkbookContract extends WorkbookSchema {
  readonly __contract: true;
}

export type DiagnosticCode =
  | 'missing-worksheet'
  | 'renamed-worksheet'
  | 'worksheet-visibility'
  | 'worksheet-protection'
  | 'worksheet-position'
  | 'worksheet-dimensions'
  | 'unexpected-worksheet'
  | 'missing-table'
  | 'renamed-table'
  | 'duplicate-table'
  | 'table-worksheet'
  | 'missing-column'
  | 'column-order'
  | 'unexpected-column'
  | 'table-rows'
  | 'table-headers'
  | 'missing-named-range'
  | 'named-range-target'
  | 'named-range-dimensions'
  | 'formula-missing'
  | 'formula-unexpected'
  | 'formula-mismatch'
  | 'data-validation'
  | 'workbook-protection'
  | 'external-links'
  | 'unsupported-capability'
  | 'host-error';

export interface Diagnostic {
  code: DiagnosticCode;
  severity: Severity;
  message: string;
  worksheet?: string;
  table?: string;
  namedRange?: string;
  address?: string;
  expected?: unknown;
  actual?: unknown;
}

export interface ValidationResult {
  ok: boolean;
  diagnostics: Diagnostic[];
}
