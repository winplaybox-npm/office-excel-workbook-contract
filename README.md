# office-excel-workbook-contract

Typed, **read-only** structure contracts for Excel workbooks in Office.js add-ins. Fail clearly when a required worksheet, table, column, named range, formula or data-validation rule changes, before your automation runs.

- Core engine is host-independent: test it in Node against a snapshot or the in-memory adapter.
- Validation never modifies the workbook. Mutations are out of scope for v1.
- Reads **metadata only**. Cell contents are read only for cells you list in `cells`, and only their formula and data-validation type.
- Never evaluates formulas, runs macros or refreshes external data. No telemetry, no network. Office.js is not bundled.
- Deterministic diagnostics with stable codes and worksheet/table/range context. Reports are plain text, not colour.

## Install

```sh
npm install office-excel-workbook-contract
```

## Usage

```ts
import { createOfficeExcelAdapter, defineWorkbookContract, validateWorkbook } from 'office-excel-workbook-contract';

const contract = defineWorkbookContract({
  worksheets: [
    { id: '{00000000-0001-0000-0000-000000000000}', name: 'Inputs', protected: true, position: 0, rows: { max: 50 } },
    { name: 'Data', visibility: 'Visible' },
    { name: 'Lookup', visibility: ['Hidden', 'VeryHidden'] },
  ],
  tables: [{ name: 'Orders', worksheet: 'Data', columns: ['OrderId', 'Date', 'Amount'], columnPolicy: 'ordered', rows: { min: 1 } }],
  namedRanges: [
    { name: 'TaxRate', refersTo: '=Inputs!$B$2' },
    { name: 'Regions', scope: 'Lookup', rows: 12, columns: 1 },
  ],
  cells: [
    { worksheet: 'Inputs', address: 'B3', formula: true, formulaPattern: /^=SUM\(/i },
    { worksheet: 'Inputs', address: 'B2', formula: false, dataValidation: 'Decimal' },
  ],
  workbookProtected: true,
  unexpectedWorksheets: 'warning',
  externalLinks: 'info',
});

await Office.onReady();
const result = await validateWorkbook(createOfficeExcelAdapter(), contract);
if (!result.ok) for (const d of result.diagnostics) console.warn(`[${d.code}] ${d.message}`);
```

## Contract reference

| Rule | Fields |
| --- | --- |
| `worksheets[]` | `name`, optional stable `id` (detects renames), `required` (default true), `visibility`, `protected`, `position`, `rows` / `columns` bounds of the used range. |
| `tables[]` | `name`, optional `id`, `worksheet`, `required`, `columns`, `columnPolicy` (`subset` default, `ordered`, `exact`), `rows` (data rows), `headersVisible`. |
| `namedRanges[]` | `name` (case-insensitive), `scope` (`Workbook` default or a sheet name), `required`, `refersTo` (exact formula or RegExp), `rows`, `columns`. |
| `cells[]` | `worksheet`, `address`, `formula` (true = must be a formula, false = must be a constant), `formulaPattern` (exact text or RegExp; never evaluated), `dataValidation` (type such as `List`, `WholeNumber`, or `null` for none). |
| top level | `workbookProtected`, `unexpectedWorksheets` (`ignore` default), `externalLinks` (`info` default), `positionSeverity` (`warning` default). |

`defineWorkbookContract` throws `WorkbookContractSchemaError` for duplicate worksheets, tables or scoped names, and invalid cell addresses.

## Diagnostic codes

`missing-worksheet`, `renamed-worksheet`, `worksheet-visibility`, `worksheet-protection`, `worksheet-position`, `worksheet-dimensions`, `unexpected-worksheet`, `missing-table`, `renamed-table`, `duplicate-table`, `table-worksheet`, `missing-column`, `column-order`, `unexpected-column`, `table-rows`, `table-headers`, `missing-named-range`, `named-range-target`, `named-range-dimensions`, `formula-missing`, `formula-unexpected`, `formula-mismatch`, `data-validation`, `workbook-protection`, `external-links`, `unsupported-capability`, `host-error`.

`result.ok` is false when any diagnostic has severity `error`. Host errors become `host-error` diagnostics. Results that were already read are kept.

## Host capability matrix

| Capability | ExcelApi | If unsupported |
| --- | --- | --- |
| Worksheets, tables, columns, workbook names | 1.1 | n/a |
| Worksheet protection | 1.2 | `unsupported-capability` warning |
| Used range, sheet-scoped names | 1.4 | `unsupported-capability` warning |
| Workbook protection | 1.7 | `unsupported-capability` warning |
| Data validation | 1.8 | `unsupported-capability` warning |
| Linked workbooks (external links) | 1.17 | not reported |

Missing capabilities are reported as `unsupported-capability`, not as a failed rule. The adapter uses two batched `context.sync()` calls for metadata and one for requested cells.

## Testing with fixtures

```ts
import { createMemoryWorkbookAdapter, validateSnapshot } from 'office-excel-workbook-contract';

validateSnapshot({ worksheets: [{ id: '1', name: 'Inputs', position: 0, visibility: 'Visible' }], tables: [], names: [] }, contract);
```

## Limitations

- A structurally valid workbook is not necessarily financially or legally correct.
- Behaviour can differ between Excel on the web, Windows and macOS. Test on every host you support.

## License

MIT
