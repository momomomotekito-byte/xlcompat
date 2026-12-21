# xlcompat usability audit report

- Target: xlcompat 0.1.0 (`package.json`)
- Date: 2026-12-20
- Environment: Windows / pwsh / Node.js v24.22.1
- Constraint: **Only this report is newly created**. No existing file was edited.
- Method: Read `README.md` / `PUBLISHING.md` / `docs/*.md`, the public API of `src/index.ts` (measured 80 runtime exports at the time; re-measured 88 on 2026-12-21, which includes the async API, `ERR`, `recalcArray` and `decodePtgs`) and every command in `bin/xlcompat.ts`, then actually ran the CLI and Node to confirm behavior. Line numbers are physical lines in the real files.

Materials read: `README.md`, `PUBLISHING.md`, `docs/code-audit.md`, `docs/commercial-comparison.md`, `docs/known-divergences.md`, `docs/oracle-residuals.md`, `docs/tool-comparison.md`.

---

## 0. Executive summary

xlcompat is a technically ambitious library that combines "calculation engine + all-format read/write + object manipulation" with zero external dependencies. On the other hand, **there is almost no onboarding path for a first-time user**.

- The README focuses on features and compatibility rates; it does not mention `npm install`, the Node requirement, the CLI, or where the `book.xlsx` used in the 5-minute example comes from.
- `docs/` is all internal comparison, audit and residual material: there is no user-facing API reference or tutorial. The re-exports in `src/index.ts` have no JSDoc.
- Public API types are incomplete. `FunctionImpl` (appearing in the `FUNCTIONS` type), `ArgValue` (`evaluate`'s return type) and the various `*Options` cannot be imported from the package.
- The seven read functions return inconsistent shapes; in particular `readXls`'s `formulas` are Ptg hex rather than formula strings.
- `recalc()` silently collapses array results to the top-left cell; only the CLI can avoid this with `--array`.
- The CLI declares `--json` but silently ignores it for recalc / convert / diff / whatif / functions; `--help` is not per-command; `--version` reports an unknown command; `functions | head` crashes with an EPIPE stack trace.

Severity breakdown: **32 findings (8 high / 15 medium / 9 low)**. The top 10 are collected at the end.

| Severity | Count | Examples |
|---|---|---|
| High | 8 | README contradictions, missing getting-started example, missing API reference, inconsistent read results, leaked types, `recalc` array collapse, ignored `--json`, implicit CSV conversion |
| Medium | 15 | `sheetTo*` naming, null/undefined conventions, inconsistent defaults, name casing, whatIf positional args and side effects, shipping `.ts` directly, error model, date helpers, CLI cell addressing, help/version, EPIPE, sheet-qualified references, locale global state, recalc report |
| Low | 9 | addExistingSheet return value, XlError identity, ParseError positions, functions metadata, recalc --out csv, silent `[]` for huge ranges, streaming API asymmetry, package metadata, README language |

> Several items above were addressed after this audit (for example the README was rewritten and `docs/usage.md` was added). Treat this as a snapshot of the state on 2026-12-20.


## 1. Measured facts (evidence)

| Metric | Measured value | Source |
|---|---|---|
| Function count | **466** | `node -e "import('./src/index.ts').then(m=>console.log(m.FUNCTIONS.size))"` |
| Runtime export count | **88** (80 at the audit date) | `Object.keys(await import('./src/index.ts')).length` |
| `recalc('=SEQUENCE(3,2)')` | `1` (top-left only) | Execution result. `src/index.ts:98` |
| `parseCsv('id,val\n00123,TRUE')` | `[["id","val"],[123,true]]` | Execution result. `src/csv.ts:40-51` |
| `toCsv([[XlError('#N/A'), null]])` | `"#N/A,"` | Execution result. The error becomes a string on round-trip |
| `eval "=SEQUENCE(2)" --json` | `1` | CLI run |
| `eval "=SEQUENCE(2)" --array` | `[[1],[2]]` | CLI run |
| `functions --json \| Select-Object -First 3` | Abnormal exit with an EPIPE stack trace | CLI run |
| `eval "=1+1" --outt foo` | `2`, exit code 0 (unknown option ignored) | CLI run |
| `recalc --help` | Shows only the global usage | CLI run |
| `--version` | `Unknown command: --version` / exit code 1 | CLI run |
| `s.set('Sheet1!A1',5); s.get('A1')` | `null` (the key is stored as `SHEET1!A1`) | Execution result. `src/sheet.ts:88-90` |
| `parseFormula('=SUM(')` | `ParseError: Unexpected token eof ''` | Execution result. No position information |

---

## 2. Discoverability and documentation

### U01. README numbers and "limitations" contradict the implementation [High]

**Status: Updated (2026-12-21).** The README now states 466 functions and 1,275 tests, and `docs/commercial-comparison.md` states 466, so the numbers agree across the documents. The historical evidence below is kept for reference.

**Evidence**

| README statement | Location | Actual |
|---|---|---|
| "465 functions" | `README.md:12` | `FUNCTIONS.size = 466` |
| "188 functions" in the comparison table | `README.md:51` | 466 |
| "454 functions" | `docs/commercial-comparison.md:31` | 466 |
| "466 functions" | `docs/tool-comparison.md:28` | 466 (matches) |
| "`.xls` / `.xlsb` / `.ods` unsupported" | `README.md:64` | `readXls` / `readXlsb` / `readOds` are exported (`src/index.ts:118,140,153`), and the CLI supports them too (`bin/xlcompat.ts:285-286`) |
| "XLSB reading (partial)" | `README.md:55` | `docs/tool-comparison.md:42` says `◯` |
| "test suite 1054" | `README.md:42` | `docs/code-audit.md:6` said 1023 at the audit date (current suite: 1,275) |

The same README says both "supports XLSB/ODS" and "unsupported", so a new user cannot tell which to believe. The function count has 4 different values across 4 documents.

**Suggested improvements**

1. Do not hand-write the numbers; generate them from one place.

```ts
// scripts/check-readme.ts (include in npm test)
import { readFileSync } from 'node:fs';
import assert from 'node:assert/strict';
import { FUNCTIONS } from '../src/index.ts';

const readme = readFileSync('README.md', 'utf8');
assert.match(readme, new RegExp(`${FUNCTIONS.size} functions`), 'README function count is stale');
```

2. Rewrite the "Limitations" at `README.md:62-66` to match the implementation and `docs/known-divergences.md`. For example:

```md
## Limitations (README excerpt at the time)
- Full reproduction of array formulas and spills is unsupported (e.g. reading into a single cell)
- Excel's undefined behavior (approximate match on unsorted ranges etc.) is best effort.
  See docs/known-divergences.md for details
- Approximate MATCH / VLOOKUP matches assume sorted arrays of the same type
```

3. Turn legacy-format support into a "read: ◯ / write: ◯" table and generate both the README and `docs/tool-comparison.md` from it.

---

### U02. No 5-minute getting-started example (install / Node requirement / CLI / writing) [High]

**Evidence**
- "Usage" at `README.md:16-30` has only 2 examples and never says where `book.xlsx` comes from.
- `npm install xlcompat`, `node >= 22.6` and `npx xlcompat` appear nowhere in the README (0 hits with `rg`).
- `README.md` never mentions the CLI (`bin/xlcompat.ts`). `PUBLISHING.md` is for maintainers and has no user-facing setup information.
- There are no formatting or writing examples either. `formatValue` appears only in the feature table (`README.md:14`).

**Suggested improvements**

Put "Install → 5-minute tutorial → CLI" at the top of the README.

````md
## Installation
Node.js 22.6 or later (because TypeScript is executed as-is).

```sh
npm install xlcompat
```

## 5-minute tutorial

```ts
import {
  Workbook, WorkbookEvaluator, FUNCTIONS,
  writeXlsx, readXlsx, formatValue,
} from 'xlcompat';

// 1. Create
const wb = new Workbook();
const s = wb.addSheet('Sales');
s.set('A1', 'Month'); s.set('B1', 'Revenue');
s.set('A2', 'Jan'); s.set('B2', 120);
s.set('A3', 'Feb'); s.set('B3', 180);
s.setFormula('B4', '=SUM(B2:B3)');

// 2. Calculate
new WorkbookEvaluator(wb, FUNCTIONS).recalcAll();
console.log(formatValue(s.get('B4'), '#,##0')); // 300

// 3. Save
writeXlsx(wb, 'sales.xlsx');

// 4. Read back
const { workbook } = readXlsx('sales.xlsx');
console.log(workbook.getSheet('Sales')?.get('B4')); // 300
```
````

Also add a CLI section.

```sh
npx xlcompat --help
npx xlcompat eval "=SUM(1,2,3)" --json      # 6
npx xlcompat recalc book.xlsx --out out.xlsx
npx xlcompat convert book.xlsx out.json
```

Furthermore, put `01-recalc.ts`, `02-read-write.ts`, `03-cli.sh` in an `examples/` directory so that `npm run example:01` works.

---

### U03. No API reference, and no descriptions on the `src/index.ts` re-exports [High]

**Status: Updated (2026-12-21).** `docs/api.md` (export reference) and `docs/usage.md` (CLI and API guide) now exist, so the "no user-facing API reference" part is resolved. Per-symbol JSDoc on the re-exports is still missing.

**Evidence**
- The 5 files in `docs/` are `code-audit` / `commercial-comparison` / `known-divergences` / `oracle-residuals` / `tool-comparison`, all comparison, audit and internal material. There is no user-facing API list or guide.
- `src/index.ts:106-160` is almost entirely `export { ... } from './...'`, with no JSDoc per symbol. Only `recalc` (`:85-88`) and `recalcWorkbook` (`:101`) have JSDoc.
- `package.json` has no generation tool such as typedoc (there are no `devDependencies` at all), so there is no way to generate documentation.
- The implementation of each function has JSDoc (e.g. `src/csv.ts:53-56`, `src/xlsx.ts:291-302`), but it is hard to reach from the public API.

**Suggested improvements**

1. Make `docs/api.md` the source of truth for the public API. Hand-written is fine for now: list the 88 exports of `index.ts` as "category / signature / one-line description / example".
2. Make it generatable. Add typedoc as a devDependency and use `src/index.ts` as the entry.

```json
{
  "scripts": {
    "docs": "typedoc --plugin typedoc-plugin-markdown --entryPoints src/index.ts --out docs/api --readme none"
  }
}
```

3. Add a one-line JSDoc to the re-exports in `index.ts` too, with at least one `@example`.

```ts
/** Reads .xlsx and returns all sheets, named ranges and style IDs. @example readXlsx('book.xlsx').workbook */
export { readXlsx, readXlsxBuffer } from './xlsx.ts';
```

4. Move internal material to `docs/internal/` and split "for users (api, cli, tutorial)" and "for developers (internal)" in `docs/README.md`.

---

## 3. API consistency

### U04. The 7 read functions return inconsistent shapes [High]

**Status: Partially updated (2026-12-21).** `readXls` now restores formula strings through `decodePtgs` and falls back to hex only when decoding fails. The different return shapes (`XlsxWorkbook`, `OdsWorkbook`, `XlsbWorkbook`, `XlsReadResult`, `StyledWorkbook`, inline styles type, callback streaming) remain.

**Evidence**

| Function | Return value | Contents of `formulas` |
|---|---|---|
| `readXlsx` / `readXlsxBuffer` | `XlsxWorkbook` = `{ workbook, sheet, formulas, styleIds, vbaProject? }` (`src/xlsx.ts:291-302`) | Formula strings |
| `readOds` / `readOdsBuffer` | `OdsWorkbook` = `{ workbook, sheet, formulas }` (`src/ods.ts:23-30`) | Formula strings |
| `readXlsb` / `readXlsbBuffer` | `XlsbWorkbook` = `{ workbook, sheet, formulas }` (`src/xlsb.ts:374-378`) | Formula strings |
| `readXls` / `readXlsBuffer` | `XlsReadResult` = `{ workbook, sheet, formulas }` (`src/xls-reader.ts:387-394`) | **Ptg hex. Explicitly documented as not restoring formula strings** |
| `readStyledXlsx` | `StyledWorkbook` = `{ workbook, styleOf(...) }` (`src/styled.ts:13-17`) | None |
| `readStyles` | Inline type `{ styles, byId }` (`src/styled.ts:46-51`) | None |
| `readXlsxStream` | `void` (callback) (`src/xlsx-stream.ts:392`) | None |

Under the same name `formulas`, XLSX/ODS/XLSB give formula strings and XLS gives hex tokens. Only the `styled` ones have a different shape. Only streaming is callback-based. Code written to be format-swappable breaks silently.

**Suggested improvements**

Define a common interface and make each reader satisfy it.

```ts
// src/read-result.ts
export interface WorkbookReadResult {
  workbook: Workbook;
  /** First sheet (for convenience) */
  sheet: Sheet;
  /** Cell ref -> formula string. For formats that cannot be restored, an empty Map + warnings */
  formulas: Map<string, string>;
  /** Description of content that was skipped or could not be restored */
  warnings: string[];
}

export interface XlsxReadResult extends WorkbookReadResult {
  styleIds: Map<string, number>;
  vbaProject?: Buffer;
}
```

- For XLS, make `formulas` formula strings and move what could not be restored into `unsupportedFormulas: Map<string, string>` (`decodePtgs` already exists at `src/xls-ptg.ts:262`).
- Export `readWorkbook(path): WorkbookReadResult`, which auto-detects the format. The same logic already exists as the CLI private `loadWorkbook` (`bin/xlcompat.ts:274-295`), so move it into `src`.
- Give `readStyles` a named type.

```ts
export interface StyleTable {
  styles: CellStyle[];
  byId(id: number): CellStyle | undefined;
}
export function readStyles(path: string): StyleTable;
```

- Mark `XlsxWorkbook`'s `sheet` / `formulas` / `styleIds` as `@deprecated` and document in the README the plan to consolidate on `workbook`.

---

### U05. `sheetTo*` names do not match the types they actually take [Medium]

**Evidence**

| Function | Type received | Evidence |
|---|---|---|
| `toHtml` / `toJson` / `toMarkdown` / `toTsv` / `toSpreadsheetML` / `toMhtml` | `Workbook` | `src/export.ts:103,140`, `src/export2.ts:100`, `src/export3.ts:9` |
| `toCsv` | `ExcelValue[][]` | `src/csv.ts:178` |
| `sheetToCsv` | `Sheet` + `{from,to}` | `src/csv.ts:198-202` |
| `sheetToPdf` / `sheetToPdfJa` / `sheetToXps` | **`Workbook`** | `src/pdf-export.ts:246-249`, `src/pdf-export-ja.ts:734`, `src/xps-export.ts:385-388` |
| `sheetFromCsv` | string → `Sheet` | `src/csv.ts:145` |

`sheetToPdf` is named `sheet` but takes a `Workbook`. Only `toCsv` takes a row array. Only `sheetToCsv` requires a range object.

**Suggested improvements**

- Keep the existing names but add meaningful aliases (to avoid breaking changes).

```ts
export { toHtml as workbookToHtml, toJson as workbookToJson, toMarkdown as workbookToMarkdown };
export { toCsv as rowsToCsv };
export { sheetToPdf as workbookToPdf, sheetToXps as workbookToXps };

/** PDF for Sheet only. */
export function sheetToPdf(sheet: Sheet, options?: PdfOptions): Buffer;
/** Sheet to CSV. range is "A1:B3" or {from,to}; defaults to the used range. */
export function sheetToCsv(sheet: Sheet, range?: RangeSpec, options?: ToCsvOptions): string;
```

- While still 0.x, make `sheetToPdf`'s argument `Workbook | Sheet` (there is precedent: `WorkbookEvaluator` accepts `Workbook | Sheet` at `src/evaluator.ts:603`).
- Write the naming convention into docs: `read*` = format → data, `write*` = data → format, `to*` = data → string, `parse*` = string → data, `sheet*` = per Sheet.

---

### U06. `null` vs `undefined` differs from API to API [Medium]

**Evidence**

| API | Representation of absence |
|---|---|
| `Sheet.get` (empty cell) | `null` (`src/sheet.ts:150-153`) |
| `Sheet.getFormula` | `undefined` (`src/sheet.ts:97-99`) |
| `Workbook.getSheet` | `undefined` (`src/workbook.ts:109-111`) |
| `Workbook.getName` | `undefined` (`src/workbook.ts:130-132`) |
| `readStyles().byId` | `undefined` (`src/styled.ts:46-51`) |
| Empty field of `parseCsv` | `null` (`src/csv.ts:40-41`) |
| `XlsxWorkbook.vbaProject` | `undefined` (`src/xlsx.ts:300-301`) |

An empty Excel cell being `null` is natural given the `ExcelValue` definition, but the same "absent" is mixed between `undefined` and `null`. `if (!value)` catches both, but `value === null` misses one.

**Suggested improvements**

- Decide a convention and write it in docs: **"empty as an Excel value" is `null`, "absent JavaScript object" is `undefined`**.
- Add explicit check APIs to `Sheet`.

```ts
has(ref: string): boolean;                       // true if a value or formula exists
getOrUndefined(ref: string): ExcelValue | undefined;
```

- Unify lookups (`getSheet`, `getName`, `byId`) on `undefined` and find the ones returning `null`.

---

### U07. Default arguments vary from API to API [Medium]

**Evidence**

| API | Default | Evidence |
|---|---|---|
| `recalc(formula, sheet?, functions?, workbook?)` | Yes (`FUNCTIONS`) | `src/index.ts:89-93` |
| `recalcWorkbook(workbook, functions?)` | Yes | `src/index.ts:102` |
| `WorkbookEvaluator(source, functions)` | **Required** | `src/evaluator.ts:603` |
| `ctx.functions` of `evaluate(node, ctx)` | **Required** | `src/evaluator.ts:32-34, 326` |
| `whatIf(..., functions)` | **Required** | `src/whatif.ts:22-28` |
| `whatIf2D(..., functions)` | **Required** | `src/whatif.ts:46-54` |
| `formatValue(value, formatCode)` | **Required** | `src/format.ts:161` |
| `parseCsv(text, options?)` | Yes | `src/csv.ts:57` |
| `Sheet(name = 'Sheet1')` | Yes | `src/sheet.ts:84` |

Even though they all use the same `FUNCTIONS`, `recalc` can omit it and `WorkbookEvaluator` cannot. Learners get confused about "why do I pass it only here?".

**Suggested improvements**

- Move the function registry to `src/functions/registry.ts` and reference it as a default from `evaluator` too (the function modules do not import evaluator, so there is no cycle).

```ts
// src/functions/registry.ts
export const FUNCTIONS: ReadonlyMap<string, FunctionImpl> = new Map([...]);

// src/evaluator.ts
constructor(source: Workbook | Sheet, functions: ReadonlyMap<string, FunctionImpl> = FUNCTIONS) { ... }

// src/whatif.ts
export function whatIf(..., functions: ReadonlyMap<string, FunctionImpl> = FUNCTIONS) { ... }

// src/format.ts
export function formatValue(value: ExcelValue, formatCode = 'General'): string { ... }
```

- Overloading `readXlsx(pathOrBuffer)` etc. would remove the need to write `readFileSync` every time.

---

### U08. Names in a workbook come back uppercase [Medium]

**Evidence**
- `Workbook.setName` stores under `name.toUpperCase()` (`src/workbook.ts:126-128`).
- `nameEntries()` returns that key as-is (`src/workbook.ts:134-136`). After `setName('myRange', 'Sheet1!A1')`, `nameEntries()` is `[['MYRANGE', ...]]`.
- `setExternalValue` / `getExternalValue` also uppercase the key (`src/workbook.ts:139-153`).

Excel names are case-insensitive, but display is as the user typed it. Emitting `nameEntries()` into a UI or JSON shows uppercase.

**Suggested improvements**

Preserve the original spelling.

```ts
private readonly names = new Map<string, { name: string; ref: string }>();

setName(name: string, ref: string): void {
  this.names.set(name.toUpperCase(), { name, ref });
}
nameEntries(): [string, string][] {
  return [...this.names.values()].map((n) => [n.name, n.ref]);
}
```

---

### U09. `whatIf` / `whatIf2D` take 5/7 positional args and return after mutating the input [Medium]

**Evidence**
- `whatIf(workbook, formulaCell, inputCell, values, functions)` (`src/whatif.ts:22-28`).
- `whatIf2D(workbook, formulaCell, rowInput, rowValues, colInput, colValues, functions)` (`src/whatif.ts:46-54`).
- The JSDoc says "the input cell keeps the last value" (`src/whatif.ts:20`). The caller's workbook is changed as a side effect.
- Returns `[]` silently when the sheet is missing (`src/whatif.ts:29-30, 56-58`).

Seven positional args are hard to catch by type even if you get the order wrong (`CellAddress` and `ExcelValue[]` alternate). The side effect also does not feel like an "analysis function".

**Suggested improvements**

Add an options-object version and deprecate the old one.

```ts
export interface WhatIfOptions {
  formula: CellAddress | string;
  input: CellAddress | string;
  values: ExcelValue[];
  functions?: ReadonlyMap<string, FunctionImpl>;
  /** default true: restore the original input cell value */
  restore?: boolean;
}

export function whatIf(workbook: Workbook, options: WhatIfOptions): ExcelValue[] {
  const inputSheet = requireSheet(workbook, options.input);
  const original = inputSheet.get(options.input.ref);
  try {
    /* ... */
  } finally {
    if (options.restore !== false) inputSheet.set(options.input.ref, original);
  }
}
```

Accept `"Sheet1!B2"` strings too, and throw instead of returning `[]` when the sheet is missing.

---

### U10. `Workbook.addExistingSheet` return value and duplicate behavior are ambiguous [Low]

**Evidence**
- `addSheet` returns a `Sheet` (`src/workbook.ts:97-101`), but `addExistingSheet` returns `void` (`src/workbook.ts:103-107`).
- Adding a sheet with the same name (case-insensitive) does not error; `Map.set` overwrites it. Only the original name remains once in `order` (`src/workbook.ts:104-106`).

**Suggested improvements**

```ts
addExistingSheet(sheet: Sheet): Sheet {
  const key = sheet.name.toUpperCase();
  if (this.sheets.has(key)) {
    throw new Error(`Duplicate sheet name: ${sheet.name}`);
  }
  this.order.push(sheet.name);
  this.sheets.set(key, sheet);
  return sheet;
}
/** Deliberate replacement goes here. */
replaceSheet(sheet: Sheet): void { ... }
```

When `readXlsx` etc. read a broken file containing duplicate sheets, either use `replaceSheet` or emit a warning.

---

## 4. Types

### U11. Public API types are cut off mid-way (`FunctionImpl` / `ArgValue` / `*Options`) [High]

**Status: Partially updated (2026-12-21).** `FunctionImpl`, `ArgValue`, `ArgMeta` and `EvalContext` are now exported from `src/index.ts`. The `*Options` types (e.g. `ToHtmlOptions`, `ToCsvOptions`) are still not exported.

**Evidence**
- `FUNCTIONS` is exported with type `ReadonlyMap<string, FunctionImpl>` (`src/index.ts:48`). But `FunctionImpl` is defined at `src/evaluator.ts:19` and is not re-exported from `index.ts`.
- `evaluate`'s return type is `ArgValue` (`src/evaluator.ts:326`), but `ArgValue` is not exported either.
- `EvalContext` (`src/evaluator.ts:32-40`) is not exported either. It is the type needed when writing custom functions with `FUNCTIONS`.
- `ExcelErrorCode` (`src/value.ts:14-22`) is not exported either. `XlError` is public, but the type of its `code` cannot be imported.
- `ParseCsvOptions` / `ToCsvOptions` (`src/csv.ts:22-32`), `ToHtmlOptions` / `ToJsonOptions` (`src/export.ts:16-28`), `ToMarkdownOptions` / `ToTsvOptions` (`src/export2.ts:19-27`), `CellFont` / `CellFill` (`src/sheet.ts:18-30`) are not exported either.
- On the other hand, `CellStyle`, `TableDefinition`, `PivotDefinition`, `ChartDefinition` etc. are public (`src/index.ts:109,137,155,157`).
- `ERR` / `isError` (`src/value.ts:37-49`) are not exported either, so the only public way to build an error value is `new XlError('#N/A')`.

**Suggested improvements**

```ts
// add to src/index.ts
export type { FunctionImpl, EvalContext, ArgValue, ArgMeta } from './evaluator.ts';
export type { ExcelErrorCode } from './value.ts';
export type { ParseCsvOptions, ToCsvOptions } from './csv.ts';
export type { ToHtmlOptions, ToJsonOptions } from './export.ts';
export type { ToMarkdownOptions, ToTsvOptions } from './export2.ts';
export type { CellFont, CellFill } from './sheet.ts';
export type { StyleTable } from './styled.ts';
export { ERR, isError, toNumber, toText, numberToText } from './value.ts';
export { normalizeRef, parseRef, formatRef } from './sheet.ts';
export { decodePtgs } from './xls-ptg.ts';
export { odfFormulaToExcel, dateValueToSerial } from './ods.ts';
export { currencySymbol } from './locale.ts';
```

Add a custom-function example to docs.

```ts
import { FUNCTIONS, type FunctionImpl, type ArgValue, XlError } from 'xlcompat';

const DOUBLE: FunctionImpl = (args: ArgValue[]) => {
  const n = args[0];
  return typeof n === 'number' ? n * 2 : new XlError('#VALUE!');
};
const functions = new Map([...FUNCTIONS, ['DOUBLE', DOUBLE]]);
```

---

### U12. `recalc` silently collapses array results to the top-left cell [High]

**Status: Updated (2026-12-21).** `recalcArray` is now exported from the package, so the raw array result is available from the API without the CLI. `recalc` still returns the top-left value by design.

**Evidence**
- At the end of `src/index.ts:89-99`: `return Array.isArray(v) ? (v[0]?.[0] ?? null) : v;`.
- Execution result: `recalc('=SEQUENCE(3,2)')` → `1`.
- To get the whole array you must call `evaluate(parseFormula(...), ctx)` yourself (`src/evaluator.ts:326`). However, the return type `ArgValue` is not exported (U11).
- Only the CLI avoids this with `--array` (`bin/xlcompat.ts:425-435`).

Reading "recalc evaluates a formula and returns its value", you would expect all results even for an array formula. Moreover, the `ExcelValue` type does not include arrays, so by type it "returns a scalar".

**Suggested improvements**

```ts
/** Evaluates a formula and returns its value if scalar, or the top-left value if an array. The full array is recalcArray. */
export function recalc(formula: string, sheet = new Sheet(), functions = FUNCTIONS, workbook?: Workbook): ExcelValue {
  return recalcArray(formula, sheet, functions, workbook)[0]?.[0] ?? null;
}

/** Evaluates a formula and always returns a 2-D array. */
export function recalcArray(formula: string, sheet = new Sheet(), functions = FUNCTIONS, workbook?: Workbook): ExcelValue[][] {
  const v = evaluate(parseFormula(formula), { sheet, functions, workbook });
  return Array.isArray(v) ? v : [[v]];
}
```

Document "recalc returns only the top-left" and "recalcArray returns the full array" in the JSDoc and README. Export `ArgValue` and make the direct `evaluate` path usable too.

---

### U13. The package ships raw `.ts` (depends on Node 22.6+ / TS settings) [Medium]

**Evidence**
- `package.json:6-13`: `main` / `types` / `exports` all point at `./src/index.ts`.
- `package.json:24-26`: `engines.node >= 22.6`.
- `tsconfig.json:10`: `noEmit: true`, no `declaration`.
- The README has no description of the Node requirement (U02).

It works with Node 22.6+'s type stripping, but fails at import time on older Node. TypeScript consumers also have to type-check the package's `.ts`-extension imports, so they may be required to set `allowImportingTsExtensions` etc. Since there is no `.d.ts`, `skipLibCheck` does not help either.

**Suggested improvements**

Publish built JS + type definitions in `dist/`.

```json
{
  "main": "./dist/index.js",
  "types": "./dist/index.d.ts",
  "exports": {
    ".": { "types": "./dist/index.d.ts", "import": "./dist/index.js" }
  },
  "files": ["dist", "README.md", "LICENSE", "docs"],
  "scripts": {
    "build": "tsc -p tsconfig.build.json",
    "prepublishOnly": "npm run build && npm test"
  }
}
```

```json
// tsconfig.build.json
{
  "extends": "./tsconfig.json",
  "compilerOptions": {
    "noEmit": false,
    "declaration": true,
    "outDir": "dist",
    "rewriteRelativeImportExtensions": true
  },
  "include": ["src/**/*.ts"]
}
```

Consider whether `engines` can be lowered to about `>=18` once built.

---

### U14. `XlError` is compared by reference and is not immutable [Low]

**Evidence**
- `src/value.ts:24-33`: `code` is `readonly` but not `Object.freeze`d, and there is no `equals`.
- `ExcelValue` includes `XlError` in its union (`src/value.ts:35`).
- When comparing, `a === b` is false unless they are the same instance. The CLI converts via `valueKey` to `err:${code}` and compares (`bin/xlcompat.ts:760-767`), but library users have to do it themselves.
- `ERR` and `isError` are not exported from index (U11).

**Suggested improvements**

```ts
export class XlError {
  readonly code: ExcelErrorCode;
  constructor(code: ExcelErrorCode) {
    this.code = code;
    Object.freeze(this);
  }
  equals(other: unknown): boolean {
    return other instanceof XlError && other.code === this.code;
  }
  static from(code: string): XlError | null {
    return ERROR_CODES.has(code.toUpperCase()) ? new XlError(code.toUpperCase() as ExcelErrorCode) : null;
  }
}
```

---

## 5. Errors

### U15. Error model mixes "exceptions" and "error values", and message language and detail vary [Medium]

**Evidence**
- Excel errors are returned as values (`XlError`) (`src/value.ts:24-35`). This is a correct design.
- On the other hand, I/O, format and reference mistakes throw plain `Error`.
  - `parseRef` → `Invalid cell reference: ${ref}` (`src/sheet.ts:50,55`)
  - `readZip` → `ZIP: EOCD not found` (`src/xlsx.ts:39`)
  - `readXlsxBuffer` → `xlsx: xl/workbook.xml not found` (`src/xlsx.ts:312`)
  - `parseFormula` → `ParseError: Unexpected token eof ''` (`src/parser.ts:33`, execution result)
- Message language is mixed: the library is English, while the CLI uses Japanese (`bin/xlcompat.ts:468, 599, 723, 940` etc.) and English (`:170, 293, 1091`).
- `ParseError` / `TokenizeError` are defined (`src/parser.ts:33`, `src/tokenizer.ts:39`) but not exported from index.
- Errors have no code, hint, file name or position within the formula.

**Suggested improvements**

Define and export a common error class.

```ts
// src/errors.ts
export type XlCompatErrorCode =
  | 'E_REF' | 'E_FORMAT' | 'E_SHEET' | 'E_IO' | 'E_ARG' | 'E_FORMULA' | 'E_UNSUPPORTED';

export class XlCompatError extends Error {
  readonly code: XlCompatErrorCode;
  readonly hint?: string;
  readonly context?: Record<string, unknown>;
  constructor(code: XlCompatErrorCode, message: string, options?: { hint?: string; context?: Record<string, unknown>; cause?: unknown }) {
    super(message, { cause: options?.cause });
    this.name = 'XlCompatError';
    this.code = code;
    this.hint = options?.hint;
    this.context = options?.context;
  }
}
```

```ts
// sheet.ts
if (!m) {
  throw new XlCompatError('E_REF', `Invalid cell reference: ${ref}`, {
    hint: 'Use A1 form (e.g. A1, $B$2). Do not include a sheet name; use Workbook.getSheet(name).get(ref).',
    context: { ref },
  });
}
```

```ts
// parser.ts
throw new ParseError(`Unexpected token ${tok.type} at position ${tok.pos} in "${input}"`, {
  position: tok.pos, expected: ['number', 'identifier', '('],
});
```

The CLI looks up Japanese messages by code.

```ts
catch (error) {
  const e = error as XlCompatError;
  if (hasOpt(args, 'json')) {
    writeJson({ ok: false, error: { code: e.code, message: e.message, hint: e.hint } });
  } else {
    process.stderr.write(`${e.message}\n`);
    if (e.hint) process.stderr.write(`Hint: ${e.hint}\n`);
  }
  process.exitCode = 1;
}
```

Document the two-channel design "Excel errors are return values, everything else is an exception" in docs.

---

### U16. `ParseError` messages have no position information [Low]

**Evidence**
- Execution result: `parseFormula('=SUM(')` → `ParseError: Unexpected token eof ''`.
- `ParseError` at `src/parser.ts:33` only extends `Error`.
- It is not exported from index (only the `Node` type at `src/index.ts:160`).

Users have no choice but to stare at the formula themselves to find "what is wrong".

**Suggested improvements**

Give `ParseError` `position` / `input` / `expected` and export it from index too. In the CLI, display it with a caret.

```text
=SUM(
     ^ the expression ends here. Add a `)`.
```

---

## 6. Default values

### U17. `formatValue`'s `formatCode` is required, and display helpers are not exported [Medium]

**Evidence**
- `formatValue(value: ExcelValue, formatCode: string)` (`src/format.ts:161-163`). `formatCode` has no default. You must pass `'General'` explicitly.
- `toText` / `numberToText` (`src/value.ts:81-102`) are convenient but not exported from index.
- The CLI has its own `formatCell` (`bin/xlcompat.ts:222-229`). The library and the CLI implement display rules separately.

**Suggested improvements**

```ts
/** Renders a value as a display string. formatCode defaults to General. */
export function formatValue(value: ExcelValue, formatCode = 'General'): string;

/** Display without a format (Excel's "General"). */
export function displayValue(value: ExcelValue): string;
```

Move the CLI's `formatCell` onto `formatValue` and remove the double implementation.

---

### U18. Excel date serial <-> `Date` helpers are not exported [Medium]

**Evidence**
- `ExcelValue` has no date type; dates are numeric serials (`src/value.ts:35`).
- `Workbook.date1904` is a public field (`src/workbook.ts:94-95`).
- The ODS side has `dateValueToSerial` (`src/ods.ts:150`), but it is not exported from index (`src/index.ts:140-142`).

Users have to know by themselves about the "1900 epoch", the "1904 epoch" and "Excel's leap-year bug (1900-02-29)".

**Suggested improvements**

```ts
// src/date.ts
/** Excel serial to Date (pass Workbook.date1904 for date1904). */
export function excelSerialToDate(serial: number, date1904 = false): Date;
/** Date to Excel serial. */
export function dateToExcelSerial(date: Date, date1904 = false): number;
/** Whether the 1900-system leap-year bug was taken into account. */
export function isLeapYearBugAffected(serial: number): boolean;
```

Document in the README that "date cells are returned as numeric serials" and add a `formatValue(v, 'yyyy-mm-dd')` example.

---

## 7. CLI

### U19. `--json` is silently ignored in many commands, and the JSON shapes vary [High]

**Evidence**
- USAGE calls `--json` a "common option" while listing the supported commands in parentheses (`bin/xlcompat.ts:77-80`).
- The commands that actually handle `--json` are only eval / cells / sheets / deps / pivot / styles / inspect / read (`bin/xlcompat.ts:438,454,475,537,549,623,875,897,912,972`).
- Adding `--json` to `recalc` / `convert` / `diff` / `whatif` / `functions` / `encrypt` / `decrypt` / `sign` / `verify` still gives text output and exit code 0.
- The JSON shapes differ per command:
  - `eval`: a scalar, or `{"error":"#DIV/0!"}`, or `[[...]]` with `--array`
  - `cells`: `[{sheet, ref, value, formula}]`
  - `sheets`: `["Sheet1"]`
  - `deps`: `{precedents, circular}` / with `--dirty`, `["Sheet!A1"]`
  - `pivot`: `ExcelValue[][]`
  - `styles`: `StyleRecord[]`
  - `inspect`: `InspectRecord`
  - `read`: `{cells, stream}`
- There is no top-level envelope (command name, success, version) and no schema documentation.
- Error values are represented differently in the CLI (`valueToJson` gives `{error: code}`, `bin/xlcompat.ts:202-205`) and in the `toJson` library (`code` string, `src/export.ts:131-134`).

**Suggested improvements**

1. Implement `--json` in every command, or explicitly error when unsupported.

```ts
if (hasOpt(args, 'json') && !JSON_COMMANDS.has(command)) {
  throw new Error(`${command} does not support --json. Supported: ${[...JSON_COMMANDS].join(', ')}`);
}
```

2. Unify the output with an envelope.

```json
{ "ok": true, "command": "cells", "version": "0.1.0", "data": [ ... ] }
{ "ok": false, "command": "cells", "error": { "code": "E_IO", "message": "..." } }
```

3. Decide one JSON representation for error values (e.g. `{"type":"error","value":"#N/A"}` or simply `"#N/A"`).

4. Provide `docs/cli.md` and a JSON Schema (`schema/cli-output.schema.json`), and pin each `--json` output with tests.

---

### U20. Cell addressing differs from command to command [Medium]

**Evidence**

| Command | Addressing |
|---|---|
| `deps --dirty` | `"Sheet1!A1"` or `"A1"` (`bin/xlcompat.ts:110-114, 526-540`) |
| `whatif --formula / --input` | `"Sheet1!B2"` or `"B2"` (`:127-129, 632-647`) |
| `inspect` | Two positional args `<sheet> <ref>` (`:119-120, 930-940`) |
| `cells` / `styles` | Filter with `--sheet <name>` (`:106-108, 146-147`) |
| `pivot` | Header name, column letter or 0-based number for `--row` / `--value` (`:122-125, 565-579`) |
| `eval --file` | Fixed to the first sheet (`:94-98, 413-421`) |

Five ways to do the same "point at a cell" operation. Only `inspect` cannot take `Sheet1!A1`.

**Suggested improvements**

Consolidate the common cell-addressing syntax `[Sheet!]A1` into one parser and use it in all commands.

```ts
// src/sheet.ts (move the CLI private parseCellAddress here)
export interface CellAddress { sheet?: string; ref: string }
export function parseCellAddress(text: string, defaultSheet?: string): CellAddress;
```

```sh
xlcompat inspect book.xlsx --cell "Sheet1!A1"
xlcompat deps book.xlsx --dirty "Sheet1!A1"
xlcompat whatif book.xlsx --formula "Sheet1!B2" --input "Sheet1!A1" --values "1,2,3"
```

Document the roles in docs: `--sheet` is "filter for display", `--cell` is "single-cell addressing".

---

### U21. No per-command `--help`, no `--version`, unknown options ignored [Medium]

**Status: Updated (2026-12-21).** Per-command `--help` works (e.g. `xlcompat eval --help`), `--version` / `-v` prints `0.1.0`, unknown options now exit 1 with `Unknown option: --outt`, and `read` / `inspect` are in the usage list.

**Evidence**
- `main` just prints the global USAGE when `argv.includes('--help')` (`bin/xlcompat.ts:1031-1034`). `recalc --help` gives the same overall help.
- `--version` is treated as a command and exits with code 1 as `Unknown command: --version` (execution result).
- `parseArgs` accepts any name starting with `--` (`bin/xlcompat.ts:159-183`), and each command reads only the names it knows. `eval "=1+1" --outt foo` prints `2` and exits 0 (execution result).
- The command list at the top of USAGE (`:4-20`) is missing `read` and `inspect` (the body has them at `:115,119`).

**Suggested improvements**

- Provide `--help` for each command. At the top of each command function: `if (hasOpt(args,'help')) { printCommandHelp('recalc'); return; }`.
- Add `--version`, reading the version from `package.json`.

```ts
case '--version':
case '-v':
  process.stdout.write(`${readPackageVersion()}\n`);
  return;
```

- Make unknown options an error.

```ts
const KNOWN_COMMON = new Set(['help', 'json', 'locale']);
function assertKnownOptions(args: ParsedArgs, command: string, allowed: string[]): void {
  const known = new Set([...KNOWN_COMMON, ...allowed]);
  for (const name of args.options.keys()) {
    if (!known.has(name)) throw new Error(`Unknown option: --${name} (see ${command} --help)`);
  }
}
```

- Add `read` / `inspect` to the USAGE list and give each command a one-line example.

---

### U22. Closing the output pipe crashes with an EPIPE stack trace [Medium]

**Status: Updated (2026-12-21).** `bin/xlcompat.ts` now handles EPIPE (`process.exit(0)`).

**Evidence**
- Running `node bin/xlcompat.ts functions | Select-Object -First 3` exited abnormally with an unhandled `Error: EPIPE: broken pipe, write` stack trace (execution result).
- `commandFunctions` calls `process.stdout.write` 466 times (`bin/xlcompat.ts:442-446`). If the pipe reader closes first, the `error` event is unhandled.
- `main`'s catch (`:1095-1101`) only catches synchronous exceptions. EPIPE is an asynchronous `error` event on stdout, so it never reaches it.

`xlcompat functions | head -5` is a perfectly ordinary Unix usage, and every time it prints a stack trace.

**Suggested improvements**

```ts
// top of bin/xlcompat.ts
process.stdout.on('error', (err: NodeJS.ErrnoException) => {
  if (err.code === 'EPIPE') process.exit(0);
  throw err;
});
process.stderr.on('error', () => { /* do nothing */ });
```

Add a test.

```sh
node bin/xlcompat.ts functions | head -1
# expected: no stack trace, exit code 0
```

---

### U23. `functions` prints only names, and function metadata does not exist [Low]

**Evidence**
- `commandFunctions` just prints the sorted keys, one per line (`bin/xlcompat.ts:442-446`).
- `FUNCTIONS` is a Map of `FunctionImpl` and has no metadata such as argument counts, categories or descriptions (`src/index.ts:48-83`).
- `--json` is ignored even if passed (U19).

**Suggested improvements**

```ts
export interface FunctionInfo {
  name: string;
  category: 'math' | 'text' | 'date' | 'lookup' | 'stat' | 'financial' | 'eng' | 'array' | 'logic' | 'info';
  minArgs: number;
  maxArgs: number;
  description: string;
  volatile?: boolean;
}
export const FUNCTION_METADATA: ReadonlyMap<string, FunctionInfo>;
```

```sh
xlcompat functions --category math --verbose
xlcompat functions --json
```

This also feeds API reference generation (U03).

---

### U24. `recalc --out out.csv` writes only the first sheet (no warning) [Low]

**Evidence**
- The `.csv` branch of `saveWorkbook` is `workbookToCsv(workbook)` (`bin/xlcompat.ts:337-339`).
- `workbookToCsv` processes only `workbook.sheetNames()[0]` (`bin/xlcompat.ts:310-318`).

Converting a multi-sheet workbook to CSV silently drops the second and later sheets.

**Suggested improvements**

- Add `--sheet <name>`, and error if there are multiple sheets and none is specified.
- Or, if a directory is given like `--out out/`, write `Sheet1.csv` per sheet.
- At least emit a warning to stderr.

---

## 8. Excel-faithful but counter-intuitive behavior

### U25. CSV reading coerces types implicitly, and data changes on round-trip [High]

**Evidence**
- `parseField` turns an empty string → `null`, a numeric-looking string → `number`, `TRUE`/`FALSE` → `boolean` (`src/csv.ts:40-51`). This is documented as the spec in comments too (`src/csv.ts:11-15`).
- Execution result: `parseCsv('id,val\n00123,TRUE')` → `[["id","val"],[123,true]]`. **The leading zero of `00123` disappears, and `TRUE` becomes a boolean.**
- Because whether a field was quoted is not passed to `parseField`, `"00123"` also becomes `123`.
- `toCsv` turns `XlError` into a code string (`src/csv.ts:183-191`, `src/value.ts:81-87`). `toCsv([[XlError('#N/A'), null]])` → `"#N/A,"`. Reading it back makes `#N/A` a string and empty a `null`, but the error value becomes a string, changing its type.

CSV is "raw spreadsheet data", so breaking leading-zero IDs such as postal codes, phone numbers and employee numbers is a real problem.

**Suggested improvements**

```ts
export interface ParseCsvOptions {
  delimiter?: string;
  /** Convert to numbers/booleans. Default true (current behavior). false keeps every field a string. */
  inferTypes?: boolean;
  /** Representation of empty fields. Default 'null'. 'string' gives ''. */
  emptyAs?: 'null' | 'string';
  /** Turn "#N/A" etc. back into XlError. Default false. */
  errorLiterals?: boolean;
}
```

- **Always treat quoted fields as strings** (`"00123"` → `"00123"`). This also matches RFC 4180's intent.
- `sheetFromCsv(text, name, options)` passes options through, so `{ inferTypes: false }` can be chosen without changing defaults.
- Add a round-trip test.

```ts
const rows: ExcelValue[][] = [['00123', new XlError('#N/A'), null, true]];
assert.deepEqual(parseCsv(toCsv(rows), { errorLiterals: true }), rows);
```

- Document in the README: "CSV infers types by default. To keep IDs, use `inferTypes: false`."

---

### U26. `Sheet.set('Sheet1!A1', v)` silently stores under a different key [Medium]

**Evidence**
- `Sheet.set` just does `normalizeRef` and stores (`src/sheet.ts:88-90`).
- `normalizeRef` only strips `$` and uppercases; it does not treat `!` specially (`src/sheet.ts:33-45`).
- Execution result: `s.set('Sheet1!A1', 5); s.get('A1')` → `null`, `cellEntries()` → `[['SHEET1!A1', 5]]`.

`getRange` and the evaluator look up `A1`-form keys, so the stored value is never seen again. It does not even error.

**Suggested improvements**

Reject sheet-qualified references in `Sheet` methods.

```ts
function assertCellRef(ref: string): string {
  if (ref.includes('!')) {
    throw new XlCompatError('E_REF', `Sheet names cannot be specified on a Sheet: ${ref}`, {
      hint: 'Select the sheet first, e.g. workbook.getSheet("Sheet1").set("A1", v).',
    });
  }
  return normalizeRef(ref);
}
```

Also add Excel's limits (column XFD = 16383, row 1048576) to `parseRef` (`src/sheet.ts:48-57` currently only checks `row < 1`).

---

### U27. Locale is process-wide mutable state [Medium]

**Evidence**
- `let current: Locale`, which `setLocale` overwrites (`src/locale.ts:13-17`).
- `DOLLAR` reads it via `currencySymbol()` (`src/functions/text2.ts:274-283`).
- `INFO("recalc")` also changes with the locale (`src/functions/ref.ts:200-206`. Execution result: ja-JP → the localized Japanese word for "Automatic", en-US → `Automatic`).
- The CLI applies `--locale` globally (`bin/xlcompat.ts:1017-1025`).

When a server handles several requests at once, one request's `ja-JP` overwrites another's `en-US`. `formatValue` does not consult the locale, so how much the locale matters also differs per function.

**Suggested improvements**

- Allow the locale to be passed as an argument.

```ts
export interface EvalOptions {
  locale?: Locale;
}
export function recalc(formula: string, sheet = new Sheet(), functions = FUNCTIONS, options: EvalOptions = {}): ExcelValue;
export function formatValue(value: ExcelValue, formatCode = 'General', options: { locale?: Locale } = {}): string;
```

- Keep the global `setLocale` for the CLI, mark it `@deprecated` and note that it "affects the whole process". Provide an `AsyncLocalStorage` implementation for servers.
- Put a table in docs of which functions depend on locale (DOLLAR, INFO, YEN, JIS etc.).

---

### U28. `recalcWorkbook` returns only an error count [Medium]

**Evidence**
- `recalcWorkbook(workbook, functions?): { errors: number }` (`src/index.ts:102-104`).
- `WorkbookEvaluator.recalcAll(): { errors: number }` (`src/evaluator.ts:617`).

The only way to know which cell produced which error is to walk the workbook after the values were written back. Error details (where `#DIV/0!` is) are the information most wanted for debugging.

**Suggested improvements**

```ts
export interface RecalcIssue {
  sheet: string;
  ref: string;
  error: XlError;
  formula: string;
}
export interface RecalcReport {
  errorCount: number;
  errors: RecalcIssue[];
  /** Cells whose evaluation was aborted due to circular references */
  circular: string[][];
  elapsedMs: number;
}
export function recalcWorkbook(workbook: Workbook, functions = FUNCTIONS): RecalcReport;
```

Since it is 0.x, either change `{ errors: number }` to `{ errorCount, errors }` or add `recalcWorkbookDetailed` and deprecate the old API.

---

### U29. Huge ranges are silently treated as empty arrays [Low]

**Evidence**
- `expandRange` returns `[]` for ranges over 100,000 cells (`src/deps.ts:99-101`).
- `getRange` has no limit and loops over every cell when given `A1:XFD1048576` (`src/sheet.ts:210-224`).

The dependency-graph side errs on the safe side, but `[]` means the same as "no references", so dependencies are silently missing. The `getRange` side can exhaust memory.

**Suggested improvements**

- Make `expandRange` keep the range as a symbolic dependency (a `range` node) instead of an empty array, or return `#NUM!` / a warning.
- Add a limit and range truncation to `getRange`.

```ts
getRange(from: string, to: string, options: { maxCells?: number } = {}): ExcelValue[][] {
  const max = options.maxCells ?? 1_000_000;
  // if exceeded, throw or return a partial range
}
```

- Add an index-based API such as `Sheet.getCell(col, row)` to avoid the string-building cost of range reads (same point as docs/code-audit.md:186).

---

## 9. Other

### U30. Streaming API is asymmetric [Low]

**Evidence**
- Reading is only the `readXlsxStream(path, onCell)` callback (`src/xlsx-stream.ts:392`). There is neither a `Buffer` version nor an `AsyncIterable` version.
- Writing is the `XlsxStreamWriter` class (`src/xlsx-stream-writer.ts:348`). It takes `writeRow(rowIndex, {col, value, formula}[])` and cannot specify formats or styles.
- The normal `writeXlsx` can write styles, charts and pivots too (`src/xlsx-writer.ts:1433`).

**Suggested improvements**

```ts
export function readXlsxStreamBuffer(buf: Buffer, onCell: (cell: StreamCell) => void): void;
export async function* readXlsxStreamAsync(path: string): AsyncGenerator<StreamCell>;

// XlsxStreamWriter
writeRow(row: number, cells: { col: number; value: ExcelValue; formula?: string; format?: string; style?: CellStyle }[]): void;
writeSheet(name: string): void;
```

Document the limitations (single sheet only, no styles) in docs.

---

### U31. Package metadata is still publishing placeholders [Low]

**Evidence**
- `author` is empty (`package.json:15`).
- `repository` / `bugs` / `homepage` are `github.com/example/xlcompat` (`package.json:16-23`). `PUBLISHING.md:58` also says "update to match the real repository".
- There is no `CHANGELOG.md`.
- `sideEffects` is unspecified.

**Suggested improvements**

- Fill in the real repository URL and author.
- Add `CHANGELOG.md` in Keep a Changelog format.
- Consider `"sideEffects": false` (if function registration has no side effects).

---

### U32. The README is Japanese-only, inconsistent in tone with the (English) package description [Low]

**Status: Updated (2026-12-21).** The README is now in English.

**Evidence**
- The description at `package.json:4` is English.
- `README.md` is Japanese-only.
- `docs/*.md` are all Japanese too.
- Error messages are mostly English (`src/sheet.ts:50`, `src/xlsx.ts:39`).

If it is published to npm as OSS, the README is the first contact point for English speakers.

**Suggested improvements**

- Make `README.md` the shortest English version and put the detailed Japanese in `README.ja.md` (or the reverse).
- In either language, put install, examples, CLI and requirements in the first 30 lines.
- Document the error-message policy (English + code / CLI in Japanese) in docs.

---

## 10. Commands used for verification (reproducible)

```sh
# function count and export count
node --input-type=module -e "import('./src/index.ts').then(m=>console.log(m.FUNCTIONS.size, Object.keys(m).length))"

# array collapse
node --input-type=module -e "import('./src/index.ts').then(m=>console.log(JSON.stringify(m.recalc('=SEQUENCE(3,2)'))))"

# CSV type conversion and round-trip
node --input-type=module -e "import('./src/index.ts').then(m=>{console.log(JSON.stringify(m.parseCsv('id,val\n00123,TRUE'))); console.log(JSON.stringify(m.toCsv([[new m.XlError('#N/A'), null]])))})"

# sheet-qualified reference
node --input-type=module -e "import('./src/index.ts').then(m=>{const s=new m.Sheet(); s.set('Sheet1!A1',5); console.log(s.get('A1'), JSON.stringify(s.cellEntries()))})"

# CLI
node bin/xlcompat.ts --help
node bin/xlcompat.ts recalc --help
node bin/xlcompat.ts --version
node bin/xlcompat.ts eval "=SEQUENCE(2)" --json
node bin/xlcompat.ts eval "=SEQUENCE(2)" --array
node bin/xlcompat.ts eval "=1+1" --outt foo
node bin/xlcompat.ts functions | head -1
node bin/xlcompat.ts --locale ja-JP eval '=DOLLAR(1234.5,2)'
node bin/xlcompat.ts --locale en-US eval '=DOLLAR(1234.5,2)'
```

---

## 11. Top 10 things to implement soon

Priority = "how much users get stuck first" × "how small the fix is". 1–4 are within half a day; 5–10 are on the order of days.

| # | ID | Item | Severity | Why first | Estimate |
|---|---|---|---|---|---|
| 1 | U02 | Add install, Node requirement, 5-minute tutorial and CLI examples to the README | High | The biggest reason people leave in the first 5 minutes. The code already works, so it is only adding text | 2 hours |
| 2 | U01 | Fix the contradictions in function count, format support and test count in the README | High | Contradicts itself within the same document, which damages trust. The fix takes minutes | 30 min |
| 3 | U11 | Export `FunctionImpl` / `ArgValue` / `EvalContext` / `*Options` / `ERR` / `isError` | High | One line of re-exports unlocks custom functions and typing | 30 min |
| 4 | U22 | Handle stdout EPIPE (no crash on pipes) | Medium | The ordinary use of piping `functions` into `head` yields a stack trace. Fixed in 3 lines | 15 min |
| 5 | U12 | Add `recalcArray` and document `recalc`'s "top-left only" | High | Array-formula results silently disappear. Implementable with the existing `evaluate` | 2 hours |
| 6 | U21 | Per-command `--help`, `--version`, erroring on unknown options | Medium | Basic CLI practice. The missing USAGE entries (read/inspect) get fixed at the same time | half a day |
| 7 | U19 | Implement `--json` in all commands (or explicit errors) and unify the envelope | High | Machine-readable output is a prerequisite for automation. Silently ignoring is the worst | 1–2 days |
| 8 | U25 | Add `inferTypes` / `emptyAs` / `errorLiterals` to CSV and treat quoted values as strings | High | Real damage: IDs with leading zeros break. Add round-trip tests too | 1 day |
| 9 | U03 | Create `docs/api.md` and make it generatable with typedoc | High | There are no descriptions for 88 exports. Do it together with `@example` JSDoc | 2 days |
| 10 | U15 | Introduce `XlCompatError` (code, hint, context) and unify CLI error display | Medium | Mixed-language, low-information errors slow down every user's debugging | 2–3 days |

**Runners-up (small and immediately effective)**: U13 (build `dist/` + `.d.ts`), U05 (aliases for `sheetTo*`), U06 (document the null/undefined convention), U08 (preserve name casing), U26 (reject sheet-qualified refs).

**High-severity items deliberately postponed**: U04 (unify read results) affects backward compatibility, so it is safer to first add the alias API (`readWorkbook`) and `warnings`, mark the old `XlsxWorkbook` fields `@deprecated`, and delete them later.
