## Donations

If xlcompat is useful to you, donations are very much appreciated:

| Chain | Address |
|---|---|
| Bitcoin | `bc1qs56jyjtx96z0l4unwdsrxcghg3hvzey0804am2` |
| Solana | `GGLLdVL4KzRC4VHqB7Pz6tnuP3RKcEB5fB6PPYPhUTkN` |
| Ethereum / EVM | `0xEbFEa34D23F5379B43BcFf98d48300fE38b30Be1` |

# xlcompat

[![npm version](https://img.shields.io/npm/v/xlcompat.svg)](https://www.npmjs.com/package/xlcompat)
[![CI](https://github.com/momomomotekito-byte/xlcompat/actions/workflows/ci.yml/badge.svg)](https://github.com/momomomotekito-byte/xlcompat/actions/workflows/ci.yml)
[![License: Apache-2.0](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)
[![Node](https://img.shields.io/badge/node-%3E%3D22.6-brightgreen.svg)](https://nodejs.org)

A headless spreadsheet library that evaluates Excel formulas **the way Excel does** - no UI, built for server-side use and the command line.
It reads and writes `.xlsx` / `.xlsm` / `.xlsb` / `.xls` / `.ods` / `.csv`, and handles multiple sheets, named ranges, dynamic arrays, pivots, charts and encryption with **zero external dependencies**.

- **466 functions** (an Excel-compatible function engine)
- **1276 tests**
- Excel compatibility: **1410/1410 = 100%** on the main oracle datasets

## Table of contents

- [Why xlcompat](#why-xlcompat)
- [Requirements](#requirements)
- [Install](#install)
- [Quick start](#quick-start)
- [API reference](#api-reference)
  - [Core](#core) | [Reading](#reading) | [Writing](#writing) | [Exports](#exports) | [Formatting](#formatting)
  - [Analysis](#analysis) | [Pivot, chart, table](#pivot-chart-table) | [Styles and sheet extras](#styles-and-sheet-extras)
  - [Security](#security) | [What-If](#what-if) | [Locale](#locale) | [Misc](#misc) | [Types](#types)
- [CLI reference](#cli-reference)
- [Supported formats](#supported-formats)
- [Features](#features)
- [Function reference](#function-reference)
- [Multi-language bindings](#multi-language-bindings)
- [How it is verified](#how-it-is-verified)
- [Comparison with commercial tools](#comparison-with-commercial-tools)
- [Limitations](#limitations)
- [License](#license)
- [Contributing](#contributing)
- [Donations](#donations)

## Why xlcompat

| | |
|---|---|
| Excel-accurate calculation | The engine is verified against real Excel output on thousands of cases, not just hand-written unit tests. |
| Everything in one library | Calculation, file formats, formatting, objects (charts, pivots, images, shapes) and security in a single package - not one library for parsing and another for computing. |
| Zero runtime dependencies | Nothing to install beyond Node.js itself. |
| Predictable API | Small, typed surface: `recalc`, `readXlsx`, `writeXlsx`, `formatValue`, and friends. |

## Requirements

- **Node.js 22.6 or newer** (xlcompat ships TypeScript and runs it natively via Node's type stripping).
- No other runtime dependencies.

## Install

```bash
npm install xlcompat
```

Or use the CLI directly from a checkout:

```bash
node bin/xlcompat.ts --help
```

## Quick start

Evaluate a formula:

```ts
import { recalc, Sheet } from 'xlcompat';

const s = new Sheet();
s.set('A1', 1);
s.set('A2', 2);
s.set('A3', 3);

recalc('=SUM(A1:A3)', s);       // 6
recalc('=AVERAGE(A1:A3)*2', s); // 4
```

Read, recalculate and write a workbook:

```ts
import { readXlsx, WorkbookEvaluator, FUNCTIONS, writeXlsx } from 'xlcompat';

const { workbook } = readXlsx('book.xlsx');

const ev = new WorkbookEvaluator(workbook, FUNCTIONS);
ev.recalcAll();
console.log(ev.getValue('Sheet1', 'B5'));

writeXlsx(workbook, 'out.xlsx');
```

Work with arrays:

```ts
import { recalcArray } from 'xlcompat';

recalcArray('=SEQUENCE(2,3)'); // [[1,2,3],[4,5,6]]
// recalc() returns only the top-left value.
```

Use the CLI:

```bash
xlcompat eval "=SUM(A1:A2)" --file book.xlsx
xlcompat convert in.xlsx out.csv
xlcompat recalc book.xlsx --out recalculated.xlsx
```

## API reference

Every name below is exported from the package root:

```ts
import { recalc, readXlsx, writeXlsx } from 'xlcompat';
```

The examples assume this prelude unless stated otherwise:

```ts
import { Sheet, Workbook, FUNCTIONS, writeXlsxBuffer, writeXlsBuffer, writeXlsbBuffer, writeOdsBuffer } from 'xlcompat';

const s = new Sheet('Sheet1');
s.set('A1', 10);
s.set('A2', 20);
s.setFormula('A3', '=A1+A2');

const wb = new Workbook();
const sh = wb.addSheet('Sheet1');
sh.set('A1', 1);
sh.set('A2', 2);
sh.setFormula('A3', '=A1+A2');
wb.setName('Total', 'Sheet1!A3');

const cells = [
  { sheet: 'Sheet1', ref: 'A1', formula: '=1' },
  { sheet: 'Sheet1', ref: 'B1', formula: '=A1+1' },
];

const buf = writeXlsxBuffer(wb);
```

File-based examples use a real workbook such as `book.xlsx`; replace the name with your own file.

### Core

#### `ERR`

Error factory object with `NULL()`, `DIV0()`, `VALUE()`, `REF()`, `NAME()`, `NUM()` and `NA()`, each returning a fresh `XlError`.

```ts
ERR.DIV0().code; // '#DIV/0!'
```

#### `FUNCTIONS`

`ReadonlyMap<string, FunctionImpl>` containing every implemented function (466 of them).

```ts
FUNCTIONS.has('SUM'); // true
FUNCTIONS.size;       // 466
```

#### `Sheet`

A set of cells with a name (default `Sheet1`). Values, formulas, number formats, fonts, fills, borders, alignment, merges, column widths, row heights, hidden state, freeze panes, tab color, comments, hyperlinks, conditional formats and data validations live on a sheet.

```ts
const s = new Sheet('Sheet1');
s.set('A1', 10);
s.set('A2', 20);
s.setFormula('A3', '=A1+A2');
s.get('A1');          // 10
s.getFormula('A3');   // '=A1+A2'
s.getRange('A1', 'A2'); // [[10], [20]]
```

**Sheet methods (58)**

| Method | Signature | Description |
| --- | --- | --- |
| `set` | `set(ref: string, value: ExcelValue): void` | Set a cell value. |
| `setFormula` | `setFormula(ref: string, formula: string): void` | Set a cell formula (e.g. `=SUM(A1:A2)`). |
| `getFormula` | `getFormula(ref: string): string \| undefined` | Get a cell formula, if any. |
| `formulaEntries` | `formulaEntries(): [string, string][]` | List every formula as `[ref, formula]`. |
| `setFormat` | `setFormat(ref: string, formatCode: string): void` | Set a cell number format code (e.g. `#,##0.00`). |
| `getFormat` | `getFormat(ref: string): string \| undefined` | Get a cell number format code. |
| `formatEntries` | `formatEntries(): [string, string][]` | List every number format as `[ref, code]`. |
| `setFont` | `setFont(ref: string, font: CellFont): void` | Set a cell font. |
| `getFont` | `getFont(ref: string): CellFont \| undefined` | Get a cell font (copy). |
| `fontEntries` | `fontEntries(): [string, CellFont][]` | List every cell font. |
| `setRichText` | `setRichText(ref: string, runs: RichTextRun[]): void` | Set in-cell rich text runs. |
| `getRichText` | `getRichText(ref: string): RichTextRun[] \| undefined` | Get rich text runs (copy). |
| `richTextEntries` | `richTextEntries(): [string, RichTextRun[]][]` | List every rich text cell. |
| `setFill` | `setFill(ref: string, fill: CellFill): void` | Set a cell fill. |
| `getFill` | `getFill(ref: string): CellFill \| undefined` | Get a cell fill (copy). |
| `fillEntries` | `fillEntries(): [string, CellFill][]` | List every cell fill. |
| `setAlignment` | `setAlignment(ref: string, alignment: CellAlignment): void` | Set a cell alignment. |
| `getAlignment` | `getAlignment(ref: string): CellAlignment \| undefined` | Get a cell alignment (copy). |
| `alignmentEntries` | `alignmentEntries(): [string, CellAlignment][]` | List every alignment. |
| `setBorder` | `setBorder(ref: string, border: CellBorder): void` | Set cell borders (`"thin:FF0000"` per edge). |
| `getBorder` | `getBorder(ref: string): CellBorder \| undefined` | Get cell borders (copy). |
| `borderEntries` | `borderEntries(): [string, CellBorder][]` | List every border. |
| `setColumnWidth` | `setColumnWidth(col: number, width: number): void` | Set a column width (0-based column). |
| `getColumnWidth` | `getColumnWidth(col: number): number \| undefined` | Get a column width. |
| `columnWidthEntries` | `columnWidthEntries(): [number, number][]` | List every column width. |
| `setColumnHidden` | `setColumnHidden(col: number, hidden: boolean): void` | Show or hide a column. |
| `isColumnHidden` | `isColumnHidden(col: number): boolean` | Whether a column is hidden. |
| `hiddenColumnEntries` | `hiddenColumnEntries(): number[]` | List hidden columns in ascending order. |
| `autofitColumns` | `autofitColumns(options?: { min?: number; max?: number }): void` | Set column widths from the longest cell text. |
| `setRowHeight` | `setRowHeight(row: number, height: number): void` | Set a row height (0-based row). |
| `getRowHeight` | `getRowHeight(row: number): number \| undefined` | Get a row height. |
| `rowHeightEntries` | `rowHeightEntries(): [number, number][]` | List every row height. |
| `setRowHidden` | `setRowHidden(row: number, hidden: boolean): void` | Show or hide a row. |
| `isRowHidden` | `isRowHidden(row: number): boolean` | Whether a row is hidden. |
| `hiddenRowEntries` | `hiddenRowEntries(): number[]` | List hidden rows in ascending order. |
| `setRowOutlineLevel` | `setRowOutlineLevel(row: number, level: number): void` | Set a row outline level (0 removes it, maximum 7). |
| `getRowOutlineLevel` | `getRowOutlineLevel(row: number): number` | Get a row outline level (0 when unset). |
| `rowOutlineEntries` | `rowOutlineEntries(): [number, number][]` | List rows that have an outline level. |
| `addMergedRange` | `addMergedRange(from: string, to: string): void` | Merge a cell range (e.g. `A1:B2`). |
| `cellEntries` | `cellEntries(): [string, ExcelValue][]` | List every cell value. |
| `get` | `get(ref: string): ExcelValue` | Get a cell value (`null` when empty). |
| `addComment` | `addComment(comment: CellComment): void` | Add a cell comment. |
| `addHyperlink` | `addHyperlink(link: Hyperlink): void` | Add a hyperlink. |
| `addConditionalFormat` | `addConditionalFormat(rule: ConditionalFormatRule): void` | Add a conditional format rule. |
| `addDataValidation` | `addDataValidation(def: DataValidationDef): void` | Add a data validation rule. |
| `setProtection` | `setProtection(def: ProtectionDef): void` | Set sheet protection. |
| `setTabColor` | `setTabColor(color: string): void` | Set the tab color (`RRGGBB`, `#` optional). |
| `getTabColor` | `getTabColor(): string \| undefined` | Get the tab color. |
| `setHidden` | `setHidden(hidden: boolean): void` | Show or hide the sheet. |
| `isHidden` | `isHidden(): boolean` | Whether the sheet is hidden. |
| `setFreezePanes` | `setFreezePanes(ref: string): void` | Freeze panes at a cell (`B2` freezes column A and row 1). |
| `getFreezePanes` | `getFreezePanes(): string \| undefined` | Get the freeze-panes cell. |
| `setPageSetup` | `setPageSetup(setup: PageSetup): void` | Merge page setup options. |
| `getPageSetup` | `getPageSetup(): PageSetup` | Get the page setup (copy). |
| `setAutoFilter` | `setAutoFilter(range: string \| undefined): void` | Set the autofilter range; `undefined` clears it. |
| `getAutoFilter` | `getAutoFilter(): string \| undefined` | Get the autofilter range. |
| `sortRange` | `sortRange(range: string, sortColumn: number, order: 'asc' \| 'desc'): void` | Sort the rows of a range by one column (0-based within the range). |
| `getRange` | `getRange(from: string, to: string): ExcelValue[][]` | Read a rectangular range as a row-major 2D array. |

**Sheet getters (6)**

| Getter | Signature | Description |
| --- | --- | --- |
| `mergedRanges` | `get mergedRanges(): string[]` | Merged ranges in `A1:B2` form (copy). |
| `comments` | `get comments(): CellComment[]` | Added comments (copy). |
| `hyperlinks` | `get hyperlinks(): Hyperlink[]` | Added hyperlinks (copy). |
| `conditionalFormats` | `get conditionalFormats(): ConditionalFormatRule[]` | Added conditional formats (copy). |
| `dataValidations` | `get dataValidations(): DataValidationDef[]` | Added data validations (copy). |
| `protection` | `get protection(): ProtectionDef \| undefined` | Sheet protection, if set. |

Cell styling:

```ts
s.setFont('A1', { bold: true, color: 'FF0000' });
s.setFill('A1', { color: 'FFFF00' });
s.setAlignment('A1', { horizontal: 'center', vertical: 'middle', wrapText: true });
s.setBorder('A1', { top: 'thin:000000', bottom: 'thin:000000' });
```

Layout and ranges:

```ts
s.addMergedRange('A1', 'B1');
s.setColumnWidth(0, 20);
s.setFreezePanes('B2');
s.autofitColumns({ min: 8, max: 40 });
s.sortRange('A1:B2', 1, 'desc');
```

Comments, links, validation and conditional formats:

```ts
s.addComment({ ref: 'A1', author: 'me', text: 'note' });
s.addHyperlink({ ref: 'A1', target: 'https://example.com' });
s.addDataValidation({ sqref: 'A1:A5', type: 'list', formula1: '"Yes,No"' });
s.addConditionalFormat({ sqref: 'A1:A5', type: 'cellIs', operator: 'greaterThan', formulas: ['5'], priority: 1 });
```

#### `Workbook`

Holds multiple sheets, named ranges, external values, document properties, a theme, the `date1904` flag, and chart / pivot / table / image / shape definitions.

```ts
const wb = new Workbook();
const sh = wb.addSheet('Sheet1');
wb.setName('Total', 'Sheet1!A3');
wb.sheetNames(); // ['Sheet1']
```

**Workbook methods (23)**

| Method | Signature | Description |
| --- | --- | --- |
| `addSheet` | `addSheet(name: string): Sheet` | Create and add a sheet. |
| `addExistingSheet` | `addExistingSheet(sheet: Sheet): void` | Add an existing `Sheet` instance. |
| `getSheet` | `getSheet(name: string): Sheet \| undefined` | Find a sheet by name (case-insensitive). |
| `hasSheet` | `hasSheet(name: string): boolean` | Whether a sheet name exists. |
| `sheetNames` | `sheetNames(): string[]` | List sheet names in order. |
| `setActiveSheet` | `setActiveSheet(name: string): void` | Set the active sheet tab. |
| `setProperties` | `setProperties(props: DocumentProperties): void` | Set document metadata. |
| `getProperties` | `getProperties(): DocumentProperties` | Get document metadata (copy). |
| `setTheme` | `setTheme(xml: string \| undefined): void` | Set raw theme XML; `undefined` clears it. |
| `getTheme` | `getTheme(): string \| undefined` | Get the theme XML. |
| `setName` | `setName(name: string, ref: string): void` | Define a named range. |
| `getName` | `getName(name: string): string \| undefined` | Get a named range. |
| `nameEntries` | `nameEntries(): [string, string][]` | List every named range. |
| `setExternalValue` | `setExternalValue(book: string, sheet: string, ref: string, value: ExcelValue): void` | Register a value for an external reference. |
| `getExternalValue` | `getExternalValue(book: string, sheet: string \| undefined, ref: string): ExcelValue \| undefined` | Resolve an external reference value. |
| `addTable` | `addTable(def: TableDefinition): void` | Add a table (ListObject). |
| `getTable` | `getTable(name: string): TableDefinition \| undefined` | Find a table by name. |
| `addChart` | `addChart(def: ChartDefinition): void` | Add a chart definition. |
| `addPivot` | `addPivot(def: PivotDefinition): void` | Add a pivot table definition. |
| `addImage` | `addImage(image: WorkbookImage): void` | Embed an image. |
| `addImageFromFile` | `addImageFromFile(path: string, anchor: ImageAnchor, sheet?: string): void` | Embed an image file (`.png` / `.jpg` / `.jpeg` / `.gif`). |
| `addShape` | `addShape(shape: WorkbookShape): void` | Add a shape (rectangle with text). |
| `setVbaProject` | `setVbaProject(data: Buffer \| undefined): void` | Attach a VBA project (writes `.xlsm`); `undefined` clears it. |

**Workbook getters (8)**

| Getter | Signature | Description |
| --- | --- | --- |
| `activeSheet` | `get activeSheet(): Sheet \| undefined` | The active sheet object. |
| `activeSheetName` | `get activeSheetName(): string \| undefined` | The active sheet name (first sheet by default). |
| `tables` | `get tables(): TableDefinition[]` | Added tables (copy). |
| `charts` | `get charts(): ChartDefinition[]` | Added charts (copy). |
| `pivots` | `get pivots(): PivotDefinition[]` | Added pivots (copy). |
| `images` | `get images(): WorkbookImage[]` | Added images (copy). |
| `shapes` | `get shapes(): WorkbookShape[]` | Added shapes (copy). |
| `vbaProject` | `get vbaProject(): Buffer \| undefined` | Attached VBA project (copy). |

Embedded objects and book settings:

```ts
wb.addChart({ type: 'column', title: 'Sales', series: [{ nameRef: 'Sheet1!B1', categoryRef: 'Sheet1!A2:A3', valueRef: 'Sheet1!B2:B3' }] });
wb.addTable({ name: 'Sales', displayName: 'Sales', ref: 'A1:B2', headerRowCount: 1, totalsRowCount: 0, columns: ['Region', 'Amount'], sheet: 'Sheet1' });
wb.addImage({ data: Buffer.from([0x89, 0x50, 0x4e, 0x47]), extension: 'png', anchor: { fromCol: 0, fromRow: 0, toCol: 2, toRow: 5 } });
wb.addShape({ text: 'Hello', anchor: { fromCol: 0, fromRow: 0, toCol: 2, toRow: 2 }, fillColor: '#FFFF00' });
wb.addPivot({ fields: [{ sourceIndex: 0, name: 'Region', area: 'row' }, { sourceIndex: 1, name: 'Amount', area: 'data', function: 'sum' }] });
wb.setProperties({ title: 'Report', creator: 'xlcompat' });
wb.setActiveSheet('Sheet1');
```

#### `WorkbookEvaluator`

Recalculates a workbook and detects circular references.

```ts
const ev = new WorkbookEvaluator(wb, FUNCTIONS);
ev.recalcAll();             // { errors: 0 }
ev.getValue('Sheet1', 'A3'); // 3
```

#### `XlError`

An Excel error value. It carries a `code` and stringifies to that code.

```ts
new XlError('#N/A').toString(); // '#N/A'
```

#### `isError`

Type guard that narrows an `ExcelValue` to `XlError`.

```ts
isError(ERR.NA()); // true
isError(1);        // false
```

#### `recalc`

Evaluate a formula and return the **top-left value**.

```ts
recalc('=A1+A2', s); // 30
```

#### `recalcArray`

Evaluate a formula and return the **raw result**, keeping ranges and arrays.

```ts
recalcArray('=SEQUENCE(2,2)', s); // [[1,2],[3,4]]
```

#### `recalcWorkbook`

Recalculate the whole workbook (including spills) and return the number of error cells.

```ts
recalcWorkbook(wb); // { errors: 0 }
```

### Reading

#### `readXlsx`

Read `.xlsx` / `.xlsm` into `{ workbook, sheet, formulas, styleIds, vbaProject? }`. `sheet` is the first sheet, `formulas` maps cell references on that sheet (`'A3'`) to formulas, and `styleIds` maps `'Sheet1!A1'`-style keys to style indices. For `.xlsm` files, `vbaProject` holds the VBA project binary when present.

```ts
const { workbook, sheet, formulas } = readXlsx('book.xlsx');
formulas.get('A3'); // '=A1+A2'
```

#### `readXlsxBuffer`

Same as `readXlsx`, from a `Buffer`.

```ts
const wb2 = readXlsxBuffer(buf).workbook;
```

#### `readXlsxStream`

Stream a large `.xlsx` cell by cell. Memory use is about 1/125 of a normal read. The callback receives `{ sheet, ref, value, formula }`; `formula` is `null` for non-formula cells.

```ts
readXlsxStream('book.xlsx', (cell) => {
  // called once per cell
});
```

#### Async file I/O

Promise-based wrappers around file I/O (backed by `node:fs/promises`): `readXlsxAsync`, `writeXlsxAsync`, `readXlsxStreamAsync`, `readCsvAsync`, `writeCsvAsync`. `readXlsxStreamAsync(path, onCell)` takes the same per-cell callback as `readXlsxStream`. The calculation engine itself is synchronous.

```ts
const { workbook } = await readXlsxAsync('book.xlsx');
await writeXlsxAsync(workbook, 'out.xlsx');
```

#### `readXls`

Read `.xls` (BIFF8) into `{ workbook, sheet, formulas }`.

```ts
const xls = readXls('book.xls');
```

#### `readXlsBuffer`

Same as `readXls`, from a `Buffer`.

```ts
const xls = readXlsBuffer(writeXlsBuffer(wb));
```

#### `readXlsb`

Read `.xlsb` into `{ workbook, sheet, formulas }`.

```ts
const xlsb = readXlsb('book.xlsb');
```

#### `readXlsbBuffer`

Same as `readXlsb`, from a `Buffer`.

```ts
const xlsb = readXlsbBuffer(writeXlsbBuffer(wb));
```

#### `readOds`

Read `.ods` into `{ workbook, sheet, formulas }`.

```ts
const ods = readOds('book.ods');
```

#### `readOdsBuffer`

Same as `readOds`, from a `Buffer`.

```ts
const ods = readOdsBuffer(writeOdsBuffer(wb));
```

#### `readStyledXlsx`

Read an `.xlsx` with per-cell style information. Returns `{ workbook, styleOf(sheet, ref) }`.

```ts
const styled = readStyledXlsx('book.xlsx');
styled.styleOf('Sheet1', 'A1'); // CellStyle | undefined
```

#### `readStyles`

Read and parse the whole `styles.xml` of an `.xlsx`. Returns `{ styles, byId }`.

```ts
const { styles, byId } = readStyles('book.xlsx');
styles.length; // number of cell formats
byId(0);       // CellStyle | undefined
```

#### `parseCsv`

Parse CSV text into a 2-D array. Options: `delimiter`, `inferTypes`, `emptyAs`, `errorLiterals`.

```ts
parseCsv('a,b\n1,2'); // [['a','b'],[1,2]]
parseCsv('a;1\nb;2', { delimiter: ';' }); // [['a',1],['b',2]]
```

#### `sheetFromCsv`

Build a `Sheet` (default name `Sheet1`) from CSV text. An optional name and the `parseCsv` options can be passed as the second and third arguments.

```ts
const csvSheet = sheetFromCsv('x,y\n1,2');
```

### Writing

#### `writeXlsx`

Write a workbook as `.xlsx` / `.xlsm`, including styles, charts, pivots, tables, images, shapes and comments.

```ts
writeXlsx(wb, 'out.xlsx');
```

#### `writeXlsxBuffer`

Write a workbook to an in-memory `Buffer`.

```ts
const xlsxBuf = writeXlsxBuffer(wb);
```

#### `writeXls`

Write `.xls` (BIFF8, with Ptg formula encoding).

```ts
writeXls(wb, 'out.xls');
```

#### `writeXlsBuffer`

Write `.xls` to a `Buffer`.

```ts
const xlsBuf = writeXlsBuffer(wb);
```

#### `writeXlsb`

Write `.xlsb`.

```ts
writeXlsb(wb, 'out.xlsb');
```

#### `writeXlsbBuffer`

Write `.xlsb` to a `Buffer`.

```ts
const xlsbBuf = writeXlsbBuffer(wb);
```

#### `writeOds`

Write `.ods` (formulas are converted to ODF syntax).

```ts
writeOds(wb, 'out.ods');
```

#### `writeOdsBuffer`

Write `.ods` to a `Buffer`.

```ts
const odsBuf = writeOdsBuffer(wb);
```

#### `XlsxStreamWriter`

Write many rows to an `.xlsx` without expanding them in memory. Row and column indices are 0-based.

```ts
const sw = new XlsxStreamWriter('big.xlsx', 'Data');
sw.writeRow(0, [{ col: 0, value: 'hello' }, { col: 1, value: 42 }]);
sw.writeRow(1, [{ col: 0, value: 43, formula: '=1+42' }]);
sw.close();
```

### Exports

#### `toHtml`

Render a workbook as a standalone HTML document. Options: `sheet` (limit to one sheet) and `table` (set to `false` for bare `<tr>`/`<td>` rows without the document wrapper).

```ts
toHtml(wb, { sheet: 'Sheet1' }).startsWith('<!DOCTYPE html>'); // true
```

#### `toJson`

Render a workbook as JSON, keyed by sheet and then by cell reference. Options: `sheet`, `pretty`.

```ts
toJson(wb); // '{"Sheet1":{"A1":1,"A2":2,"A3":3}}'
```

#### `toMarkdown`

Render a workbook as Markdown tables, one section per sheet. Options: `sheet`.

```ts
toMarkdown(wb); // '## Sheet1\n\n| 1 |\n| --- |\n| 2 |\n| 3 |'
```

#### `toTsv`

Render a workbook as tab-separated rows. Options: `sheet`.

```ts
toTsv(wb); // '1\r\n2\r\n3'
```

#### `toSpreadsheetML`

Render a workbook as Excel 2003 XML (SpreadsheetML).

```ts
toSpreadsheetML(wb).startsWith('<?xml version="1.0"?>'); // true
```

#### `toMhtml`

Render a workbook as MHTML (MIME HTML). Options: `sheet`.

```ts
toMhtml(wb).startsWith('MIME-Version: 1.0'); // true
```

#### `sheetToPdf`

Render a workbook as a PDF `Buffer` using an ASCII font. Options: `sheet`, `landscape`.

```ts
const pdf = sheetToPdf(wb);
```

#### `sheetToPdfJa`

Render a workbook as a PDF `Buffer` with an embedded Japanese font. Options: `sheet`, `fontPath`, `landscape`. If no Japanese font can be found, it falls back to the ASCII renderer.

```ts
const pdfJa = sheetToPdfJa(wb);
```

#### `sheetToXps`

Render a workbook as an XPS `Buffer`. Options: `sheet`, `landscape`.

```ts
const xps = sheetToXps(wb);
```

#### `toCsv`

Serialize a 2-D array as CSV. Options: `delimiter`, `eol`.

```ts
toCsv([[1, 2]], { delimiter: ';' }); // '1;2'
```

#### `sheetToCsv`

Serialize a range of one sheet as CSV. Options: `delimiter`, `eol` (same as `toCsv`).

```ts
sheetToCsv(sheetFromCsv('x,y\n1,2'), { from: 'A1', to: 'B2' }); // 'x,y\r\n1,2'
```

#### `escapeHtml`

Escape `&`, `<`, `>`, `"` and `'` for HTML output.

```ts
escapeHtml('<a & b>'); // '&lt;a &amp; b&gt;'
```

### Formatting

#### `formatValue`

Apply an Excel number format to a value and return the display string.

```ts
formatValue(1234.5, '#,##0.00');  // '1,234.50'
formatValue(0.5, '0%');           // '50%'
formatValue(45292, 'yyyy-mm-dd'); // '2024-01-01'
```

### Analysis

#### `buildDependencyGraph`

Build the precedent / dependent graph from formula cells (`{ sheet, ref, formula }[]`). The result has `precedents`, `dependents` and `allRefs` maps keyed by `Sheet1!A1`.

```ts
const graph = buildDependencyGraph(cells);
graph.precedents.get('Sheet1!B1'); // ['Sheet1!A1']
```

#### `findCircularReferences`

Find circular-reference groups as strongly connected components of a dependency graph.

```ts
findCircularReferences(buildDependencyGraph(cells)); // [] (no cycles in this example)
```

#### `extractRefs`

Extract every cell, range and name reference from a parsed AST. `defaultSheet` applies to unqualified references.

```ts
extractRefs(parseFormula('=Sheet2!A1+B2'), 'Sheet1');
// [{ kind: 'cell', sheet: 'Sheet2', ref: 'A1' }, { kind: 'cell', sheet: 'Sheet1', ref: 'B2' }]
```

#### `planRecalc`

Compute the calculation order, circular cells and volatile cells for a set of formula cells.

```ts
const plan = planRecalc(cells);
// { order: ['Sheet1!A1', 'Sheet1!B1'], circular: [], volatile: [] }
```

#### `dirtyCells`

Given a recalculation plan and the cells that changed, return the cells that must be recalculated, in order.

```ts
const plan = planRecalc(cells);
dirtyCells(plan, ['Sheet1!A1']); // ['Sheet1!B1']
```

### Pivot, chart, table

#### `computePivot`

Aggregate a 2-D data range by a pivot definition. Each field has `sourceIndex`, `name`, `area` (`row` / `column` / `page` / `data` / `hidden`) and, for data fields, `function` (`sum`, `count`, `counta`, `average`, `min`, `max`, `stdev`, `var`). Options: `grandTotals` (add total row/column) and `pageSelections` (filter page fields by name and value). Returns `{ header, rows }`.

```ts
const data = [['Region', 'Amount'], ['East', 100], ['West', 200], ['East', 50]];
const pv = computePivot(data, {
  fields: [
    { sourceIndex: 0, name: 'Region', area: 'row' },
    { sourceIndex: 1, name: 'Amount', area: 'data', function: 'sum' },
  ],
});
pv.header; // ['Region', 'Amount']
pv.rows;   // [['East', 150], ['West', 200]]
```

#### `parsePivotTable`

Parse a `pivotTableDefinition` XML part into a pivot definition, or `undefined` if the XML is not one.

```ts
const pivotXml = '<pivotTableDefinition name="Pivot1" dataCaption="Values"><pivotFields count="2"><pivotField axis="axisRow" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><dataFields count="1"><dataField name="Sum of Amount" fld="1" subtotal="sum"/></dataFields></pivotTableDefinition>';
parsePivotTable(pivotXml)?.fields.map((f) => f.area); // ['row', 'data']
```

#### `parseChart`

Parse a chart XML part into a `ChartDefinition`.

```ts
const chartXml = renderChart({
  type: 'column',
  title: 'T',
  series: [{ nameRef: 'Sheet1!$B$1', categoryRef: 'Sheet1!$A$2:$A$3', valueRef: 'Sheet1!$B$2:$B$3' }],
});
parseChart(chartXml).type; // 'column'
```

#### `renderChart`

Render a `ChartDefinition` back to chart XML.

```ts
renderChart({
  type: 'column',
  title: 'T',
  series: [{ nameRef: 'Sheet1!$B$1', categoryRef: 'Sheet1!$A$2:$A$3', valueRef: 'Sheet1!$B$2:$B$3' }],
}).startsWith('<?xml'); // true
```

#### `seriesFromRange`

Build a chart series from a sheet name, a name cell, a category range and a value range.

```ts
seriesFromRange('Sheet1', 'B1', 'A2:A3', 'B2:B3');
// { nameRef: 'Sheet1!B1', categoryRef: 'Sheet1!A2:A3', valueRef: 'Sheet1!B2:B3' }
```

#### `isValidTableName`

`true` when a name is a valid Excel table name (starts with a letter, then letters, digits or `_`).

```ts
isValidTableName('SalesTable'); // true
isValidTableName('1bad');       // false
```

#### `resolveTableSelection`

Resolve a structured-reference selector (the part inside the brackets, e.g. `Amount`, `[#All]`, `[Region]:[Amount]`) against a table definition. Returns `{ from, to }` or `undefined`.

```ts
const tableDef = {
  name: 'T', displayName: 'T', sheet: 'Sheet1', ref: 'A1:C3',
  headerRowCount: 1, totalsRowCount: 0, columns: ['Region', 'Product', 'Amount'],
};
resolveTableSelection(tableDef, 'Amount');  // { from: 'C2', to: 'C3' }
resolveTableSelection(tableDef, '[#All]');  // { from: 'A1', to: 'C3' }
```

### Styles and sheet extras

#### `parseStyles`

Parse `styles.xml` into `{ styles, byId }`. Each style exposes ids plus resolved font, fill, border and alignment details.

```ts
const stylesXml = '<styleSheet><numFmts count="1"><numFmt numFmtId="164" formatCode="0.00%"/></numFmts><fonts count="1"><font><b/><color rgb="FFFF0000"/></font></fonts><fills count="1"><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><cellXfs count="1"><xf numFmtId="164" fontId="0" fillId="0"/></cellXfs></styleSheet>';
const parsed = parseStyles(stylesXml);
parsed.styles.length;      // 1
parsed.byId(0)?.formatCode; // '0.00%'
```

#### `cellStyleId`

Read the style index from a cell's attributes (`s="..."`). Missing or invalid values return `0`.

```ts
cellStyleId({ s: '5' }); // 5
cellStyleId({});        // 0
```

#### `parseConditionalFormats`

Parse conditional-formatting rules from a sheet XML part.

```ts
const sheetXml = '<worksheet><conditionalFormatting sqref="A1:A10"><cfRule type="cellIs" operator="greaterThan" priority="1"><formula>5</formula></cfRule></conditionalFormatting></worksheet>';
parseConditionalFormats(sheetXml)[0].formulas; // ['5']
```

#### `parseDataValidations`

Parse data-validation rules from a sheet XML part.

```ts
const sheetXml = '<worksheet><dataValidations><dataValidation type="list" sqref="B1" allowBlank="1"><formula1>"a,b"</formula1></dataValidation></dataValidations></worksheet>';
parseDataValidations(sheetXml)[0].allowBlank; // true
```

#### `parseSheetProtection`

Parse the `sheetProtection` element of a sheet XML part.

```ts
const sheetXml = '<worksheet><sheetProtection sheet="1" password="ABCD"/></worksheet>';
parseSheetProtection(sheetXml); // { protected: true, passwordHash: 'ABCD', sheet: true }
```

#### `renderCommentsXml`

Generate the comments XML part from `CellComment[]` (`{ ref, author, text }`), with an optional legacy drawing relationship id.

```ts
renderCommentsXml([{ ref: 'A1', author: 'me', text: 'hi' }]);
```

#### `renderHyperlinksXml`

Generate the `<hyperlinks>` element from `Hyperlink[]` (`{ ref, target, display? }`).

```ts
renderHyperlinksXml([{ ref: 'A1', target: 'https://example.com' }]);
// '<hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks>'
```

#### `renderHyperlinksRels`

Generate the matching relationships for external hyperlinks.

```ts
renderHyperlinksRels([{ ref: 'A1', target: 'https://example.com' }]);
```

#### `renderConditionalFormattingXml`

Generate conditional-formatting XML from rules (`{ sqref, type, operator?, formulas, priority, dxfId? }`).

```ts
renderConditionalFormattingXml([
  { sqref: 'A1', type: 'cellIs', operator: 'greaterThan', formulas: ['5'], priority: 1 },
]);
```

#### `renderDataValidationsXml`

Generate data-validation XML from definitions (`{ sqref, type, operator?, formula1?, formula2?, allowBlank?, error?, prompt? }`).

```ts
renderDataValidationsXml([{ sqref: 'B1', type: 'list', formula1: '"a,b"' }]);
```

#### `renderSheetProtectionXml`

Generate the `sheetProtection` element from `{ sheet?, passwordHash? }`.

```ts
renderSheetProtectionXml({ sheet: true, passwordHash: 'ABCD' });
// '<sheetProtection sheet="1" password="ABCD"/>'
```

### Security

#### `encryptXlsx`

Encrypt an `.xlsx` package with a password using Office Agile Encryption (AES-256). Returns a `Buffer`.

```ts
const encrypted = encryptXlsx(buf, 'secret');
```

#### `decryptXlsx`

Decrypt a password-protected Office package back to the plain `.xlsx` `Buffer`.

```ts
const plain = decryptXlsx(encryptXlsx(buf, 'secret'), 'secret');
```

#### `isEncrypted`

`true` when a `Buffer` looks like an encrypted Office file.

```ts
isEncrypted(encryptXlsx(buf, 'secret')); // true
isEncrypted(buf);                       // false
```

#### `signXlsx`

Digitally sign an `.xlsx` package (XMLDSig) with a private key and certificate, both as PEM strings. Returns the signed package.

```ts
import { readFileSync } from 'node:fs';

// private.pem and cert.pem hold the PEM key and certificate.
const signed = signXlsx(buf, readFileSync('private.pem', 'utf8'), readFileSync('cert.pem', 'utf8'));
```

#### `verifyXlsxSignature`

Verify a signed package against a public key PEM. Returns a boolean.

```ts
import { readFileSync } from 'node:fs';

const signed = signXlsx(buf, readFileSync('private.pem', 'utf8'), readFileSync('cert.pem', 'utf8'));
verifyXlsxSignature(signed, readFileSync('public.pem', 'utf8')); // true
```

### What-If

#### `whatIf`

One-variable What-If data table. For each value, substitute it into `inputCell`, recalculate `formulaCell`, and return the results. The input cell is left holding the last value.

```ts
whatIf(wb, { sheet: 'Sheet1', ref: 'A3' }, { sheet: 'Sheet1', ref: 'A1' }, [10, 20, 30], FUNCTIONS);
// [12, 22, 32]
```

#### `whatIf2D`

Two-variable What-If data table. Row values go into `rowInput`, column values into `colInput`, and the result is a 2-D array. The input cells are left holding their last values.

```ts
whatIf2D(wb, { sheet: 'Sheet1', ref: 'A3' }, { sheet: 'Sheet1', ref: 'A1' }, [10, 20], { sheet: 'Sheet1', ref: 'A2' }, [1, 2], FUNCTIONS);
// [[11, 12], [21, 22]]
```

### Locale

#### `setLocale`

Switch the display locale: `en-US` or `ja-JP`. It affects locale-dependent functions and formatting.

```ts
setLocale('ja-JP');
```

#### `getLocale`

Return the current locale.

```ts
getLocale(); // 'en-US' by default
```

### Misc

#### `evaluate`

Evaluate a parsed AST against an evaluation context. Returns the raw `ArgValue` (scalars, ranges or arrays preserved).

```ts
evaluate(parseFormula('=1+2'), { sheet: new Sheet(), functions: FUNCTIONS }); // 3
```

#### `parseFormula`

Parse a formula string into an AST `Node`.

```ts
parseFormula('=SUM(A1:A2)*2').kind; // 'binary'
```

#### `serializeFormula`

Serialize an AST back to a formula body (without the leading `=`).

```ts
serializeFormula(parseFormula('=SUM(A1:A2)*2')); // 'SUM(A1:A2)*2'
```

#### `tokenize`

Split a formula into tokens (`{ type, value, pos }[]`, ending with an `eof` token).

```ts
tokenize('=1+2').map((t) => t.type); // ['op','number','op','number','eof']
```

#### `excelFormulaToOdf`

Convert an Excel formula to OpenFormula (ODF) syntax.

```ts
excelFormulaToOdf('=SUM(A1:A2)'); // 'of:=SUM([.A1:A2])'
```

#### `encodePtgs`

Encode an AST as BIFF8 Ptg tokens (used by the `.xls` writer). Returns a `Buffer`, or `null` for unsupported nodes. `decodePtgs` exists in `src/xls-ptg.ts` but is not re-exported by the package.

```ts
encodePtgs(parseFormula('=1+2')); // Buffer
```

### Types

These type-only exports describe the API. They are erased at runtime.

| Type | Meaning |
|---|---|
| `ExcelValue` | `number \| string \| boolean \| XlError \| null` |
| `Node` | Parsed formula AST |
| `FunctionImpl` | `(args: ArgValue[], meta?: ArgMeta[]) => ExcelValue` |
| `ArgValue` | Scalar or 2-D range/array argument |
| `ArgMeta` | Argument origin (`fromRef`, `ref?`) |
| `EvalContext` | `{ sheet, functions, workbook?, locals?, localLambdas? }` |
| `Locale` | `'en-US' \| 'ja-JP'` |
| `CellAddress` | `{ sheet, ref }` |
| `DocumentProperties` | Workbook document metadata |
| `XlsxWorkbook` | `readXlsx` result |
| `StreamCell` | One cell from `readXlsxStream` |
| `OdsWorkbook` | `readOds` result |
| `TableDefinition` | Table name, range, header/totals rows and columns |
| `CellStyle` | Resolved style of a cell |
| `StyledWorkbook` | `readStyledXlsx` result |
| `ConditionalFormat` | Parsed conditional-format rule |
| `DataValidation` | Parsed data-validation rule |
| `SheetProtection` | Parsed sheet protection |
| `CellComment` | `{ ref, author, text }` |
| `Hyperlink` | `{ ref, target, display? }` |
| `ConditionalFormatRule` | Input for `renderConditionalFormattingXml` |
| `DataValidationDef` | Input for `renderDataValidationsXml` |
| `ProtectionDef` | Input for `renderSheetProtectionXml` |
| `CellRef` | `{ sheet, ref }` |
| `RefKind` | `'cell' \| 'range' \| 'name'` |
| `ExtractedRef` | One reference found in a formula |
| `FormulaRefs` | References belonging to one formula cell |
| `DependencyGraph` | `{ precedents, dependents, allRefs }` |
| `RecalcPlan` | `{ order, circular, volatile }` |
| `PivotDefinition` | `{ fields }` |
| `PivotField` | Pivot field (`sourceIndex`, `name`, `area`, `function?`, ...) |
| `PivotResult` | `{ header, rows }` |
| `ChartDefinition` | Chart type, title, series and options |
| `ChartSeries` | `{ nameRef, categoryRef, valueRef }` |
| `ChartType` | `'bar' \| 'column' \| 'line' \| 'pie' \| 'scatter' \| 'area' \| 'unknown'` |

## CLI reference

Invocation:

```bash
xlcompat [--locale <en-US|ja-JP>] <command> [options]
```

`--locale` may appear before or after the command; the other options go after the command name.

| Option | Meaning |
|---|---|
| `--locale <en-US\|ja-JP>` | Display locale. Affects locale-dependent functions and some messages. |
| `--json` | Emit machine-readable JSON. Supported by `eval`, `cells`, `sheets`, `deps`, `pivot`, `styles`, `inspect` and `read`. |
| `--help`, `-h` | Show help. `xlcompat <command> --help` shows per-command help. |
| `--version`, `-v` | Print the version from `package.json` (currently `0.1.0`). |

Passing `--json` to a command that does not support it is an error, not silently ignored. Errors are printed to stderr and exit with code 1.

### `recalc`

Read a workbook, recalculate every formula, and either write the result or print it.

```bash
xlcompat recalc book.xlsx
xlcompat recalc book.xlsx --out recalculated.xlsx
xlcompat recalc book.xlsx --out recalculated.csv
```

| Option | Meaning |
|---|---|
| `--out <path>` | Save in the format implied by the extension (`xlsx`, `xlsm`, `ods`, `xls`, `xlsb`, `csv`, `html`/`htm`, `mhtml`/`mht`, `json`, `md`/`markdown`, `tsv`, `xml`, `pdf`, `xps`). |

Without `--out`, cells are printed as `Sheet1!A1 = 123`.

### `convert`

Convert between formats. Both formats are detected from the file extensions.

```bash
xlcompat convert in.xlsx out.csv
xlcompat convert in.xlsx report.pdf
xlcompat convert in.csv out.xlsx
```

- **Input:** `xlsx`, `xlsm`, `ods`, `xls`, `xlsb`, `csv`
- **Output:** `xlsx`, `xlsm`, `ods`, `xls`, `xlsb`, `csv`, `html`/`htm`, `mhtml`/`mht`, `json`, `md`/`markdown`, `tsv`, `xml` (SpreadsheetML), `pdf`, `xps`

### `eval`

Evaluate a single formula.

```bash
xlcompat eval "=1+2"
xlcompat eval "=SUM(A1:A2)" --file book.xlsx
xlcompat eval "=SEQUENCE(2,3)" --array
xlcompat eval "=SUM(A1:A2)" --file book.xlsx --json
```

| Option | Meaning |
|---|---|
| `--file <path>` | Use the first sheet of this workbook as the evaluation context. |
| `--array` | Print the full result as 2-D JSON. Without it only the top-left value is printed. |
| `--json` | JSON output. |

### `functions`

List every implemented function, one per line.

```bash
xlcompat functions
```

### `sheets`

List sheet names.

```bash
xlcompat sheets book.xlsx
xlcompat sheets book.xlsx --json
```

### `cells`

List cells as `Sheet1!A1 = 123`. Formula cells also show ` ( =SUM(...) )`.

```bash
xlcompat cells book.xlsx
xlcompat cells book.xlsx --sheet Data
xlcompat cells book.xlsx --json
```

| Option | Meaning |
|---|---|
| `--sheet <name>` | Restrict to one sheet. |
| `--json` | JSON output. |

### `deps`

Show what each formula cell depends on, plus any circular-reference groups.

```bash
xlcompat deps book.xlsx
xlcompat deps book.xlsx --dirty Sheet1!B2
xlcompat deps book.xlsx --json
```

| Option | Meaning |
|---|---|
| `--dirty <cellRef>` | Only show cells that must be recalculated when this cell changes. `<cellRef>` is `Sheet1!A1` or `A1` (first sheet). |
| `--json` | JSON output (`{ precedents, circular }`, or an array for `--dirty`). |

### `read`

Read a workbook and report the cell count.

```bash
xlcompat read big.xlsx
xlcompat read big.xlsx --stream
xlcompat read big.xlsx --json
```

| Option | Meaning |
|---|---|
| `--stream` | Read `.xlsx` cell by cell with `readXlsxStream` (low memory). |
| `--json` | JSON output (`{ cells, stream }`). |

### `inspect`

Show everything about one cell: value, formula, number format and style (font, color).

```bash
xlcompat inspect book.xlsx Sheet1 B5
xlcompat inspect book.xlsx Sheet1 B5 --json
```

### `pivot`

Pivot the first sheet's data (row 1 must be the header row). Text output is tab-separated; `--json` prints a JSON array of rows.

```bash
xlcompat pivot sales.xlsx --row Region --value Amount --func sum
xlcompat pivot sales.xlsx --row Region --row Product --value Amount --func average --out pivot.tsv
xlcompat pivot parse pivotTable.xml
```

| Option / form | Meaning |
|---|---|
| `--row <col>` | Row field. Repeatable. |
| `--value <col>` | Value field. Repeatable. |
| `--func <name>` | Aggregation: `sum` (default), `count`, `average`, `min`, `max`. |
| `--out <path>` | Write the result to a file instead of stdout. |
| `--json` | JSON output. |
| `pivot parse <pivotTable.xml>` | Print the parsed pivot definition as JSON. |

`<col>` accepts a header name, a column letter (`A`, `B`, ...) or a zero-based column number.

### `whatif`

Evaluate a one-variable What-If data table.

```bash
xlcompat whatif model.xlsx --formula Sheet1!B2 --input Sheet1!A2 --values "1,2,3,4"
```

Prints `input -> result`, one line per value. `<ref>` is `Sheet1!B2` or `B2` (first sheet). `--values` is comma-separated; numbers, `TRUE`/`FALSE` and quoted strings are parsed.

### `encrypt` / `decrypt`

```bash
xlcompat encrypt in.xlsx out.xlsx --password secret
xlcompat decrypt secret.xlsx plain.xlsx --password secret
```

Uses Agile Encryption (AES-256) for `.xlsx`.

### `sign` / `verify`

```bash
xlcompat sign in.xlsx signed.xlsx --key private.pem --cert cert.pem
xlcompat verify signed.xlsx --key public.pem
```

`verify` prints `OK` / `NG`; `NG` exits with code 1. The signature is XMLDSig over the package.

### `diff`

Recalculate two workbooks and print cell-value differences.

```bash
xlcompat diff a.xlsx b.xlsx
```

Output lines look like `Sheet1!B5: 10 -> 12`, `Sheet1!C1: (only in a) 5` or `Sheet1!C1: (only in b) 7`.

### `styles`

Show number-format codes, bold/italic flags and font/fill colors per cell.

```bash
xlcompat styles book.xlsx
xlcompat styles book.xlsx --sheet Data
xlcompat styles book.xlsx --json
```

| Option | Meaning |
|---|---|
| `--sheet <name>` | Restrict to one sheet. |
| `--json` | JSON output. |

### `build`

Build a workbook from a JSON specification and save it.

```bash
xlcompat build spec.json out.xlsx
```

The spec covers the workbook model. Top-level fields:

| Field | Meaning |
|---|---|
| `properties` | Document properties (e.g. `title`, `creator`). |
| `theme` | Theme XML. |
| `date1904` | Use the 1904 date system. |
| `activeSheet` | Name of the active sheet. |
| `names` | Named ranges, e.g. `{ "Rate": "Sheet1!$B$1" }`. |
| `externalValues` | External workbook values (`{ book, sheet, ref, value }[]`). |
| `sheets` | Array of sheet objects. |

Each sheet supports `name`, `hidden`, `tabColor`, `freezePanes`, `autoFilter`, `pageSetup`, `protection`, `columnWidths`, `rowHeights`, `autofit`, `columnHidden`, `rowHidden`, `rowOutline`, `merged`, `cells`, `conditionalFormats`, `dataValidations`, `tables`, `charts`, `pivots`, `images` and `shapes`.

Each entry of `cells` is keyed by reference and supports `value`, `formula`, `format`, `font`, `fill`, `alignment`, `border`, `richText`, `comment` and `hyperlink`.

A complete, working example:

```json
{
  "properties": { "title": "Demo", "creator": "xlcompat" },
  "names": { "Rate": "Sheet1!$B$1" },
  "sheets": [
    {
      "name": "Sheet1",
      "freezePanes": "A2",
      "columnWidths": { "1": 20 },
      "merged": ["D1:E1"],
      "cells": {
        "A1": { "value": "Region" },
        "B1": { "value": "Amount" },
        "A2": { "value": "East" },
        "B2": { "value": 100 },
        "A3": { "value": "West" },
        "B3": { "value": 200 },
        "A5": { "value": "Total" },
        "B5": { "formula": "=SUM(B2:B3)", "format": "#,##0", "font": { "bold": true } },
        "C1": {
          "value": "Hi",
          "comment": { "author": "me", "text": "note" },
          "hyperlink": { "target": "https://example.com" }
        }
      },
      "conditionalFormats": [
        { "sqref": "B2:B3", "type": "cellIs", "operator": "greaterThan", "formulas": ["100"], "priority": 1 }
      ],
      "dataValidations": [
        { "sqref": "A2:A3", "type": "list", "formula1": "\"East,West\"", "allowBlank": true }
      ],
      "tables": [
        { "name": "Sales", "displayName": "Sales", "ref": "A1:B3", "headerRowCount": 1, "totalsRowCount": 0, "columns": ["Region", "Amount"] }
      ]
    }
  ],
  "activeSheet": "Sheet1"
}
```

### `chart`

Read and write chart definitions.

```bash
xlcompat chart parse chart1.xml
xlcompat chart parse chart1.xml > chart.json
xlcompat chart render chart.json
```

- `chart parse <chart.xml>` - parse a chart part into a JSON definition.
- `chart render <definition.json>` - render a JSON definition back to chart XML.

## Function reference

All 466 functions follow Excel semantics. Run `xlcompat functions` to print them at any time. The full list:

`ABS` `ACCRINT` `ACCRINTM` `ACOS` `ACOSH` `ADDRESS` `AGGREGATE` `AMORDEGRC`
`AMORLINC` `AND` `ARABIC` `AREAS` `ARRAYTOTEXT` `ASC` `ASIN` `ASINH`
`ATAN` `ATAN2` `ATANH` `AVEDEV` `AVERAGE` `AVERAGEIF` `AVERAGEIFS` `BAHTTEXT`
`BASE` `BESSELI` `BESSELJ` `BESSELK` `BESSELY` `BETA.DIST` `BETA.INV` `BETADIST`
`BETAINV` `BIN2DEC` `BIN2HEX` `BIN2OCT` `BINOM.DIST` `BINOM.DIST.RANGE` `BINOM.INV` `BINOMDIST`
`BITAND` `BITLSHIFT` `BITOR` `BITRSHIFT` `BITXOR` `CEILING` `CEILING.MATH` `CEILING.PRECISE`
`CELL` `CHAR` `CHIDIST` `CHIINV` `CHISQ.DIST` `CHISQ.DIST.RT` `CHISQ.INV` `CHISQ.INV.RT`
`CHISQ.TEST` `CHOOSE` `CHOOSECOLS` `CHOOSEROWS` `CLEAN` `CODE` `COLUMN` `COLUMNS`
`COMBIN` `COMBINA` `COMPLEX` `CONCAT` `CONCATENATE` `CONFIDENCE` `CONFIDENCE.NORM` `CONFIDENCE.T`
`CONVERT` `CORREL` `COS` `COSH` `COT` `COTH` `COUNT` `COUNTA`
`COUNTBLANK` `COUNTIF` `COUNTIFS` `COUPDAYBS` `COUPDAYS` `COUPDAYSNC` `COUPNCD` `COUPNUM`
`COUPPCD` `COVARIANCE.P` `COVARIANCE.S` `CSC` `CSCH` `CUMIPMT` `CUMPRINC` `DATE`
`DATEDIF` `DATEVALUE` `DAVERAGE` `DAY` `DAYS` `DAYS360` `DBCS` `DCOUNT`
`DCOUNTA` `DEC2BIN` `DEC2HEX` `DEC2OCT` `DECIMAL` `DEGREES` `DELTA` `DEVSQ`
`DGET` `DISC` `DMAX` `DMIN` `DOLLAR` `DOLLARDE` `DOLLARFR` `DPRODUCT`
`DROP` `DSUM` `DURATION` `EDATE` `EFFECT` `ENCODEURL` `EOMONTH` `ERF`
`ERF.PRECISE` `ERFC` `ERFC.PRECISE` `ERROR.TYPE` `EXACT` `EXP` `EXPAND` `EXPON.DIST`
`EXPONDIST` `F.DIST` `F.DIST.RT` `F.INV` `F.INV.RT` `F.TEST` `FACT` `FACTDOUBLE`
`FALSE` `FDIST` `FILTER` `FILTERXML` `FIND` `FINDB` `FINV` `FISHER`
`FISHERINV` `FIXED` `FLOOR` `FLOOR.MATH` `FLOOR.PRECISE` `FORECAST.ETS` `FORECAST.ETS.CONFINT` `FORECAST.ETS.SEASONALITY`
`FORECAST.ETS.STAT` `FORECAST.LINEAR` `FREQUENCY` `FV` `FVSCHEDULE` `GAMMA` `GAMMA.DIST` `GAMMA.INV`
`GAMMADIST` `GAMMAINV` `GAMMALN` `GAMMALN.PRECISE` `GAUSS` `GCD` `GEOMEAN` `GESTEP`
`GROUPBY` `GROWTH` `HARMEAN` `HEX2BIN` `HEX2DEC` `HEX2OCT` `HLOOKUP` `HOUR`
`HSTACK` `HYPERLINK` `HYPGEOM.DIST` `HYPGEOMDIST` `IF` `IFERROR` `IFNA` `IFS`
`IMABS` `IMAGINARY` `IMARGUMENT` `IMCONJUGATE` `IMCOS` `IMCOSH` `IMCOT` `IMCSC`
`IMCSCH` `IMDIV` `IMEXP` `IMLN` `IMLOG` `IMLOG10` `IMLOG2` `IMPOWER`
`IMPRODUCT` `IMREAL` `IMSEC` `IMSECH` `IMSIN` `IMSINH` `IMSQRT` `IMSUB`
`IMSUM` `IMTAN` `INDEX` `INFO` `INT` `INTERCEPT` `INTRATE` `IPMT`
`IRR` `ISBLANK` `ISERR` `ISERROR` `ISEVEN` `ISFORMULA` `ISLOGICAL` `ISNA`
`ISNONTEXT` `ISNUMBER` `ISO.CEILING` `ISODD` `ISOMITTED` `ISOWEEKNUM` `ISPMT` `ISREF`
`ISTEXT` `JIS` `KURT` `LARGE` `LCM` `LEFT` `LEFTB` `LEN`
`LENB` `LINEST` `LN` `LOG` `LOG10` `LOGEST` `LOGINV` `LOGNORM.DIST`
`LOGNORM.INV` `LOGNORMDIST` `LOOKUP` `LOWER` `MATCH` `MAX` `MAXA` `MAXIFS`
`MDETERM` `MDURATION` `MEDIAN` `MID` `MIDB` `MIN` `MINA` `MINIFS`
`MINUTE` `MINVERSE` `MIRR` `MMULT` `MOD` `MODE.MULT` `MODE.SNGL` `MONTH`
`MROUND` `MULTINOMIAL` `MUNIT` `N` `NA` `NEGBINOM.DIST` `NEGBINOMDIST` `NETWORKDAYS`
`NETWORKDAYS.INTL` `NOMINAL` `NORM.DIST` `NORM.INV` `NORM.S.DIST` `NORM.S.INV` `NORMDIST` `NORMINV`
`NORMSDIST` `NORMSINV` `NOT` `NOW` `NPER` `NPV` `NUMBERSTRING` `NUMBERVALUE`
`OCT2BIN` `OCT2DEC` `OCT2HEX` `ODDFPRICE` `ODDFYIELD` `ODDLPRICE` `ODDLYIELD` `OFFSET`
`OR` `PDURATION` `PEARSON` `PERCENTILE.EXC` `PERCENTILE.INC` `PERCENTRANK.EXC` `PERCENTRANK.INC` `PERMUT`
`PERMUTATIONA` `PHI` `PHONETIC` `PI` `PIVOTBY` `PMT` `POISSON` `POISSON.DIST`
`POWER` `PPMT` `PRICE` `PROB` `PRODUCT` `PROPER` `PV` `QUARTILE.EXC`
`QUARTILE.INC` `QUOTIENT` `RADIANS` `RAND` `RANDARRAY` `RANDBETWEEN` `RANK.AVG` `RANK.EQ`
`RATE` `RECEIVED` `REGEXEXTRACT` `REGEXREPLACE` `REGEXTEST` `REPLACE` `REPLACEB` `REPT`
`RIGHT` `RIGHTB` `ROMAN` `ROUND` `ROUNDDOWN` `ROUNDUP` `ROW` `ROWS`
`RRI` `RSQ` `SEARCH` `SEARCHB` `SEC` `SECH` `SECOND` `SEQUENCE`
`SERIESSUM` `SHEET` `SHEETS` `SIGN` `SIN` `SINH` `SKEW` `SKEW.P`
`SLN` `SLOPE` `SMALL` `SORT` `SORTBY` `SQRT` `SQRTPI` `STANDARDIZE`
`STDEV.P` `STDEV.S` `STDEVA` `STDEVPA` `STEYX` `SUBSTITUTE` `SUBTOTAL` `SUM`
`SUMIF` `SUMIFS` `SUMPRODUCT` `SUMSQ` `SUMX2MY2` `SUMX2PY2` `SUMXMY2` `SWITCH`
`SYD` `T` `T.DIST` `T.DIST.2T` `T.DIST.RT` `T.INV` `T.INV.2T` `T.TEST`
`TAKE` `TAN` `TANH` `TBILLEQ` `TBILLPRICE` `TBILLYIELD` `TDIST` `TEXT`
`TEXTAFTER` `TEXTBEFORE` `TEXTJOIN` `TEXTSPLIT` `TIME` `TIMEVALUE` `TINV` `TOCOL`
`TODAY` `TOROW` `TRANSPOSE` `TREND` `TRIM` `TRIMMEAN` `TRUE` `TRUNC`
`TYPE` `UNICHAR` `UNICODE` `UNIQUE` `UPPER` `VALUE` `VALUETOTEXT` `VAR.P`
`VAR.S` `VARA` `VARPA` `VDB` `VLOOKUP` `VSTACK` `WEEKDAY` `WEEKNUM`
`WEIBULL` `WEIBULL.DIST` `WORKDAY` `WORKDAY.INTL` `WRAPCOLS` `WRAPROWS` `XIRR` `XLOOKUP`
`XMATCH` `XNPV` `XOR` `YEAR` `YEARFRAC` `YEN` `YIELD` `YIELDDISC`
`YIELDMAT` `Z.TEST`

Some functions take optional mode arguments:

- `XLOOKUP(lookup, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])` - match_mode: 0 exact (default), -1 exact or next smaller, 1 exact or next larger, 2 wildcard. search_mode: 1 first-to-last (default), -1 last-to-first, 2 binary ascending, -2 binary descending.
- `XMATCH(lookup, lookup_array, [match_mode], [search_mode])` - same modes as XLOOKUP.
- `GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array])` - field_headers 1/2: input has a header row, 1/3: emit a header row; total_depth >= 1 adds a grand-total row; sort_order is +/- output column; filter_array keeps rows where it is true.
- `PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [col_total_depth], [sort_order])` - row_total_depth / col_total_depth >= 1 add a grand-total row/column.

## Supported formats

| Read | Write |
|---|---|
| `.xlsx` `.xlsm` `.xlsb` `.xls` `.ods` `.csv` | `.xlsx` `.xlsm` `.xlsb` `.xls` `.ods` `.csv` |
| Streaming (`.xlsx`) | Streaming (`.xlsx`) |
| - | Also exported: HTML, JSON, Markdown, TSV, SpreadsheetML, MHTML, PDF (English and Japanese), XPS |

## Features

| Area | What you get |
|---|---|
| Calculation | 466 functions, cross-sheet references, named ranges, recalculation graph, circular-reference detection, spill, `LET`/`LAMBDA` and higher-order `MAP`/`REDUCE`, structured table references, external links |
| Workbook | Multiple sheets, recalculation plan, incremental (dirty-cell) recalculation, pivot aggregation, What-If data tables |
| Formatting | Number formats, fonts and colors, fills, borders, alignment and wrapping, column widths and row heights, merged cells |
| Objects | Charts (bar, column, line, pie, scatter, area), pivots, tables, images, shapes, comments, hyperlinks, conditional formatting, data validation, protection |
| Security | Password encryption (AES-256, Agile Encryption), digital signatures (XMLDSig) |

## Multi-language bindings

Bindings for other ecosystems live in [`bindings/`](bindings/):

- **Python** (`bindings/python`) - also published on PyPI as [`xlcompat`](https://pypi.org/project/xlcompat/)
- **Java** (`bindings/java`)
- **C# / .NET** (`bindings/dotnet`)
- **Go** (`bindings/go`)
- **Rust** (`bindings/rust`)

They drive the CLI/engine so the same Excel semantics are available outside Node.js.

### Python (pip)

```bash
pip install xlcompat
# the engine CLI is needed too:
npm install -g xlcompat     # or set XLC_CLI to bin/xlcompat.ts
```

```python
from xlcompat import XlCompat

xl = XlCompat()
xl.eval("=SUM(1,2,3)")      # 6
len(xl.functions())        # 466
```

`XlCompat` wraps the same CLI: `eval`, `convert`, `recalc`, `functions`, `sheets`, `cells`, `pivot`, `encrypt`, `decrypt`, `diff`.
The `node` binary and the `xlcompat` CLI are resolved from `XLC_NODE` / `XLC_CLI` when set, otherwise from `PATH`.
If the CLI is missing, `XlCompatError` explains how to install it.

## How it is verified

xlcompat does **not** decompile or copy Excel's code. Instead, **Excel itself is used as an oracle**: thousands of formulas are evaluated by a real Excel installation and the results are diffed against xlcompat (`oracle/Extract-Oracle.ps1`, `scripts/compat.ts`).

| Measurement | Result |
|---|---|
| Main 5 datasets (gen1-gen4, LAMBDA) | **1410/1410 = 100%** |
| All oracle datasets combined | **1834/1857 = 98.8%** |
| Commercial feature checks | **43/43** |

The remaining oracle residuals are classified as locale differences, Excel's own floating-point approximation error, Excel version differences (for example the REGEX functions) and harness artifacts - see [docs/known-divergences.md](docs/known-divergences.md) and [docs/oracle-residuals.md](docs/oracle-residuals.md).

```bash
npm test      # 1276 tests
npm run compat
npm run bench
```

## Comparison with commercial tools

| | xlcompat | Aspose.Cells | HyperFormula | openpyxl |
|---|---|---|---|---|
| License | Apache-2.0 | Commercial | GPL/commercial | MIT |
| Formula calculation | 466 functions | Many | A large part of Excel is unimplemented | No calculation |
| Read/write all formats | Yes (xlsx, xlsm, xlsb, xls, ods, csv) | Yes | Calculation only | Mostly write |
| Open source | Yes | No | Yes | Yes |

Full comparison: [docs/tool-comparison.md](docs/tool-comparison.md) and [docs/commercial-comparison.md](docs/commercial-comparison.md).

## Limitations

- Undefined Excel behavior that depends on internal state (for example `MATCH` on unsorted arrays) is not reproduced - experiments confirmed it cannot be reverse-engineered reliably.
- Locale-dependent functions (`JIS`, `DOLLAR`, `LENB`, ...) can differ from Excel depending on the environment. Use `--locale` / `setLocale` to match the target Excel.
- A few numeric functions differ from Excel in the last digit (xlcompat is often more accurate).
- Node.js only (no browser build). File I/O has promise-based wrappers (`readXlsxAsync`, `writeXlsxAsync`, `readXlsxStreamAsync`, `readCsvAsync`, `writeCsvAsync`); the calculation itself is synchronous.

## License

Apache-2.0 - see [LICENSE](LICENSE).

## Contributing

Issues and pull requests are welcome. Please run `npm test` and `npm run compat` before submitting. See [PUBLISHING.md](PUBLISHING.md) for release steps.
