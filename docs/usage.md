# Usage

Everything xlcompat can do is reachable two ways:

- **CLI** - `xlcompat <command>` (or `node bin/xlcompat.ts <command>` from a checkout)
- **API** - `import { ... } from 'xlcompat'`

This guide covers every CLI command and option, followed by the main API entry points.
For a one-line-per-export reference, see [api.md](api.md).

---

## CLI

### Invocation

```bash
xlcompat [--locale <en-US|ja-JP>] <command> [options]
```

Global options may appear before or after the command.

| Option | Meaning |
|---|---|
| `--locale <en-US\|ja-JP>` | Display locale. Affects text produced by locale-dependent functions and some messages. |
| `--json` | Emit machine-readable JSON. Supported by `eval`, `cells`, `sheets`, `deps`, `pivot`, `styles`, `inspect`, `read`. |
| `--help`, `-h` | Show help. `xlcompat <command> --help` shows per-command help. |
| `--version`, `-v` | Print the version from `package.json`. |

### `recalc`

Read a workbook, recalculate every formula, and either write the result or print it.

```bash
xlcompat recalc book.xlsx
xlcompat recalc book.xlsx --out recalculated.xlsx
xlcompat recalc book.xlsx --out recalculated.csv
```

- With `--out`, the output format is chosen by the extension: `xlsx`, `ods`, `xls`, `xlsb`, `csv`.
- Without `--out`, cells are printed as `Sheet1!A1 = 123`.

### `convert`

Convert between formats. The format is detected from the file extension.

```bash
xlcompat convert in.xlsx out.csv
xlcompat convert in.xlsx report.pdf
xlcompat convert in.csv out.xlsx
```

- **Input:** `xlsx`, `xlsm`, `ods`, `xls`, `xlsb`, `csv`
- **Output:** `xlsx`, `ods`, `xls`, `xlsb`, `csv`, `html`, `htm`, `mhtml`, `json`, `md`, `tsv`, `xml` (SpreadsheetML), `pdf`, `xps`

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
xlcompat functions | findstr /B /C:"SUM"
```

### `sheets`

List sheet names.

```bash
xlcompat sheets book.xlsx
xlcompat sheets book.xlsx --json
```

### `cells`

List cells as `Sheet1!A1 = 123` (formula cells also show ` ( =SUM(...) )`).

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
| `--json` | JSON output. |

### `read`

Read a workbook and report cell counts.

```bash
xlcompat read big.xlsx
xlcompat read big.xlsx --stream
xlcompat read big.xlsx --json
```

| Option | Meaning |
|---|---|
| `--stream` | Read `.xlsx` cell by cell with `readXlsxStream` (low memory). |
| `--json` | JSON output. |

### `inspect`

Show everything about one cell: value, formula, number format and style (font, color).

```bash
xlcompat inspect book.xlsx Sheet1 B5
xlcompat inspect book.xlsx Sheet1 B5 --json
```

### `pivot`

Pivot the first sheet's data (row 1 must be the header row). Output is tab-separated.

```bash
xlcompat pivot sales.xlsx --row Region --value Amount --func sum
xlcompat pivot sales.xlsx --row Region --row Product --value Amount --func average --out pivot.tsv
```

| Option | Meaning |
|---|---|
| `--row <col>` | Row field. Repeatable. |
| `--value <col>` | Value field. Repeatable. |
| `--func <name>` | Aggregation: `sum` (default), `count`, `average`, `min`, `max`. |
| `--out <path>` | Write the result to a file instead of stdout. |
| `--json` | JSON output. |

`<col>` accepts a header name, a column letter (`A`, `B`, ...) or a zero-based column number.

### `whatif`

Evaluate a one-variable What-If data table.

```bash
xlcompat whatif model.xlsx --formula Sheet1!B2 --input Sheet1!A2 --values "1,2,3,4"
```

Prints `input -> result` one line per value. `<ref>` is `Sheet1!B2` or `B2` (first sheet).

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

`verify` prints `OK` / `NG`; `NG` exits with code 1. Signature is XMLDSig over the package.

### `diff`

Recalculate two workbooks and print cell-value differences.

```bash
xlcompat diff a.xlsx b.xlsx
```

### `styles`

Show number-format codes, bold flags and colors per cell.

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

Build a workbook from a JSON specification. The spec can describe everything the API exposes: cell values and formulas, number formats, fonts, fills, alignment, borders, rich text, comments, hyperlinks, conditional formatting, data validation, protection, merged cells, column widths, row heights, tables, charts, pivots, images, shapes and document properties.

```bash
xlcompat build spec.json out.xlsx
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

---

## API

All exports below come from `xlcompat`:

```ts
import { recalc } from 'xlcompat';
```

### Evaluation

```ts
import { recalc, recalcArray, recalcWorkbook, evaluate, parseFormula, Sheet } from 'xlcompat';

const s = new Sheet();
s.set('A1', 10);
s.set('A2', 20);

recalc('=A1+A2', s);       // 30 (top-left value)
recalcArray('=SEQUENCE(2,2)', s); // [[1,2],[3,4]] (raw result, keeps ranges)
```

| API | Description |
|---|---|
| `Sheet` | A set of cells: `set(ref, value)`, `get(ref)`, `setFormula(ref, formula)`, `getFormula(ref)`. |
| `Workbook` | Multiple sheets, named ranges, external values, chart/pivot/table/image/shape definitions. |
| `FUNCTIONS` | `Map<string, FunctionImpl>` of every implemented function. |
| `recalc(formula, sheet?, functions?, workbook?)` | Evaluate and return the **top-left value**. |
| `recalcArray(formula, sheet?, functions?, workbook?)` | Evaluate and return the **raw result** (ranges and arrays preserved). |
| `recalcWorkbook(workbook, functions?)` | Recalculate the whole workbook (including spills). Returns `{ errors }`. |
| `evaluate(node, ctx)` | Evaluate a parsed AST. |
| `parseFormula(input)` / `tokenize(input)` / `serializeFormula(node)` | Parse, tokenize, serialize. |
| `WorkbookEvaluator` | Recalculator with circular-reference detection: `getValue(sheet, ref)`, `recalcAll()`. |
| `XlError` / `ERR` / `isError(v)` | Error values (`#DIV/0!` ...) and their check. |

Types: `FunctionImpl`, `ArgValue`, `ArgMeta`, `EvalContext`, `Node`, `ExcelValue`.

### Reading files

```ts
import { readXlsx, readStyledXlsx, readXlsxStream } from 'xlcompat';

const { workbook, sheet, formulas, styleIds } = readXlsx('book.xlsx');

readXlsxStream('huge.xlsx', (cell) => {
  // called once per cell; memory use is ~1/125 of a normal read
});
```

| API | Description |
|---|---|
| `readXlsx(path)` / `readXlsxBuffer(buf)` / `readXlsxAsync(path)` | `.xlsx` / `.xlsm` (sheets, formulas, style IDs, named ranges). |
| `readStyledXlsx(path)` / `readStyles(path)` | Per-cell styles / the whole `styles.xml`. |
| `readOds(path)` / `readOdsBuffer(buf)` | `.ods`. |
| `readXls(path)` / `readXlsBuffer(buf)` | `.xls` (BIFF8; formulas are restored when the Ptg stream decodes). |
| `readXlsb(path)` / `readXlsbBuffer(buf)` | `.xlsb` (values and formulas). |
| `readXlsxStream(path, onCell)` / `readXlsxStreamAsync(path, onCell)` | Streaming `.xlsx` reader. |
| `parseCsv(text, options?)` / `sheetFromCsv(text, name?, options?)` / `readCsvAsync(path)` | CSV parsing. |

### Writing files

```ts
import { readXlsx, writeXlsx, writeOds, writeXlsb } from 'xlcompat';

const { workbook } = readXlsx('in.xlsx');
writeXlsx(workbook, 'out.xlsx');
writeOds(workbook, 'out.ods');
writeXlsb(workbook, 'out.xlsb');
```

| API | Description |
|---|---|
| `writeXlsx(workbook, path)` / `writeXlsxBuffer(workbook)` / `writeXlsxAsync(workbook, path)` | `.xlsx` / `.xlsm` including styles, charts, pivots, tables, images, shapes, comments. |
| `writeOds(workbook, path)` / `writeOdsBuffer(workbook)` | `.ods`. |
| `writeXls(workbook, path)` / `writeXlsBuffer(workbook)` | `.xls` (BIFF8 + Ptg). |
| `writeXlsb(workbook, path)` / `writeXlsbBuffer(workbook)` | `.xlsb` (values and formulas). |
| `XlsxStreamWriter` | Write many rows to `.xlsx` without holding them in memory. |
| `toCsv(rows, options?)` / `sheetToCsv(sheet, range, options?)` / `writeCsvAsync(rows, path)` | CSV writing. |

### Exports

```ts
import { readXlsx, toHtml, toMarkdown, sheetToPdf } from 'xlcompat';

const { workbook } = readXlsx('in.xlsx');
const html = toHtml(workbook);
const md = toMarkdown(workbook);
const pdf = sheetToPdf(workbook);
```

| API | Output |
|---|---|
| `toHtml(workbook, options?)` / `escapeHtml(text)` | HTML |
| `toJson(workbook, options?)` | JSON |
| `toMarkdown(workbook, options?)` | Markdown |
| `toTsv(workbook, options?)` | TSV |
| `toSpreadsheetML(workbook)` | Excel 2003 XML |
| `toMhtml(workbook, options?)` | MHTML |
| `sheetToPdf(workbook, options?)` | PDF (ASCII) |
| `sheetToPdfJa(workbook, options?)` | PDF with embedded Japanese font |
| `sheetToXps(workbook, options?)` | XPS |
| `formatValue(value, formatCode)` | Number formatted as a string |

### Formatting values

```ts
import { formatValue } from 'xlcompat';

formatValue(1234.5, '#,##0.00');  // "1,234.50"
formatValue(0.5, '0%');           // "50%"
formatValue(45292, 'yyyy-mm-dd'); // "2024-01-01"
```

### Analysis: dependencies and recalculation order

```ts
import { buildDependencyGraph, findCircularReferences, planRecalc, dirtyCells } from 'xlcompat';

const graph = buildDependencyGraph(cells);
const cycles = findCircularReferences(graph);
const plan = planRecalc(cells);
const dirty = dirtyCells(plan, ['Sheet1!A1']);
```

| API | Description |
|---|---|
| `buildDependencyGraph(cells)` | Precedent/dependent graph. |
| `findCircularReferences(graph)` | Circular groups (strongly connected components). |
| `extractRefs(node, defaultSheet?)` | Extract references from an AST. |
| `planRecalc(cells)` | Calculation order, circular cells, volatile cells. |
| `dirtyCells(plan, changed)` | Cells that depend on the changed cells. |

### Pivot, chart, table

```ts
import { computePivot, parseChart, renderChart, isValidTableName } from 'xlcompat';

const pivot = computePivot(rows, {
  fields: [
    { sourceIndex: 0, name: 'Region', area: 'row' },
    { sourceIndex: 2, name: 'Amount', area: 'data', function: 'sum' },
  ],
});

const chartDef = parseChart(chartXml);
const xml = renderChart(chartDef);
isValidTableName('SalesTable'); // true
```

| API | Description |
|---|---|
| `computePivot(data, def, options?)` / `parsePivotTable(xml)` | Pivot aggregation / read a pivot definition from xlsx. |
| `parseChart(xml)` / `renderChart(def)` / `seriesFromRange(...)` | Read and write chart definitions. |
| `isValidTableName(name)` / `resolveTableSelection(def, selector)` | Validate table names / resolve structured references. |

### Styles and sheet extras

```ts
import { readStyles, parseStyles, parseConditionalFormats, parseDataValidations } from 'xlcompat';

const stylesXml = readStyles('book.xlsx');
const styles = parseStyles(stylesXml);
const cf = parseConditionalFormats(sheetXml);
const dv = parseDataValidations(sheetXml);
```

| API | Description |
|---|---|
| `parseStyles(stylesXml)` / `cellStyleId(cellAttrs)` | Parse `styles.xml`. |
| `parseConditionalFormats(sheetXml)` / `parseDataValidations(sheetXml)` / `parseSheetProtection(sheetXml)` | Read sheet extras. |
| `renderCommentsXml` / `renderHyperlinksXml` / `renderHyperlinksRels` / `renderConditionalFormattingXml` / `renderDataValidationsXml` / `renderSheetProtectionXml` | Generate the matching XML for writing. |

### Security

```ts
import { encryptXlsx, decryptXlsx, isEncrypted, signXlsx, verifyXlsxSignature } from 'xlcompat';

const encrypted = encryptXlsx(plain, 'secret');
const plainAgain = decryptXlsx(encrypted, 'secret');
isEncrypted(encrypted); // true

const signed = signXlsx(buffer, privateKeyPem, certPem);
verifyXlsxSignature(signed, publicKeyPem); // boolean
```

| API | Description |
|---|---|
| `encryptXlsx(plain, password)` / `decryptXlsx(encrypted, password)` / `isEncrypted(buf)` | Agile Encryption (AES-256). |
| `signXlsx(buffer, privateKeyPem, certPem)` / `verifyXlsxSignature(buffer, publicKeyPem)` | XMLDSig. |

### What-If data tables

```ts
import { whatIf, whatIf2D, FUNCTIONS } from 'xlcompat';

const oneVar = whatIf(workbook, 'Sheet1!B2', 'Sheet1!A2', [1, 2, 3], FUNCTIONS);
const twoVar = whatIf2D(workbook, 'Sheet1!B2', 'Sheet1!A2', [1, 2], 'Sheet1!A3', [10, 20], FUNCTIONS);
```

### Locale

```ts
import { setLocale, getLocale } from 'xlcompat';

setLocale('ja-JP');
getLocale(); // 'ja-JP'
```

Supported locales: `en-US`, `ja-JP`. This affects locale-dependent function behavior and formatting.

### Misc

| API | Description |
|---|---|
| `excelFormulaToOdf(formula)` | Convert an Excel formula to ODF syntax. |
| `encodePtgs(node, valueMode?)` | BIFF8 Ptg encoding (used by the `.xls` writer). `decodePtgs` exists in `src/xls-ptg.ts` but is not re-exported by the package. |

### Error handling

Errors are values, not exceptions:

```ts
import { recalc, isError, XlError } from 'xlcompat';

const v = recalc('=1/0');
if (isError(v)) {
  console.log((v as XlError).code); // "#DIV/0!"
}
```

---

## Troubleshooting

| Symptom | Cause / fix |
|---|---|
| `ERR_UNKNOWN_FILE_EXTENSION` or type-stripping errors | You are on Node < 22.6. Upgrade Node. |
| Formula returns `#NAME?` | The function is not implemented, or the name is misspelled. Check `xlcompat functions`. |
| `#REF!` for a cell reference | The sheet or range does not exist in the workbook. |
| CLI prints nothing for `--json` | Only the commands listed above support `--json`. |
| Locale differences from Excel | Use `--locale ja-JP` (CLI) or `setLocale('ja-JP')` (API) to match the target Excel. |
