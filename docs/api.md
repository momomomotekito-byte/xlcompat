# API reference

The public API exported by `src/index.ts`. Everything is available via `import { ... } from 'xlcompat'`.
For task-oriented examples, see [usage.md](usage.md).

## Core

| API | Description |
|---|---|
| `Sheet` | A set of cells: `set(ref, value)`, `get(ref)`, `setFormula(ref, formula)`, `getFormula(ref)`, ... |
| `Workbook` | Multiple sheets, named ranges, external values, and chart/pivot/table/image/shape definitions. |
| `FUNCTIONS` | `Map<string, FunctionImpl>` of every implemented function. |
| `recalc(formula, sheet?, functions?, workbook?)` | Evaluate a formula and return the **top-left value**. |
| `recalcArray(formula, sheet?, functions?, workbook?)` | Evaluate a formula and return the **raw result** (ranges and arrays preserved). |
| `recalcWorkbook(workbook, functions?)` | Recalculate the whole workbook (including spills). |
| `evaluate(node, ctx)` | Evaluate an AST. |
| `parseFormula(input)` / `tokenize(input)` / `serializeFormula(node)` | Parse, tokenize, serialize. |
| `WorkbookEvaluator` | Recalculator with circular-reference detection: `getValue(sheet, ref)`, `recalcAll()`. |
| `XlError` / `ERR` / `isError(v)` | Error values (`#DIV/0!` ...) and their check. |

### Types

`FunctionImpl` `ArgValue` `ArgMeta` `EvalContext` `Node` `ExcelValue`

## Reading

| API | Description |
|---|---|
| `readXlsx(path)` / `readXlsxBuffer(buf)` / `readXlsxAsync(path)` | Read `.xlsx` / `.xlsm` (multiple sheets, formulas, style IDs, named ranges). The async form returns a `Promise<XlsxWorkbook>`. |
| `readStyledXlsx(path)` / `readStyles(path)` | Per-cell styles / the whole `styles.xml`. |
| `readOds(path)` / `readOdsBuffer(buf)` | Read `.ods`. |
| `readXls(path)` / `readXlsBuffer(buf)` | Read `.xls` (BIFF8). Formulas are restored when the Ptg stream decodes; otherwise the raw hex is kept. |
| `readXlsb(path)` / `readXlsbBuffer(buf)` | Read `.xlsb` (values and formulas). |
| `readXlsxStream(path, onCell)` / `readXlsxStreamAsync(path, onCell)` | Stream a large `.xlsx` (memory use is about 1/125 of a normal read). |
| `parseCsv(text, options?)` / `sheetFromCsv(text, name?, options?)` / `readCsvAsync(path)` | CSV. |

## Writing

| API | Description |
|---|---|
| `writeXlsx(workbook, path)` / `writeXlsxBuffer(workbook)` / `writeXlsxAsync(workbook, path)` | `.xlsx` / `.xlsm` (styles, charts, pivots, tables, images, shapes, comments, ...). |
| `writeOds(workbook, path)` / `writeOdsBuffer(workbook)` | `.ods`. |
| `writeXls(workbook, path)` / `writeXlsBuffer(workbook)` | `.xls` (BIFF8 + Ptg). |
| `writeXlsb(workbook, path)` / `writeXlsbBuffer(workbook)` | `.xlsb` (values and formulas). |
| `XlsxStreamWriter` | Write many rows to `.xlsx` without expanding them in memory. |
| `toCsv(rows, options?)` / `sheetToCsv(sheet, range, options?)` / `writeCsvAsync(rows, path)` | CSV. |

## Exports

| API | Output |
|---|---|
| `toHtml(workbook, options?)` / `escapeHtml(text)` | HTML |
| `toJson(workbook, options?)` | JSON |
| `toMarkdown(workbook, options?)` | Markdown |
| `toTsv(workbook, options?)` | TSV |
| `toSpreadsheetML(workbook)` | Excel 2003 XML |
| `toMhtml(workbook, options?)` | MHTML |
| `sheetToPdf(workbook, options?)` | PDF (ASCII) |
| `sheetToPdfJa(workbook, options?)` | PDF (embedded Japanese font) |
| `sheetToXps(workbook, options?)` | XPS |
| `formatValue(value, formatCode)` | String with the number format applied |

## Analysis

| API | Description |
|---|---|
| `buildDependencyGraph(cells)` | Precedent/dependent graph. |
| `findCircularReferences(graph)` | Circular references (strongly connected components). |
| `extractRefs(node, defaultSheet?)` | Extract references from an AST. |
| `planRecalc(cells)` | Calculation order, circular cells, volatile cells. |
| `dirtyCells(plan, changed)` | Recalculation targets that depend on the changed cells. |

## Pivot, chart, table

| API | Description |
|---|---|
| `computePivot(data, def, options?)` / `parsePivotTable(xml)` | Pivot aggregation / pivot definition from xlsx. |
| `parseChart(xml)` / `renderChart(def)` / `seriesFromRange(...)` | Read and write chart definitions. |
| `isValidTableName(name)` / `resolveTableSelection(def, selector)` | Validate table names / resolve structured references. |

## Styles and sheet information

| API | Description |
|---|---|
| `parseStyles(stylesXml)` / `cellStyleId(cellAttrs)` | Parse `styles.xml`. |
| `parseConditionalFormats(sheetXml)` / `parseDataValidations(sheetXml)` / `parseSheetProtection(sheetXml)` | Read sheet extras. |
| `renderCommentsXml` / `renderHyperlinksXml` / `renderHyperlinksRels` / `renderConditionalFormattingXml` / `renderDataValidationsXml` / `renderSheetProtectionXml` | Generate the matching XML for writing. |

## Security

| API | Description |
|---|---|
| `encryptXlsx(plain, password)` / `decryptXlsx(encrypted, password)` / `isEncrypted(buf)` | Agile Encryption (AES-256). |
| `signXlsx(buffer, privateKeyPem, certPem)` / `verifyXlsxSignature(buffer, publicKeyPem)` | XMLDSig. |

## Other

| API | Description |
|---|---|
| `excelFormulaToOdf(formula)` | Convert a formula to ODF syntax. |
| `whatIf(workbook, formulaCell, inputCell, values, functions)` / `whatIf2D(...)` | What-If data tables. |
| `setLocale(locale)` / `getLocale()` | Switch locale (`en-US` / `ja-JP`). |
| `encodePtgs(node, valueMode?)` | BIFF8 Ptg encoding (used by the `.xls` writer). `decodePtgs` exists in `src/xls-ptg.ts` but is not re-exported by the package. |
