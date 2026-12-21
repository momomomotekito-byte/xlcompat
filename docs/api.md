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

## Sheet API

Class `Sheet` from `src/sheet.ts`. The constructor is `new Sheet(name?: string)` (default `'Sheet1'`).
`name: string` is a read-only property. Refs are normalized (`$` removed, upper-cased) on every accessor.
The table lists the 64 public methods and getters.

| Member | Signature | Description |
|---|---|---|
| `set` | `set(ref: string, value: ExcelValue): void` | Store a cell value. |
| `setFormula` | `setFormula(ref: string, formula: string): void` | Store a cell formula (`=SUM(A1:A2)` form). |
| `getFormula` | `getFormula(ref: string): string \| undefined` | Formula at a cell, if any. |
| `formulaEntries` | `formulaEntries(): [string, string][]` | All stored formulas as `[ref, formula]`. |
| `setFormat` | `setFormat(ref: string, formatCode: string): void` | Store a number-format code (e.g. `"#,##0.00"`). |
| `getFormat` | `getFormat(ref: string): string \| undefined` | Number-format code at a cell. |
| `formatEntries` | `formatEntries(): [string, string][]` | All stored formats as `[ref, formatCode]`. |
| `setFont` | `setFont(ref: string, font: CellFont): void` | Store per-cell font settings. |
| `getFont` | `getFont(ref: string): CellFont \| undefined` | Font at a cell (copy). |
| `fontEntries` | `fontEntries(): [string, CellFont][]` | All stored fonts as `[ref, font]`. |
| `setRichText` | `setRichText(ref: string, runs: RichTextRun[]): void` | Store rich-text runs (partial formatting). |
| `getRichText` | `getRichText(ref: string): RichTextRun[] \| undefined` | Rich-text runs at a cell (copy). |
| `richTextEntries` | `richTextEntries(): [string, RichTextRun[]][]` | All stored rich texts. |
| `setFill` | `setFill(ref: string, fill: CellFill): void` | Store a fill color. |
| `getFill` | `getFill(ref: string): CellFill \| undefined` | Fill at a cell (copy). |
| `fillEntries` | `fillEntries(): [string, CellFill][]` | All stored fills. |
| `setAlignment` | `setAlignment(ref: string, alignment: CellAlignment): void` | Store alignment (horizontal, vertical, wrap). |
| `getAlignment` | `getAlignment(ref: string): CellAlignment \| undefined` | Alignment at a cell (copy). |
| `alignmentEntries` | `alignmentEntries(): [string, CellAlignment][]` | All stored alignments. |
| `setBorder` | `setBorder(ref: string, border: CellBorder): void` | Store borders (each side `"style:RRGGBB"`). |
| `getBorder` | `getBorder(ref: string): CellBorder \| undefined` | Border at a cell (copy). |
| `borderEntries` | `borderEntries(): [string, CellBorder][]` | All stored borders. |
| `setColumnWidth` | `setColumnWidth(col: number, width: number): void` | Set a column width (0-based column). |
| `getColumnWidth` | `getColumnWidth(col: number): number \| undefined` | Width of a column. |
| `columnWidthEntries` | `columnWidthEntries(): [number, number][]` | All column widths as `[col, width]`. |
| `setColumnHidden` | `setColumnHidden(col: number, hidden: boolean): void` | Show or hide a column. |
| `isColumnHidden` | `isColumnHidden(col: number): boolean` | Whether a column is hidden. |
| `hiddenColumnEntries` | `hiddenColumnEntries(): number[]` | Hidden columns, ascending. |
| `autofitColumns` | `autofitColumns(options?: { min?: number; max?: number }): void` | Size columns from the longest text (default min 8, max 255). |
| `setRowHeight` | `setRowHeight(row: number, height: number): void` | Set a row height (0-based row). |
| `getRowHeight` | `getRowHeight(row: number): number \| undefined` | Height of a row. |
| `rowHeightEntries` | `rowHeightEntries(): [number, number][]` | All row heights as `[row, height]`. |
| `setRowHidden` | `setRowHidden(row: number, hidden: boolean): void` | Show or hide a row. |
| `isRowHidden` | `isRowHidden(row: number): boolean` | Whether a row is hidden. |
| `hiddenRowEntries` | `hiddenRowEntries(): number[]` | Hidden rows, ascending. |
| `setRowOutlineLevel` | `setRowOutlineLevel(row: number, level: number): void` | Set an outline (group) level 0-7; `0` clears it. |
| `getRowOutlineLevel` | `getRowOutlineLevel(row: number): number` | Outline level of a row (`0` if unset). |
| `rowOutlineEntries` | `rowOutlineEntries(): [number, number][]` | Rows with an outline level, as `[row, level]` ascending. |
| `addMergedRange` | `addMergedRange(from: string, to: string): void` | Add a merged range (`"A1:B2"`). |
| `mergedRanges` | `get mergedRanges(): string[]` | Added merged ranges (copy). |
| `cellEntries` | `cellEntries(): [string, ExcelValue][]` | All stored cell values as `[ref, value]`. |
| `get` | `get(ref: string): ExcelValue` | Cell value; empty cells return `null`. |
| `addComment` | `addComment(comment: CellComment): void` | Add a cell comment. |
| `comments` | `get comments(): CellComment[]` | Added comments (copy). |
| `addHyperlink` | `addHyperlink(link: Hyperlink): void` | Add a hyperlink. |
| `hyperlinks` | `get hyperlinks(): Hyperlink[]` | Added hyperlinks (copy). |
| `addConditionalFormat` | `addConditionalFormat(rule: ConditionalFormatRule): void` | Add a conditional-formatting rule. |
| `conditionalFormats` | `get conditionalFormats(): ConditionalFormatRule[]` | Added conditional formats (copy). |
| `addDataValidation` | `addDataValidation(def: DataValidationDef): void` | Add a data-validation definition. |
| `dataValidations` | `get dataValidations(): DataValidationDef[]` | Added data validations (copy). |
| `setProtection` | `setProtection(def: ProtectionDef): void` | Set sheet protection. |
| `protection` | `get protection(): ProtectionDef \| undefined` | Sheet protection (copy), if set. |
| `setTabColor` | `setTabColor(color: string): void` | Set the tab color (`RRGGBB`, `#` optional). |
| `getTabColor` | `getTabColor(): string \| undefined` | Tab color (`RRGGBB`), if set. |
| `setHidden` | `setHidden(hidden: boolean): void` | Hide the sheet (`state="hidden"`). |
| `isHidden` | `isHidden(): boolean` | Whether the sheet is hidden. |
| `setFreezePanes` | `setFreezePanes(ref: string): void` | Freeze panes at a cell (`"B2"` = freeze col A and row 1). |
| `getFreezePanes` | `getFreezePanes(): string \| undefined` | Freeze position (`"B2"` form), if set. |
| `setPageSetup` | `setPageSetup(setup: PageSetup): void` | Merge page-setup fields (orientation, paper size, fit, print area). |
| `getPageSetup` | `getPageSetup(): PageSetup` | Current page setup (copy). |
| `setAutoFilter` | `setAutoFilter(range: string \| undefined): void` | Set the autofilter range (`"A1:C3"`); `undefined` clears it. |
| `getAutoFilter` | `getAutoFilter(): string \| undefined` | Autofilter range, if set. |
| `sortRange` | `sortRange(range: string, sortColumn: number, order: 'asc' \| 'desc'): void` | Sort rows of a range by one 0-based column; empty cells go last. |
| `getRange` | `getRange(from: string, to: string): ExcelValue[][]` | Rectangle as a row-major 2D array. |

## Workbook API

Class `Workbook` from `src/workbook.ts`. Sheet names are case-insensitive.
`date1904: boolean` is a public field (default `false`). The table lists the 31 public methods and getters.

| Member | Signature | Description |
|---|---|---|
| `addSheet` | `addSheet(name: string): Sheet` | Create and register a new sheet; returns it. |
| `addExistingSheet` | `addExistingSheet(sheet: Sheet): void` | Register an existing `Sheet`. |
| `getSheet` | `getSheet(name: string): Sheet \| undefined` | Look up a sheet by name. |
| `hasSheet` | `hasSheet(name: string): boolean` | Whether a sheet name exists. |
| `sheetNames` | `sheetNames(): string[]` | Sheet names in order. |
| `activeSheet` | `get activeSheet(): Sheet \| undefined` | The active sheet object. |
| `setActiveSheet` | `setActiveSheet(name: string): void` | Set the active sheet by name; throws if unknown. |
| `activeSheetName` | `get activeSheetName(): string \| undefined` | Active sheet name (first sheet if unset). |
| `setProperties` | `setProperties(props: DocumentProperties): void` | Set document metadata (copied). |
| `getProperties` | `getProperties(): DocumentProperties` | Document metadata (copy). |
| `setTheme` | `setTheme(xml: string \| undefined): void` | Store raw theme XML; `undefined` clears it. |
| `getTheme` | `getTheme(): string \| undefined` | Stored theme XML, if set. |
| `setName` | `setName(name: string, ref: string): void` | Define a named range. |
| `getName` | `getName(name: string): string \| undefined` | Reference of a named range. |
| `nameEntries` | `nameEntries(): [string, string][]` | All named ranges as `[name, ref]`. |
| `setExternalValue` | `setExternalValue(book: string, sheet: string, ref: string, value: ExcelValue): void` | Register an external-book value for link resolution. |
| `getExternalValue` | `getExternalValue(book: string, sheet: string \| undefined, ref: string): ExcelValue \| undefined` | Resolve an external value (sheet may be omitted). |
| `addTable` | `addTable(def: TableDefinition): void` | Add a table (ListObject); validates and de-duplicates the name. |
| `tables` | `get tables(): TableDefinition[]` | Added table definitions (copy). |
| `getTable` | `getTable(name: string): TableDefinition \| undefined` | Look up a table by name. |
| `addChart` | `addChart(def: ChartDefinition): void` | Add a chart definition (placed on the first sheet on write). |
| `charts` | `get charts(): ChartDefinition[]` | Added chart definitions (copy). |
| `addPivot` | `addPivot(def: PivotDefinition): void` | Add a pivot-table definition. |
| `pivots` | `get pivots(): PivotDefinition[]` | Added pivot definitions (copy). |
| `addImage` | `addImage(image: WorkbookImage): void` | Add an embedded image (validates extension, data, anchor). |
| `addImageFromFile` | `addImageFromFile(path: string, anchor: ImageAnchor, sheet?: string): void` | Read an image file (`.png/.jpg/.jpeg/.gif`) and add it. |
| `images` | `get images(): WorkbookImage[]` | Added images (copy). |
| `addShape` | `addShape(shape: WorkbookShape): void` | Add a shape (rectangle + text); validates anchor and colors. |
| `shapes` | `get shapes(): WorkbookShape[]` | Added shapes (copy). |
| `setVbaProject` | `setVbaProject(data: Buffer \| undefined): void` | Set the VBA project (writes `.xlsm`); `undefined` clears it. |
| `vbaProject` | `get vbaProject(): Buffer \| undefined` | VBA project data (copy), if set. |

## Sheet and Workbook types

| Type | Definition | Description |
|---|---|---|
| `CellFont` | `{ bold?: boolean; italic?: boolean; underline?: boolean; size?: number; name?: string; color?: string }` | Per-cell font. `color` is `"RRGGBB"`. |
| `CellFill` | `{ color: string }` | Per-cell fill. `color` is `"RRGGBB"`. |
| `CellAlignment` | `{ horizontal?: 'left' \| 'center' \| 'right'; vertical?: 'top' \| 'middle' \| 'bottom'; wrapText?: boolean }` | Per-cell alignment; `'middle'` maps to OOXML `'center'`. |
| `CellBorder` | `{ top?: string; bottom?: string; left?: string; right?: string }` | Per-cell border; each side is `"style:RRGGBB"` or just `"style"`. |
| `RichTextRun` | `{ text: string; bold?: boolean; italic?: boolean; underline?: boolean; size?: number; font?: string; color?: string }` | One run of rich text (partial formatting). |
| `PageSetup` | `{ orientation?: 'portrait' \| 'landscape'; paperSize?: number; fitToWidth?: number; printArea?: string }` | Sheet page setup; only set fields are kept and written. |
| `ImageExtension` | `'png' \| 'jpeg' \| 'gif'` | Embedded image format. |
| `ImageAnchor` | `{ fromCol: number; fromRow: number; toCol: number; toRow: number }` | Image placement (two-cell anchor, 0-based). |
| `WorkbookImage` | `{ data: Buffer; extension: ImageExtension; anchor: ImageAnchor; sheet?: string }` | One embedded image; `sheet` defaults to the first sheet. |
| `ShapeAnchor` | `{ fromCol: number; fromRow: number; toCol: number; toRow: number }` | Shape placement (two-cell anchor, 0-based). |
| `WorkbookShape` | `{ text: string; anchor: ShapeAnchor; sheet?: string; fillColor?: string; lineColor?: string }` | One embedded shape (rectangle + text). |
| `DocumentProperties` | `{ title?; subject?; creator?; keywords?; description?; lastModifiedBy?; created?: Date; modified?: Date; category?; company?; manager?: string }` | Book metadata (`docProps/core.xml` and `app.xml`). |

Additional types used by Sheet methods are imported from `src/sheet-extras-writer.ts`:
`CellComment`, `ConditionalFormatRule`, `DataValidationDef`, `Hyperlink`, `ProtectionDef`.
Workbook methods also use `ChartDefinition` (`src/chart.ts`), `PivotDefinition` (`src/pivot.ts`) and `TableDefinition` (`src/table.ts`).
