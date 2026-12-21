# Feature gap survey

Survey date: 2026-12-20
Updated: 2026-12-21 (export count re-measured; several gaps resolved - see the note in §0)
Target: `xlcompat` (an Excel-compatible calculation engine)
Policy: **measured at runtime** the exports of `src/index.ts` and the keys of `FUNCTIONS`, then judged each item after reading the source of its implementation. I do not write "present/absent" from guesswork.

---

## 0. Conclusion summary

- Measured `FUNCTIONS` count: **466**
- Measured runtime named exports: **88** (the brief said 79; the difference is counting style, but the measured 88 is authoritative. Type-only exports are 35 more)
- Identified gaps: **75 at survey time; 67 still open** (G01-G75). Fully resolved since: G19, G20, G28, G29, G30, G31, G44 and G71. Partially resolved: G37, G43, G62.
  - Open by area: functions 18 / formula parser 7 / styles 6 / objects 5 / file formats 6 / workbook features 12 / API 6 / CLI 7
- Function coverage as a calculation engine is high. The three biggest remaining holes: **information is lost on file I/O round-trips**, **some UI/sheet state is missing (visibility, zoom, gridlines)**, and **the formula parser still lacks `@`, 3-D references and union/intersection**.
- Highest value to implement next: cheap wins **shared formula expansion (G27)**, **array constants (G19, done)**, **column width/row height (G31, done)**, and medium-size **XLSB/XLS round-trip (G44 done, G43 partial)**.


## 1. Method

Checks performed (working directory `xlcompat`):

```powershell
# export count
node -e "const m=await import('./src/index.ts'); console.log(Object.keys(m).length)"
# -> 88

# FUNCTIONS count
node -e "const m=await import('./src/index.ts'); console.log(m.FUNCTIONS.size)"
# -> 466
```

- For each function I read its definition in `src/functions/*.ts` and, where needed, actually evaluated it with `recalc()` to confirm the behavior.
- Examples: `=SUM({1,2,3})` throws, `=INDIRECT("R1C1",FALSE)` is `#REF!`, `=GETPIVOTDATA("x",A1)` is `#REF!`, `=FORMULATEXT(Sheet2!A1)` is `#N/A`, `=CONVERT(1,"cal","J")` is `#N/A`, `=CELL("address",B3)` is `B3` (Excel gives `$B$3`), `=INFO("directory")` is `#N/A`, `=RANDARRAY(1,1,1.5,2.5,TRUE)` is `1` (below min).
- I wrote it within a range that does not contradict the existing `docs/known-divergences.md`, `docs/commercial-comparison.md`, `docs/tool-comparison.md`.

---

## 2. Measured baseline

### 2.1 `FUNCTIONS` 466 functions (by module)

Obtained by loading the 34 modules in `src/functions/` at runtime and listing their keys.

```
math.ts (18): ABS AVERAGE COUNT COUNTA INT MAX MIN MOD PI POWER PRODUCT ROUND ROUNDDOWN ROUNDUP SIGN SQRT SUM TRUNC
logic.ts (11): AND FALSE IF IFERROR IFNA IFS NOT OR SWITCH TRUE XOR
text.ts (17): CONCAT CONCATENATE EXACT FIND LEFT LEN LOWER MID REPT RIGHT SEARCH SUBSTITUTE TEXT TEXTJOIN TRIM UPPER VALUE
lookup.ts (5): CHOOSE HLOOKUP INDEX MATCH VLOOKUP
date.ts (4): DATE DAY MONTH YEAR
criteria.ts (6): AVERAGEIF AVERAGEIFS COUNTIF COUNTIFS SUMIF SUMIFS
stats.ts (12): GEOMEAN LARGE MEDIAN MODE.SNGL PERCENTILE.INC QUARTILE.INC RANK.EQ SMALL STDEV.P STDEV.S VAR.P VAR.S
lookup2.ts (2): XLOOKUP XMATCH
date2.ts (8): DATEDIF DAYS EDATE EOMONTH NETWORKDAYS WEEKDAY WEEKNUM WORKDAY
array.ts (14): CHOOSECOLS CHOOSEROWS DROP FILTER HSTACK SEQUENCE SORT SORTBY TAKE TOCOL TOROW TRANSPOSE UNIQUE VSTACK
text2.ts (13): CHAR CLEAN CODE DOLLAR FIXED NUMBERVALUE PROPER REPLACE T TEXTAFTER TEXTBEFORE UNICHAR UNICODE
financial.ts (28): EFFECT ERROR.TYPE FV IPMT IRR ISBLANK ISERR ISERROR ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD ISTEXT N NA NOMINAL NPER NPV PMT PPMT PV RATE SLN TYPE XIRR XNPV
math2.ts (51): ACOS ARABIC ASIN ATAN ATAN2 AVEDEV BASE BITAND BITOR BITXOR CEILING.MATH COMBIN CORREL COS COSH COUNTBLANK COVARIANCE.P COVARIANCE.S DECIMAL DEGREES DEVSQ EXP FACT FLOOR.MATH FORECAST.LINEAR GCD INTERCEPT KURT LCM LN LOG LOG10 MAXA MINA MROUND PERMUT QUOTIENT RADIANS ROMAN SIN SINH SKEW SLOPE SQRTPI SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 TAN TANH
eng.ts (22): BIN2DEC BIN2HEX BIN2OCT DAVERAGE DCOUNT DCOUNTA DEC2BIN DEC2HEX DEC2OCT DELTA DGET DMAX DMIN DPRODUCT DSUM GESTEP HEX2BIN HEX2DEC HEX2OCT OCT2BIN OCT2DEC OCT2HEX
dist.ts (19): ARRAYTOTEXT BINOM.DIST BINOM.INV EXPAND EXPON.DIST FISHER FISHERINV GAMMA GAMMALN ISOMITTED NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV POISSON.DIST TEXTSPLIT VALUETOTEXT WRAPCOLS WRAPROWS
stats2.ts (15): AGGREGATE FREQUENCY HARMEAN MODE.MULT PEARSON PERCENTILE.EXC PERCENTRANK.INC QUARTILE.EXC RANK.AVG RSQ STANDARDIZE STEYX SUBTOTAL TRIMMEAN Z.TEST
matrix.ts (4): MDETERM MINVERSE MMULT MUNIT
text3.ts (11): ASC BAHTTEXT DBCS ENCODEURL JIS NUMBERSTRING PHONETIC REGEXEXTRACT REGEXREPLACE REGEXTEST YEN
dist2.ts (21): BETA.DIST BETA.INV BINOM.DIST.RANGE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CONFIDENCE.NORM CONFIDENCE.T F.DIST F.INV GAMMA.DIST GAMMA.INV HYPGEOM.DIST LOGNORM.DIST LOGNORM.INV NEGBINOM.DIST T.DIST T.DIST.2T T.INV T.INV.2T WEIBULL.DIST
financial2.ts (25): ACCRINT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC DISC DOLLARDE DOLLARFR DURATION FVSCHEDULE INTRATE ISPMT MDURATION PDURATION PRICE RECEIVED RRI TBILLEQ TBILLPRICE TBILLYIELD YIELD
date3.ts (10): DAYS360 HOUR ISOWEEKNUM MINUTE NETWORKDAYS.INTL SECOND TIME TIMEVALUE WORKDAY.INTL YEARFRAC
ref.ts (9): ADDRESS CELL COLUMN COLUMNS HYPERLINK INFO ISREF ROW ROWS
math3.ts (14): CEILING CEILING.PRECISE COMBINA FLOOR FLOOR.PRECISE GAUSS ISO.CEILING MULTINOMIAL PERMUTATIONA PHI RAND RANDARRAY RANDBETWEEN SERIESSUM
eng2.ts (22): BITLSHIFT BITRSHIFT COMPLEX CONVERT IMABS IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSIN IMSQRT IMSUB IMSUM
stats3.ts (11): CHISQ.TEST F.TEST GROWTH LINEST LOGEST MAXIFS MINIFS PROB SKEW.P T.TEST TREND
groupby.ts (2): GROUPBY PIVOTBY
stats4.ts (12): AREAS FACTDOUBLE FILTERXML ISFORMULA LOOKUP PERCENTRANK.EXC SHEET SHEETS STDEVA STDEVPA VARA VARPA
text4.ts (30): BETADIST BETAINV BINOMDIST CHIDIST CHIINV CONFIDENCE EXPONDIST FDIST FINDB FINV GAMMADIST GAMMAINV HYPGEOMDIST LEFTB LENB LOGINV LOGNORMDIST MIDB NEGBINOMDIST NORMDIST NORMINV NORMSDIST NORMSINV POISSON REPLACEB RIGHTB SEARCHB TDIST TINV WEIBULL
forecast.ts (4): FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT
eng3.ts (16): BESSELI BESSELJ BESSELK BESSELY ERF ERF.PRECISE ERFC ERFC.PRECISE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN
trig.ts (9): ACOSH ASINH ATANH COT COTH CSC CSCH SEC SECH
stats5.ts (5): CHISQ.INV.RT F.DIST.RT F.INV.RT GAMMALN.PRECISE T.DIST.RT
date4.ts (4): DATEVALUE NOW OFFSET TODAY
financial3.ts (12): ACCRINTM AMORDEGRC AMORLINC MIRR ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD SYD VDB YIELDDISC YIELDMAT
TOTAL 466
```

**Items checked with no problems**:
- Complex numbers: all 25 Excel `IM*` functions are implemented (plus an extra `IMLOG`).
- Bessel: `BESSELI/J/K/Y` are implemented. The difference from Excel is Excel's own approximation error, already recorded in `known-divergences.md` (xlcompat is closer to the true value).

### 2.2 Exports of `src/index.ts`

Runtime named exports: **88** (re-measured 2026-12-21; the earlier 80 omitted the async API, `ERR`, `recalcArray` and `decodePtgs`):

```
ERR FUNCTIONS Sheet Workbook WorkbookEvaluator XlError XlsxStreamWriter
buildDependencyGraph cellStyleId computePivot decryptXlsx decodePtgs dirtyCells
encodePtgs encryptXlsx escapeHtml evaluate excelFormulaToOdf extractRefs
findCircularReferences formatValue getLocale isEncrypted isValidTableName
parseChart parseConditionalFormats parseCsv parseDataValidations parseFormula
parsePivotTable parseSheetProtection parseStyles planRecalc readCsvAsync readOds
readOdsBuffer readStyledXlsx readStyles readXls readXlsBuffer readXlsb
readXlsbBuffer readXlsx readXlsxAsync readXlsxBuffer readXlsxStream
readXlsxStreamAsync recalc recalcArray recalcWorkbook renderChart renderCommentsXml
renderConditionalFormattingXml renderDataValidationsXml renderHyperlinksRels
renderHyperlinksXml renderSheetProtectionXml resolveTableSelection serializeFormula
seriesFromRange setLocale sheetFromCsv sheetToCsv sheetToPdf sheetToPdfJa sheetToXps
signXlsx toCsv toHtml toJson toMarkdown toMhtml toSpreadsheetML toTsv tokenize
verifyXlsxSignature whatIf whatIf2D writeCsvAsync writeOds writeOdsBuffer writeXls
writeXlsBuffer writeXlsb writeXlsbBuffer writeXlsx writeXlsxAsync writeXlsxBuffer
```

Type-only exports: **35**:
`DocumentProperties FunctionImpl ArgValue ArgMeta EvalContext TableDefinition XlsxWorkbook CellAddress Locale CellStyle StyledWorkbook OdsWorkbook StreamCell ConditionalFormat DataValidation SheetProtection CellComment Hyperlink ConditionalFormatRule DataValidationDef ProtectionDef CellRef RefKind ExtractedRef FormulaRefs DependencyGraph RecalcPlan PivotDefinition PivotField PivotResult ChartDefinition ChartSeries ChartType ExcelValue Node`

### 2.3 Functions the evaluator handles but that are not in `FUNCTIONS`

Handled directly in `src/evaluator.ts`: `LET` `LAMBDA` `MAP` `REDUCE` `SCAN` `BYROW` `BYCOL` `MAKEARRAY` `INDIRECT` `FORMULATEXT` `GETPIVOTDATA` (stub).

Of these, only `OFFSET` `SHEET` `SHEETS` also exist in `FUNCTIONS`. `LET` and friends work via `recalc`, but do not appear when `FUNCTIONS` is replaced or in the `xlcompat functions` listing (G18).

---

## 3. Function gaps

| ID | Item | Current state | Excel or commercial level | Gap | Implementation difficulty | Priority |
|---|---|---|---|---|---|---|
| G01 | INFO | Only the 6 keys `numfile` `recalc` `release` `system` `osversion` `origin`. Values are fixed (e.g. system is always `pcdos`). `directory` `memavail` `memused` `totmem` are `#N/A` | Returns 10 kinds of environment info based on the real environment | 4 kinds unimplemented; the implemented ones are fixed values unrelated to the real environment | Low | Low |
| G02 | CELL | Only `address` `col` `row` `contents` `type` really work. `address` is `B3` (no `$`). `format` is `General`, `color`/`parentheses` are 0, `protect` is 1, `width` is 8, `filename`/`prefix` are fixed empty strings | Return all 12 kinds from actual cell info | 7 kinds are stubs; `address` lacks absolute references | Low | Low |
| G03 | INDIRECT | A1 form only. R1C1 is `#REF!` (evaluator.ts explicitly says "R1C1 is not supported"). `=INDIRECT("notaref")` returns blank (null) instead of `#REF!` | Support both A1/R1C1; invalid refs give `#REF!` | No R1C1; no validation of the reference string | Low | Medium |
| G04 | FORMULATEXT | Only `ref`/`range` on the same sheet. `=FORMULATEXT(Sheet2!A1)` is `#N/A`. No name or other-sheet references | Any reference (other sheet, name) | Reference resolution is fixed to `ctx.sheet` and never looks at the target sheet | Low | Low |
| G05 | GETPIVOTDATA | A stub that always returns `#REF!` (evaluator.ts:210) | Fetch aggregate values from a pivot table | Completely unimplemented | Medium | Medium |
| G06 | WEBSERVICE | Not in `FUNCTIONS` | Fetch text from a URL | Completely unimplemented (needs network, SSRF protection, async design) | Medium | Low |
| G07 | FILTERXML | A simple XML parser + XPath subset (child/descendant, element name, `[n]`, `@attr`, `text()`) | Roughly XPath 1.0 (predicate expressions, functions, namespaces) | Predicate expressions, `contains`/`position`/`last`, namespaces etc. unsupported | Medium | Low |
| G08 | CONVERT | Only length 9, mass 5, time 5, volume 7, area 5, speed 3, information 2 units + temperature C/F/K. `=CONVERT(1,"cal","J")` is `#N/A` | Dozens of units + SI prefixes (k/M/m/u/n, Ki/Mi) + force, energy, power, magnetism, pressure, liquid measure etc. | The unit catalog is only a small part | Low | Medium |
| G09 | RANDARRAY | With `whole_number=TRUE`, returns values outside the range when min/max are non-integers (measured `=RANDARRAY(1,1,1.5,2.5,TRUE)` → `1`). No upper-bound validation of rows/columns either | Truncate the arguments to integers and return only integers within the range. Huge arrays give `#NUM!` | Argument validation bug and no limit | Low | Medium |
| G10 | RTD | Not in `FUNCTIONS` | Real-time values from a COM server | Completely unimplemented (COM-based; hard on Node) | High | Low |
| G11 | IMAGE | Not in `FUNCTIONS` | Insert an image into a cell from a URL/path | Completely unimplemented (needs a cell-image model) | Medium | Low |
| G12 | STOCKHISTORY | Not in `FUNCTIONS` | Fetch stock price history | Completely unimplemented (external data source, async) | High | Low |
| G13 | CUBE family | `CUBEMEMBER` `CUBEVALUE` `CUBESET` `CUBESETCOUNT` `CUBEMEMBERPROPERTY` `CUBERANKEDMEMBER` `CUBEKPIMEMBER` are missing | Fetch values from an OLAP cube | Completely unimplemented | High | Low |
| G14 | Legacy statistics aliases | `STDEV` `VAR` `MODE` `RANK` `PERCENTILE` `QUARTILE` `COVAR` `FORECAST` `CHITEST` `FTEST` `TTEST` `ZTEST` `CRITBINOM` are missing (the new forms `.S`/`.P`/`.EQ` etc. exist) | Excel keeps the old names for compatibility | About 13 missing | Low | Low |
| G15 | Individual functions | `DB` `DDB` `AVERAGEA` `PRICEDISC` `PRICEMAT` are missing | Standard Excel functions | 5 functions missing | Low | Low |
| G16 | New functions | `TRANSLATE` `DETECTLANGUAGE` `PERCENTOF` `COPILOT` `GEOGRAPHY` `PY` are missing | Excel 365 adds them over time | 6 functions missing | High | Low |
| G17 | LAMBDA helpers | `ISLAMBDA` `FIELDVALUE` are missing | LAMBDA detection, data-type field access | 2 functions missing | Low | Low |
| G18 | Exposing the LAMBDA family | `LET` `LAMBDA` `MAP` `REDUCE` `SCAN` `BYROW` `BYCOL` `MAKEARRAY` work inside the evaluator but are not in `FUNCTIONS` and do not appear in the `functions` command | Listable and replaceable as functions | The public catalog and the implementation disagree | Low | Medium |

---

## 4. Formula parser and evaluation

| ID | Item | Current state | Excel or commercial level | Gap | Implementation difficulty | Priority |
|---|---|---|---|---|---|---|
| G19 | Array constants `{}` | **Resolved (2026-12-21):** the parser now has `parseArrayConstant` and `=SUM({1,2,3})` evaluates | Array constants supported as standard | Done | - | - |
| G20 | Spill operator `#` | **Resolved (2026-12-21):** the parser produces a `spill` node and the evaluator handles it | Reference the spill range of a dynamic array | Done | - | - |
| G21 | Implicit intersection `@` | `=@A1:A3` gives `Unexpected token @` | Implicit intersection, legacy formula compatibility | No `@` token | Low | Medium |
| G22 | 3D references | `=SUM(Sheet1:Sheet3!A1)` gives `Expected rparen but got op ':'` | Aggregation across multiple sheets | The parser, evaluator and Workbook have no concept of 3D ranges | Medium | Medium |
| G23 | Union and intersection | `=SUM((A1,B2))` and `=SUM(A1:B2 B3)` are parse errors | Combining and intersecting multiple ranges | The operators are unimplemented | Medium | Medium |
| G24 | R1C1 references | The parser does not interpret R1C1 (INDIRECT too: G03) | R1C1 mode | The grammar does not support it | Low | Low |
| G25 | External workbook ranges | A single reference can be resolved from a registered external value, but ranges are explicitly `#REF!` (evaluator.ts) | Resolve external links automatically | Ranges and link parts unsupported (related to G50) | Medium | Medium |
| G26 | Sheet-scoped names | `definedName`'s `localSheetId` is ignored and registered as a global name | Sheet-local names | Names have no scope | Low | Medium |
| G27 | Shared formulas, array formulas | Child cells of `<f t="shared">` have an empty formula body, so they become just `=`, and array formulas are only restored at the top-left cell | Expand the formula into every cell and restore | No expansion step | Low | High |

---

## 5. Styles

`CellStyle` is only `numFmtId/formatCode/fontId/fillId/borderId` plus the minimal font and fill attributes. `borderId` is kept, but its contents are not read.

| ID | Item | Current state | Excel or commercial level | Gap | Implementation difficulty | Priority |
|---|---|---|---|---|---|---|
| G28 | Borders | **Resolved (2026-12-21):** border sides are read (`borderTop/Bottom/Left/Right`) and written | Top/bottom/left/right, diagonals, line styles, colors | Done (diagonals not modeled) | - | - |
| G29 | Alignment and wrapping | **Resolved (2026-12-21):** `Sheet.setAlignment` plus read/write of horizontal, vertical and wrapText | Horizontal/vertical alignment, wrapping, indent, rotation, shrink | Done for horizontal/vertical/wrap; indent/rotation/shrink still absent | - | - |
| G30 | Merged cells | **Resolved (2026-12-21):** `mergeCells` is read and written | Manage merged ranges | Done | - | - |
| G31 | Column width and row height | **Resolved (2026-12-21):** column widths, hidden columns, row heights and hidden rows are read and written | Width, height, hidden, autofit | Done except autofit | - | - |
| G32 | Theme colors and indexed colors | Font/fill are `rgb` attribute only. `theme`/`indexed`/`tint` are ignored | Resolve the theme palette | Color resolution is incomplete | Medium | Medium |
| G33 | Writing 8-digit ARGB | Reading keeps `rgb` as-is, but writing is only 6-digit `"RRGGBB"` (type comment in sheet.ts) | 8-digit ARGB and alpha | Writing drops alpha | Low | Medium |
| G34 | Rich text | Flattens sharedStrings runs into a single string | Keep partial formatting (bold, color, font) | Run information is discarded | Medium | Medium |
| G35 | Format body of conditional formatting | Only the rule (type/operator/formula/priority/dxfId). Writes `<dxfs count="0"/>` and no actual formats | dxf font, fill, border, number format | No applied formats | Medium | Medium |
| G36 | Number-format color, conditions, padding | Ignores `[Red]` and `[>=100]`, and ignores `*` padding characters (comment in format.ts) | Conditional sections, colors, padding | Display differs from Excel | Low | Low |
| G37 | Sheet view | **Partially resolved (2026-12-21):** tab color and frozen panes are read and written. Sheet visibility, zoom and gridlines are still not preserved | Preserve UI state | Visibility/zoom/gridlines absent | Low | Medium |

---

## 6. Objects

| ID | Item | Current state | Excel or commercial level | Gap | Implementation difficulty | Priority |
|---|---|---|---|---|---|---|
| G38 | Shape kinds | `WorkbookShape` is only a rectangle + text + fill/line color | Callouts, arrows, lines, composite shapes, text layout | No shape-kind field | Medium | Medium |
| G39 | Images | png/jpeg/gif only. Only twoCellAnchor cell coordinates, no offset | Any format, oneCell/absolute/edit modes, offsets | The placement model is coarse | Low | Medium |
| G40 | Charts | Only bar/column/line/pie/scatter/area/unknown. No combo charts, secondary axis, axis titles, legend, data labels or color specification | All Excel chart types and elements | The definition model is only type/title/series | High | Medium |
| G41 | Pivots | Aggregation is only sum/count/average/min/max. No calculated fields, slicers, filters, page fields or % display | All aggregations and UI operations | The model is only fields | High | Medium |
| G42 | OLE, form controls etc. | Absent | OLE objects, checkboxes, combos, SmartArt, connectors, grouping | Completely absent | High | Low |

---

## 7. File formats

| ID | Item | Current state | Excel or commercial level | Gap | Implementation difficulty | Priority |
|---|---|---|---|---|---|---|
| G43 | XLS formula restoration | **Partially resolved (2026-12-21):** `readXls` restores formulas through `decodePtgs` and keeps hex only when decoding fails. `encodePtgs` still returns `null` for names, sheet-qualified refs, unknown functions, array application etc. (header of xls-ptg.ts) | Round-trip any formula | Some formulas are still lost | Medium | High |
| G44 | XLSB formulas | **Resolved (2026-12-21):** the reader restores formulas from the `BrtFmla*` token stream and the writer emits them | Read and write formulas | Done | - | - |
| G45 | ODS formula conversion | Read: only converts `[.A1]` form and `;` to `,`. Write: converts refs to `[.A1]` but leaves the argument separator as `,`, and does not convert function names | Full bidirectional conversion | The argument separator does not match the ODF spec (`;`), and function names are not converted | Medium | Medium |
| G46 | Password-protected files | Only OOXML Agile Encryption can be decrypted. Legacy XLS encryption (XOR/RC4) cannot. The read APIs do not decrypt automatically | Transparently open old and new formats | Limited coverage; `decryptXlsx` must be called manually | Medium | Medium |
| G47 | XLSX read round-trip | Only cells, formulas, tables, names, style IDs and VBA are preserved. Merged cells, hyperlinks, comments, data validations, conditional formatting, protection, images, shapes, charts, pivots, external links and print settings are dropped | Preserve unknown parts, or model everything | Information is lost on round-trip | High | High |
| G48 | PDF/XPS layout | A simple table renderer. Does not reflect print settings, page breaks or column widths | Equivalent to print preview | The appearance does not match Excel | High | Medium |
| G49 | Encrypted output formats | `encryptXlsx` is xlsx only | Encrypt xls/xlsb/ods too | Other formats can only be written in plaintext | Medium | Low |

---

## 8. Workbook features

| ID | Item | Current state | Excel or commercial level | Gap | Implementation difficulty | Priority |
|---|---|---|---|---|---|---|
| G50 | External link resolution | Only values manually registered via `Workbook.setExternalValue`. Does not read xlsx externalLink parts or caches | Resolve external workbooks automatically | Cannot resolve from real files | Medium | Medium |
| G51 | Data tables | The API has 1D/2D (`whatIf`/`whatIf2D`); the CLI only 1D | 1D/2D | No 2D command in the CLI | Low | Low |
| G52 | Solver | Absent | Linear/non-linear/integer programming | Completely absent | High | Medium |
| G53 | Goal seek | Absent | Back-solve an input from a target value | Completely absent | Medium | Medium |
| G54 | Scenarios | Absent | Save, switch and compare scenarios | Completely absent | Medium | Low |
| G55 | Data validation attributes | Only type/operator/formula1/2/allowBlank/error/prompt. No input message display, error style, title, IME mode etc. | All attributes and types | Attributes are insufficient | Low | Medium |
| G56 | Protection options | Only sheet-protection booleans and the password hash. No per-permission options such as objects/scenarios/formatCells, workbook protection or file-structure protection | All options | Most are missing | Low | Medium |
| G57 | Print settings | No pageSetup, print range, print titles, margins, header/footer, page breaks or scaling | All print settings | Completely absent | Medium | Medium |
| G58 | Iterative calculation and calculation mode | No iterative-calculation settings, manual/automatic calculation modes or calculation chain | All `calcPr` settings | No settings model | Medium | Medium |
| G59 | AutoFilter and sort state | Absent | Preserve filters and sorts | Completely absent | Medium | Low |
| G60 | Sheet visibility state | No control over tab color, hidden/very-hidden or order (Workbook only keeps insertion order) | Preserve UI state | Absent | Low | Low |
| G61 | External data connections | No connections, Power Query or external data ranges | Data connections | Completely absent | High | Low |

---

## 9. API

| ID | Item | Current state | Excel or commercial level | Gap | Implementation difficulty | Priority |
|---|---|---|---|---|---|---|
| G62 | Async API | **Partially resolved (2026-12-21):** async variants exist for xlsx read/write, streaming read and csv read/write (`readXlsxAsync`, `writeXlsxAsync`, `readXlsxStreamAsync`, `readCsvAsync`, `writeCsvAsync`). Most other APIs are still synchronous | async/stream APIs for large files | Only part of the API is async | Medium | High |
| G63 | Type definitions (d.ts) | 0 `.d.ts` files. `package.json`'s `types` points at `src/index.ts`, so TypeScript is assumed | Types usable from any TS/JS | No generated d.ts | Low | Medium |
| G64 | Browser support | The core of xlsx read/write is `node:zlib`/`node:fs`, crypto is `node:crypto`, and everything assumes `Buffer` | Works in browsers too | Does not run without bundler polyfills | High | High |
| G65 | Error types | Formula errors are `XlError`; IO/format errors are generic `Error` (message string only). `ParseError` is not exported from index | Structured error codes/classes | Errors are hard to distinguish | Low | Medium |
| G66 | Cancel and timeout | Absent | `AbortSignal` etc. | Absent | Medium | Low |
| G67 | Read/write options | `readXlsx` etc. have almost no option arguments (sheet selection, formula handling, date handling, decryption etc.) | Fine-grained options | Insufficient | Low | Medium |

---

## 10. CLI

| ID | Item | Current state | Excel or commercial level | Gap | Implementation difficulty | Priority |
|---|---|---|---|---|---|---|
| G68 | Interactive mode | Absent (one-command-at-a-time) | REPL / interactive shell | Absent | Medium | Low |
| G69 | Config file | Absent | `.xlcompatrc` etc. | Absent | Low | Low |
| G70 | Pipe input | Does not read stdin (`-` unsupported too) | Unix pipes | Absent | Low | Medium |
| G71 | `--version` | **Resolved (2026-12-21):** `--version` / `-v` prints the package version | Version display | Done | - | - |
| G72 | Locales | en-US/ja-JP only | Any locale | Only 2 | Medium | Low |
| G73 | Output consistency | `--json` is only on some commands. Exit codes are only "success 0 / exception 1" | Unified across all commands | Inconsistent | Low | Low |
| G74 | Encrypted input | `recalc`/`convert` do not decrypt (run `decrypt` first) | Pass a password and process directly | Absent | Low | Medium |
| G75 | Batch processing | No glob, multiple inputs or batch | Process multiple files | Absent | Low | Medium |

---

## 11. Gap statistics

| Category | At survey (2026-12-20) | Open now (2026-12-21) |
|---|---|---|
| Functions | 18 | 18 |
| Formula parser and evaluation | 9 | 7 |
| Styles | 10 | 6 |
| Objects | 5 | 5 |
| File formats | 7 | 6 |
| Workbook features | 12 | 12 |
| API | 6 | 6 |
| CLI | 8 | 7 |
| **Total** | **75** | **67** |

Difficulty and priority counts below are from the survey date and were not recomputed after the resolved items:
Difficulty: High 13 / Medium 29 / Low 33.
Priority: High 12 / Medium 35 / Low 28.

---

## 12. Highest-value next implementations

Sorted by value = "size of impact ÷ implementation cost". The top 10 are in bold.

1. **G27 Shared and array formula expansion** (low cost, high impact): real xlsx files are full of shared formulas, and currently the child-cell formula becomes `=` and cannot be recalculated. Just expanding the shared formula body in the xlsx reader fixes it.
2. **G31 Column width and row height** (done 2026-12-21): reading and writing `cols`, row heights and hidden state is implemented.
3. **G29 Alignment and wrapping** (done 2026-12-21): horizontal, vertical and wrapText are read and written.
4. **G28 Borders** (done 2026-12-21): border sides are read and written.
5. **G30 Merged cells** (done 2026-12-21): `mergeCells` is read and written.
6. **G47 XLSX read round-trip preservation** (high/high): the parent of items 2–5. Needs a mechanism to preserve unknown parts, or a complete model.
7. **G19 Array constants `{}`** (done 2026-12-21): `{1,2;3,4}` is now parsed and evaluated.
8. **G20 Spill operator `#`** (done 2026-12-21): the parser and evaluator handle the spill reference.
9. **G43 XLS formula restoration** (medium/high): losing formulas on xls round-trips is fatal for data migration. Extend the Ptg mapping table.
10. **G44 XLSB formulas** (done 2026-12-21): both read and write of `BrtFmla*` are implemented.
11. G62 Async API (medium/high): high value for large files and server use.
12. G64 Browser support (high/high): high value in the JS ecosystem, but requires replacing `node:fs`/`zlib`/`crypto`.
13. G32 Theme color resolution (medium/medium)
14. G35 Conditional-format dxf (medium/medium)
15. G05 GETPIVOTDATA (medium/medium)
16. G21 Implicit intersection `@` (low/medium)
17. G22 3D references (medium/medium)
18. G23 Union and intersection (medium/medium)
19. G45 ODS formula conversion (medium/medium)
20. G46 Password-protected files (medium/medium)
