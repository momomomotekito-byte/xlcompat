# Feature comparison with popular spreadsheet libraries

How xlcompat compares with the main libraries and tools that work with Excel files.
`Yes` = supported, `Partial` = partial / limited, `No` = not supported.

> Note: for Aspose.Cells / SpreadsheetGear / HyperFormula / openpyxl / Apache POI / ExcelJS / SheetJS the ratings are based on their official documentation and package descriptions. They change between versions, so treat them as approximate. The xlcompat column is verified mechanically by `scripts/verify-commercial.ts` and the test suite.

## Compared tools

| Tool | Kind | Main language |
|---|---|---|
| xlcompat | OSS (Apache-2.0) | TypeScript / Node |
| Aspose.Cells | Commercial | .NET / Java / Python / C++ / Node |
| SpreadsheetGear | Commercial | .NET |
| Syncfusion Excel (XlsIO) | Commercial | .NET / JS |
| EPPlus | Commercial / OSS (Polyform) | .NET |
| HyperFormula | OSS (GPLv3) / Commercial | JS / TS |
| ExcelJS | OSS (MIT) | JS / TS |
| SheetJS (xlsx) | OSS (Apache-2.0) | JS / TS |
| openpyxl | OSS (MIT) | Python |
| Apache POI | OSS (Apache-2.0) | Java |

## Formula calculation

| Feature | xlcompat | Aspose | SpreadsheetGear | Syncfusion | EPPlus | HyperFormula | ExcelJS | SheetJS | openpyxl | POI |
|---|---|---|---|---|---|---|---|---|---|---|
| Formula engine | Yes (466 functions) | Yes | Yes | Yes | Yes | Yes | No | No | No | Yes |
| Measured Excel compatibility | Yes (oracle) | Unknown | Unknown | Unknown | Unknown | No (16% officially unimplemented) | No | No | No | Partial |
| Workbook recalculation | Yes | Yes | Yes | Yes | Yes | Yes | No | No | No | Yes |
| Dependency graph / cycle detection | Yes | Partial | Partial | Partial | No | Partial | No | No | No | Partial |
| Incremental recalc (dirty cells) | Yes | Yes | Yes | Yes | Yes | Partial | No | No | No | Partial |
| Dynamic arrays / spill | Yes | Yes | Yes | Partial | No | Partial | No | No | No | No |
| LET / LAMBDA | Yes | Yes | No | No | No | No | No | No | No | No |

## File formats

| Feature | xlcompat | Aspose | SpreadsheetGear | Syncfusion | EPPlus | HyperFormula | ExcelJS | SheetJS | openpyxl | POI |
|---|---|---|---|---|---|---|---|---|---|---|
| XLSX read/write | Yes | Yes | Yes | Yes | Yes | No | Yes | Yes | Yes (write-focused) | Yes |
| XLS read/write | Yes | Yes | Yes | Yes | Partial (read only) | No | No | Yes | No | Yes |
| XLSB | Yes | Yes | No | No | No | No | No | Partial | No | Partial |
| XLSM (macros preserved) | Yes | Yes | Yes | Yes | Yes | No | No | Yes | Partial | Yes |
| ODS | Yes | Yes | No | No | No | No | No | No | Partial | No |
| CSV / TSV | Yes | Yes | Yes | Yes | Yes | No | Yes | Yes | Yes | Yes |
| HTML / JSON / Markdown | Yes | Yes | Partial | Partial | No | No | No | Yes | No | Partial |
| PDF output | Yes (English/Japanese) | Yes | Partial | Yes | No | No | No | No | No | No |
| XPS output | Yes | Yes | No | No | No | No | No | No | No | No |

## Objects and formatting

| Feature | xlcompat | Aspose | SpreadsheetGear | Syncfusion | EPPlus | HyperFormula | ExcelJS | SheetJS | openpyxl | POI |
|---|---|---|---|---|---|---|---|---|---|---|
| Number formats | Yes | Yes | Yes | Yes | Yes | No | Yes | Partial | Yes | Yes |
| Fonts and colors | Yes | Yes | Yes | Yes | Yes | No | Yes | Partial | Yes | Yes |
| Conditional formatting | Yes | Yes | Yes | Yes | Yes | No | Partial | Partial | Yes | Yes |
| Data validation | Yes | Yes | Yes | Yes | Yes | No | Partial | Partial | Yes | Yes |
| Sheet protection | Yes | Yes | Yes | Yes | Yes | No | Partial | Partial | Yes | Yes |
| Comments | Yes | Yes | Yes | Yes | Yes | No | Yes | Partial | Yes | Yes |
| Hyperlinks | Yes | Yes | Yes | Yes | Yes | No | Yes | Partial | Yes | Yes |
| Images | Yes | Yes | Yes | Yes | Yes | No | Yes | No | Yes | Yes |
| Shapes | Yes | Yes | Yes | Yes | Partial | No | No | No | No | Partial |
| Tables (ListObject) | Yes | Yes | Yes | Yes | Yes | No | Yes | Partial | Yes | Yes |
| Charts | Yes | Yes | Yes | Yes | Yes | No | Partial (read) | Partial | Yes (create) | Yes |
| Pivot tables | Yes | Yes | Yes | Yes | Partial | No | No | Partial | Partial | Yes |
| What-If data tables | Yes | Yes | Yes | Partial | No | No | No | No | No | Partial |

## Security and performance

| Feature | xlcompat | Aspose | SpreadsheetGear | Syncfusion | EPPlus | HyperFormula | ExcelJS | SheetJS | openpyxl | POI |
|---|---|---|---|---|---|---|---|---|---|---|
| Password encryption | Yes | Yes | Yes | Yes | Yes | No | No | No | Partial | Yes |
| Digital signatures | Yes | Yes | No | Partial | No | No | No | No | No | Partial |
| Streaming read | Yes | Yes | Yes | Yes | Yes | No | Yes | Yes | Partial | Yes |
| Streaming write | Yes | Yes | Yes | Yes | Yes | No | Yes | Yes | Partial | Yes |
| External dependencies | **0** | 0 | 0 | 0 | 0 | A few | A few | A few | A few | Many |

## Latest measurements (xlcompat)

```
Functions        : 466
Tests            : 1275
Main oracle      : 1410/1410 = 100%   (against real Excel)
All oracles      : 1834/1857 = 98.8%  (residuals: locale, Excel's own error, version, harness)
Commercial checks: 43/43
Zero external runtime dependencies
```

> Only the xlcompat column is verified mechanically. The other columns come from official documentation and package descriptions.

## Honest assessment

### Where xlcompat is strong
- **OSS and free.** Commercial-engine-class functionality with zero external dependencies.
- **Published, measured Excel compatibility** (100% on the main datasets). Most libraries do not measure compatibility at all.
- **Calculation and formats in one library** (HyperFormula computes only; ExcelJS/SheetJS/openpyxl do not calculate; POI is limited in functions).
- Dependency graph, cycle detection, incremental recalculation and recalculation planning.

### Where xlcompat is weaker
- **Track record and maturity.** Commercial products have been in production for 10+ years; xlcompat is new.
- **Function coverage in the details.** 466 functions is close to Excel's full set, but commercial implementations may match more edge cases.
- **Bindings.** Node/TypeScript first. Other languages go through `bindings/` and the CLI rather than a native port.
- **Documentation and support.** Commercial products come with official support.
- **Large-scale performance.** Commercial products are tuned for very large files.

### Conclusion

Having "calculation engine + all-format read/write + object manipulation" in one OSS package is close to unique among the compared tools.
For maturity, function details and support, commercial products are ahead.
