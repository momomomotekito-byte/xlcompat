# Feature comparison with commercial products

A one-by-one check of the features listed in Aspose.Cells (commercial) official documentation and package description against what xlcompat implements.
`Yes` = implemented, `Partial` = partial, `No` = not supported.

> Note: this document is an earlier comparison snapshot. Current measured status is in [tool-comparison.md](tool-comparison.md) and [feature-gaps.md](feature-gaps.md). The commercial feature checklist now passes **43/43** checks (`scripts/verify-commercial.ts`).

## File formats

| Feature | Aspose.Cells | xlcompat |
|---|---|---|
| XLS read | Yes | Yes (CFB + BIFF8) |
| XLS write | Yes | Yes (BIFF8 + Ptg) |
| XLSX read | Yes | Yes |
| XLSX write | Yes | Yes (styles, charts, pivots) |
| XLSB read | Yes | Yes |
| XLSB write | Yes | Yes |
| ODS read | Yes | Yes |
| ODS write | Yes | Yes |
| CSV / TSV | Yes | Yes (CSV; TSV via delimiter option) |
| HTML output | Yes | Yes |
| JSON output | Yes | Yes |
| Markdown output | Yes | Yes |
| SpreadsheetML (2003 XML) | Yes | Yes |
| MHTML | Yes | Yes |
| PDF / XPS output | Yes | Yes (PDF with Japanese font embedding; XPS too) |
| XLSM (macros preserved) | Yes | Yes |

## Calculation and workbook features

| Feature | Aspose.Cells | xlcompat |
|---|---|---|
| Formula engine | Yes | Yes (466 functions) |
| Workbook recalculation | Yes | Yes |
| Dependency graph / circular detection | Partial | Yes |
| Cross-sheet references | Yes | Yes |
| Named ranges | Yes | Yes |
| Dynamic arrays / spill | Yes | Yes |
| LAMBDA / LET / higher-order functions | Yes | Yes |
| Structured references (tables) | Yes | Yes (basic form) |
| External link resolution | Yes | Yes (resolved with registered external values) |

## Objects and formatting

| Feature | Aspose.Cells | xlcompat |
|---|---|---|
| Number format read/write | Yes | Yes |
| Cell fonts and colors | Yes | Yes (read/write) |
| Conditional formatting | Yes | Yes (read/write) |
| Data validation | Yes | Yes (read/write) |
| Sheet protection | Yes | Yes (read/write) |
| Comments | Yes | Yes (read/write) |
| Hyperlinks | Yes | Yes (read/write) |
| Images / shapes | Yes | Yes (embedded images, shapes) |
| Tables (ListObject) | Yes | Yes |
| Charts | Yes | Yes (all definition types read/written and embedded; verified they open in Excel) |
| Pivot tables | Yes | Yes (aggregation, definitions read/written and embedded) |

## Security and performance

| Feature | Aspose.Cells | xlcompat |
|---|---|---|
| Password encryption | Yes | Yes |
| Digital signatures | Yes | Yes (own verification) |
| Streaming read | Yes | Yes |
| Streaming write | Yes | Yes |

## Summary

Where xlcompat is **ahead** of Aspose.Cells: OSS, free and zero external dependencies; dependency graph and circular-reference detection; measured Excel compatibility with Excel as the oracle.
Where Aspose.Cells is **ahead**: breadth of output formats (PDF/MHTML/XML ...), long-term maturity and commercial support.

## Gaps that were prioritized

1. Tables (ListObject) and structured references
2. Comments and hyperlinks
3. **Writing** conditional formatting, data validation and protection
4. Markdown / SpreadsheetML output
5. Password encryption
6. Streaming write
