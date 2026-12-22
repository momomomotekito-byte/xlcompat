# Changelog

All notable changes to this project are documented here.
This project follows [Semantic Versioning](https://semver.org/).

## [0.1.1] - 2026-12-21

### Fixed

- **The published package now works when installed from npm.** Version 0.1.0 shipped raw TypeScript, and Node refuses to strip types for files under `node_modules` (`ERR_UNSUPPORTED_NODE_MODULES_TYPE_STRIPPING`), so neither the API nor the CLI could be imported or run. The package now ships compiled JavaScript and `.d.ts` files from `dist/`.
- `xlcompat --version` now finds `package.json` whether the CLI runs from source (`bin/`) or from the built output (`dist/bin/`).

### Deprecated

- `0.1.0` is deprecated on npm. Use `0.1.1` or later.

## [0.1.0] - 2026-12-21

### Added

- Initial release: 466 Excel-compatible functions, XLSX/XLSB/XLS/XLSM/ODS/CSV read and write, HTML/JSON/Markdown/TSV/SpreadsheetML/MHTML/PDF (English and Japanese)/XPS export.
- Workbook features: multiple sheets, named ranges, recalculation graph, circular-reference detection, dynamic arrays and spill, `LET`/`LAMBDA`/`MAP`/`REDUCE`, structured table references, external links.
- Formatting: number formats, fonts and colors, fills, borders, alignment, column widths, row heights, merged cells, rich text.
- Objects: charts (all types), pivots, tables, images, shapes, comments, hyperlinks, conditional formatting, data validation, sheet protection.
- Security: AES-256 Agile Encryption, XMLDSig digital signatures.
- CLI with every feature available as a command, plus JSON `build` specs.
- Bindings for Python, Java, C#/.NET, Go and Rust in `bindings/`.
