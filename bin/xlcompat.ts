#!/usr/bin/env node
/**
 * xlcompat CLI。
 *
 *   xlcompat recalc <input> [--out <path>] [--locale <en-US|ja-JP>]
 *   xlcompat convert <input> <output>
 *   xlcompat eval "<formula>" [--file <path>] [--locale <en-US|ja-JP>]
 *   xlcompat functions
 *   xlcompat sheets <input>
 *   xlcompat cells <input> [--sheet <name>]
 *   xlcompat deps <input>
 *   xlcompat pivot <input> --row <col> --value <col> [--func sum] [--out <path>]
 *   xlcompat whatif <input> --formula <ref> --input <ref> --values "1,2,3"
 *   xlcompat encrypt <input> <output> --password <p>
 *   xlcompat decrypt <input> <output> --password <p>
 *   xlcompat sign <input> <output> --key <private.pem> --cert <cert.pem>
 *   xlcompat verify <input> --key <public.pem>
 *   xlcompat diff <a> <b>
 *   xlcompat styles <input> [--sheet <name>]
 *   xlcompat --help
 *
 * 外部パッケージは使わず、process.argv を自前で解析する。
 */

import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, extname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  FUNCTIONS,
  Sheet,
  Workbook,
  WorkbookEvaluator,
  buildDependencyGraph,
  computePivot,
  decryptXlsx,
  dirtyCells,
  encryptXlsx,
  evaluate,
  findCircularReferences,
  isEncrypted,
  parseFormula,
  parseChart,
  parsePivotTable,
  renderChart,
  planRecalc,
  readOds,
  readStyledXlsx,
  readXls,
  readXlsb,
  readXlsx,
  readXlsxStream,
  recalc,
  setLocale,
  sheetFromCsv,
  sheetToPdf,
  sheetToXps,
  signXlsx,
  toCsv,
  toHtml,
  toJson,
  toMarkdown,
  toMhtml,
  toSpreadsheetML,
  toTsv,
  verifyXlsxSignature,
  whatIf,
  writeOds,
  writeXls,
  writeXlsb,
  writeXlsx,
} from '../src/index.ts';
import type { CellAddress, ChartType, DocumentProperties, ExcelValue, PivotDefinition, PivotField } from '../src/index.ts';
import { XlError } from '../src/value.ts';
import { formatRef, parseRef } from '../src/sheet.ts';

const USAGE = `xlcompat - Excel-compatible calculation engine CLI

Usage:
  xlcompat [--locale <en-US|ja-JP>] <command> [options]

Global options:
  --locale <en-US|ja-JP>  Display locale. Can be given before or after the command.
  --json                 Output the result as JSON
                         (eval / cells / sheets / deps / pivot / styles / inspect / read).
  --help, -h             Show this usage.
  --version, -v          Show the version (from package.json).
  <command> --help       Show help for a command (e.g. eval --help).

Commands:
  xlcompat recalc <input> [--out <path>]
      Read a workbook and recalculate every formula.
      With --out, save using the extension's format (xlsx/ods/xls/xlsb/csv);
      otherwise print the resulting cells as "Sheet1!A1 = 123".

  xlcompat convert <input> <output>
      Detect the format and convert.
      Input:  xlsx, xlsm, ods, xls, xlsb, csv
      Output: xlsx, ods, xls, xlsb, csv, html, htm, mhtml, json, md, tsv, xml, pdf, xps

  xlcompat eval "<formula>" [--file <path>] [--array] [--json]
      Evaluate a formula and print the result.
      With --file, use the workbook's first sheet as the context.
      --array prints the result of an array-returning function as 2-D JSON
      (without it, only the top-left value is printed).

  xlcompat functions
      List the implemented functions, one per line.

  xlcompat sheets <input> [--json]
      List the sheet names.

  xlcompat cells <input> [--sheet <name>] [--json]
      List cells as "Sheet1!A1 = 123".
      Formulas are appended as " ( =SUM(...) )".

  xlcompat deps <input> [--dirty <cellRef>] [--json]
      Show each formula cell's precedents and any circular references.
      --dirty shows only the cells that need recalculation when the given cell changes.
      <cellRef> is "Sheet1!A1" or "A1" (first sheet).

  xlcompat read <input> [--stream] [--json]
      Read a workbook and print the cell count.
      --stream reads one cell at a time with readXlsxStream.

  xlcompat inspect <input> <sheet> <ref> [--json]
      Show one cell's value, formula, format and style (font, color).

  xlcompat pivot <input> --row <col> --value <col> [--func sum|count|average|min|max] [--out <path>] [--json]
      Pivot-aggregate the first sheet's data (first row is the header).
      <col> is a header name / column letters (A, B, ...) / 0-based column index.
      --row and --value can be repeated. Output is tab-separated.

  xlcompat whatif <input> --formula <ref> --input <ref> --values "1,2,3"
      Data table (one variable). Prints "input -> result" one line at a time.
      <ref> is "Sheet1!B2" or "B2" (first sheet).

  xlcompat encrypt <input> <output> --password <p>
      Encrypt an xlsx with a password.

  xlcompat decrypt <input> <output> --password <p>
      Decrypt a password-encrypted xlsx.

  xlcompat sign <input> <output> --key <private.pem> --cert <cert.pem>
      Digitally sign an xlsx.

  xlcompat verify <input> --key <public.pem>
      Verify the signature and print OK / NG (NG exits with code 1).

  xlcompat diff <a> <b>
      Recalculate two workbooks and show cell value differences.

  xlcompat styles <input> [--sheet <name>] [--json]
      Show cell styles (format code, bold, color).

  xlcompat build <spec.json> <output>
      Build a workbook from a JSON spec. The spec can use the full API
      (cell values, formulas, formats, fonts, fills, alignment, borders,
      rich text, comments, links, conditional formats, data validation,
      protection, merges, column widths, row heights, tables, charts,
      pivots, images, shapes, properties, ...).

  xlcompat chart parse <chart.xml> | chart render <definition.json>
      Read and write chart definitions.
`;

/** コマンド別ヘルプ (`xlcompat <command> --help`)。 */
const COMMAND_HELP: Record<string, string> = {
  recalc: `Usage: xlcompat recalc <input> [--out <path>] [--locale <en-US|ja-JP>]

Read a workbook and recalculate every formula.
  --out <path>  Save using the extension's format (xlsx/ods/xls/xlsb/csv, etc.).
                Without it, print as "Sheet1!A1 = 123".
  --json is not supported.`,
  convert: `Usage: xlcompat convert <input> <output>

Detect the format and convert.
  Input:  xlsx, xlsm, ods, xls, xlsb, csv
  Output: xlsx, ods, xls, xlsb, csv, html, htm, mhtml, json, md, tsv, xml, pdf, xps
  --json is not supported.`,
  eval: `Usage: xlcompat eval "<formula>" [--file <path>] [--array] [--json] [--locale <en-US|ja-JP>]

Evaluate a formula and print the result.
  --file <path>  Use the workbook's first sheet as the context.
  --array        Print the result of an array-returning function as 2-D JSON.
  --json         Print the result as JSON.`,
  functions: `Usage: xlcompat functions

List the implemented functions, one per line.
  --json is not supported.`,
  sheets: `Usage: xlcompat sheets <input> [--json]

List the sheet names.`,
  cells: `Usage: xlcompat cells <input> [--sheet <name>] [--json]

List cells as "Sheet1!A1 = 123".
  --sheet <name>  Show only the given sheet.
  --json          Print the result as JSON.`,
  deps: `Usage: xlcompat deps <input> [--dirty <cellRef>] [--json]

Show each formula cell's precedents and circular references.
  --dirty <cellRef>  Show only the cells that need recalculation when the given cell changes.
  --json             Print the result as JSON.`,
  read: `Usage: xlcompat read <input> [--stream] [--json]

Read a workbook and print the cell count.
  --stream  Read one cell at a time with readXlsxStream.
  --json    Print the result as JSON.`,
  inspect: `Usage: xlcompat inspect <input> <sheet> <ref> [--json]

Show one cell's value, formula, format and style.`,
  pivot: `Usage: xlcompat pivot <input> --row <col> --value <col> [--func sum|count|average|min|max] [--out <path>] [--json]

Pivot-aggregate the first sheet's data (first row is the header).
  --row / --value can be repeated.`,
  whatif: `Usage: xlcompat whatif <input> --formula <ref> --input <ref> --values "1,2,3"

Data table (one variable). Prints "input -> result" one line at a time.
  --json is not supported.`,
  encrypt: `Usage: xlcompat encrypt <input> <output> --password <p>

Encrypt an xlsx with a password.
  --json is not supported.`,
  decrypt: `Usage: xlcompat decrypt <input> <output> --password <p>

Decrypt a password-encrypted xlsx.
  --json is not supported.`,
  sign: `Usage: xlcompat sign <input> <output> --key <private.pem> --cert <cert.pem>

Digitally sign an xlsx.
  --json is not supported.`,
  verify: `Usage: xlcompat verify <input> --key <public.pem>

Verify the signature and print OK / NG (NG exits with code 1).
  --json is not supported.`,
  diff: `Usage: xlcompat diff <a> <b>

Recalculate two workbooks and show cell value differences.
  --json is not supported.`,
  styles: `Usage: xlcompat styles <input> [--sheet <name>] [--json]

Show cell styles (format code, bold, color).`,
  chart: `Usage: xlcompat chart parse <chart.xml>
       xlcompat chart render <definition.json>

Parse chart definition XML and print JSON (parse),
or generate XML from a JSON chart definition (render).`,
  build: `Usage: xlcompat build <spec.json> <output>

Build a workbook from a JSON spec and save it.
The spec can use the full API:
  properties, theme, date1904, activeSheet, names, externalValues,
  sheets[].cells (value/formula/format/font/fill/alignment/border/
    richText/comment/hyperlink),
  sheets[].merged/columnWidths/rowHeights/hidden/tabColor/freezePanes/
    autoFilter/pageSetup/protection/conditionalFormats/dataValidations/
    tables/charts/pivots/images/shapes`,
};

/** --json に対応しているコマンド。 */
const JSON_COMMANDS = new Set([
  'eval',
  'cells',
  'sheets',
  'deps',
  'pivot',
  'styles',
  'inspect',
  'read',
]);

interface ParsedArgs {
  positionals: string[];
  options: Map<string, string[]>;
}

/** 値を持たないフラグ (--json / --array / --stream)。 */
const BOOLEAN_OPTIONS = new Set(['json', 'array', 'stream']);

/** 引数を手動で分解する (位置引数 + --name value / --flag)。 */
function parseArgs(argv: string[], allowed: readonly string[]): ParsedArgs {
  const allowedOptions = new Set(allowed);
  const positionals: string[] = [];
  const options = new Map<string, string[]>();
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i] as string;
    if (arg.startsWith('--')) {
      const name = arg.slice(2);
      if (!allowedOptions.has(name)) {
        throw new Error(`Unknown option: ${arg}`);
      }
      let value = 'true';
      if (!BOOLEAN_OPTIONS.has(name)) {
        const next = argv[i + 1];
        if (next === undefined || next.startsWith('--')) {
          throw new Error(`${arg} requires a value`);
        }
        i++;
        value = next;
      }
      const list = options.get(name);
      if (list === undefined) options.set(name, [value]);
      else list.push(value);
    } else {
      positionals.push(arg);
    }
  }
  return { positionals, options };
}

/** オプションの最後の値を返す。 */
function opt(args: ParsedArgs, name: string): string | undefined {
  const list = args.options.get(name);
  return list === undefined ? undefined : list[list.length - 1];
}

/** オプションの全値を返す (繰り返し指定用)。 */
function optAll(args: ParsedArgs, name: string): string[] {
  return args.options.get(name) ?? [];
}

/** フラグが指定されたか。 */
function hasOpt(args: ParsedArgs, name: string): boolean {
  return args.options.has(name);
}

/** ExcelValue を JSON にできる形にする (エラーは { error: code })。 */
function valueToJson(value: ExcelValue): unknown {
  if (value instanceof XlError) return { error: value.code };
  return value;
}

/** 1 行の JSON を出力する。 */
function writeJson(value: unknown): void {
  process.stdout.write(`${JSON.stringify(value)}\n`);
}

/** --locale を適用する。 */
function applyLocale(args: ParsedArgs): void {
  const locale = opt(args, 'locale');
  if (locale === undefined) return;
  if (locale !== 'en-US' && locale !== 'ja-JP') {
    throw new Error(`--locale must be en-US or ja-JP: ${locale}`);
  }
  setLocale(locale);
}

/** 値 1 つを CLI 表示用の文字列にする。 */
function formatCell(value: ExcelValue): string {
  if (value === null) return '';
  if (value instanceof XlError) return value.code;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'number') return String(value);
  return value;
}

/** セル参照を (行, 列) 順で比較する。 */
function compareRefs(a: string, b: string): number {
  const ra = parseRef(a);
  const rb = parseRef(b);
  return ra.row - rb.row || ra.col - rb.col;
}

/** シートの非空セルを (行, 列) 順で返す。 */
function sortedCells(sheet: Sheet): [string, ExcelValue][] {
  return sheet
    .cellEntries()
    .filter(([, value]) => value !== null)
    .sort((a, b) => compareRefs(a[0], b[0]));
}

interface CellRecord {
  sheet: string;
  ref: string;
  value: ExcelValue;
  formula: string | undefined;
}

/** 全シートの値セルと数式セルを (シート, 行, 列) 順で集める。 */
function collectCells(workbook: Workbook): CellRecord[] {
  const out: CellRecord[] = [];
  for (const name of workbook.sheetNames()) {
    const sheet = workbook.getSheet(name);
    if (sheet === undefined) continue;
    const refs = new Set<string>();
    for (const [ref] of sheet.cellEntries()) refs.add(ref);
    for (const [ref] of sheet.formulaEntries()) refs.add(ref);
    for (const ref of [...refs].sort(compareRefs)) {
      out.push({ sheet: name, ref, value: sheet.get(ref), formula: sheet.getFormula(ref) });
    }
  }
  return out;
}

/** "Sheet1!A1" 形式のキー。 */
function cellKey(sheet: string, ref: string): string {
  return `${sheet}!${ref.replace(/\$/g, '').toUpperCase()}`;
}

/** 拡張子からワークブックを読む。 */
function loadWorkbook(path: string): Workbook {
  const ext = extname(path).toLowerCase();
  switch (ext) {
    case '.xlsx':
    case '.xlsm':
      return readXlsx(path).workbook;
    case '.ods':
      return readOds(path).workbook;
    case '.xlsb':
      return readXlsb(path).workbook;
    case '.xls':
      return readXls(path).workbook;
    case '.csv': {
      const workbook = new Workbook();
      workbook.addExistingSheet(sheetFromCsv(readFileSync(path, 'utf8')));
      return workbook;
    }
    default:
      throw new Error(`Unsupported input format: ${ext === '' ? path : ext}`);
  }
}

/** シートの使用範囲 (A1 から最大行・最大列まで)。空なら undefined。 */
function usedRange(sheet: Sheet): { from: string; to: string } | undefined {
  let maxRow = -1;
  let maxCol = -1;
  for (const [ref] of sheet.cellEntries()) {
    const { col, row } = parseRef(ref);
    if (row > maxRow) maxRow = row;
    if (col > maxCol) maxCol = col;
  }
  if (maxRow < 0 || maxCol < 0) return undefined;
  return { from: 'A1', to: formatRef(maxCol, maxRow) };
}

/** 先頭シートを CSV 文字列にする。 */
function workbookToCsv(workbook: Workbook): string {
  const firstName = workbook.sheetNames()[0];
  const sheet = firstName === undefined ? undefined : workbook.getSheet(firstName);
  if (sheet === undefined) return '';
  const range = usedRange(sheet);
  if (range === undefined) return '';
  return toCsv(sheet.getRange(range.from, range.to));
}

/** 拡張子に応じてワークブックを保存する。 */
function saveWorkbook(workbook: Workbook, path: string): void {
  const ext = extname(path).toLowerCase();
  switch (ext) {
    case '.xlsx':
    case '.xlsm':
      writeXlsx(workbook, path);
      return;
    case '.ods':
      writeOds(workbook, path);
      return;
    case '.xls':
      writeXls(workbook, path);
      return;
    case '.xlsb':
      writeXlsb(workbook, path);
      return;
    case '.csv':
      writeFileSync(path, workbookToCsv(workbook), 'utf8');
      return;
    case '.html':
    case '.htm':
      writeFileSync(path, toHtml(workbook), 'utf8');
      return;
    case '.mhtml':
    case '.mht':
      writeFileSync(path, toMhtml(workbook), 'utf8');
      return;
    case '.json':
      writeFileSync(path, toJson(workbook, { pretty: true }), 'utf8');
      return;
    case '.md':
    case '.markdown':
      writeFileSync(path, toMarkdown(workbook), 'utf8');
      return;
    case '.tsv':
      writeFileSync(path, toTsv(workbook), 'utf8');
      return;
    case '.xml':
      writeFileSync(path, toSpreadsheetML(workbook), 'utf8');
      return;
    case '.pdf':
      writeFileSync(path, sheetToPdf(workbook));
      return;
    case '.xps':
      writeFileSync(path, sheetToXps(workbook));
      return;
    default:
      throw new Error(`Unsupported output format: ${ext === '' ? path : ext}`);
  }
}

function commandRecalc(argv: string[]): void {
  const args = parseArgs(argv, ['out', 'json']);
  const input = args.positionals[0];
  if (input === undefined) throw new Error('recalc: <input> is required');
  applyLocale(args);

  const workbook = loadWorkbook(input);
  new WorkbookEvaluator(workbook, FUNCTIONS).recalcAll();

  const out = opt(args, 'out');
  if (out !== undefined) {
    saveWorkbook(workbook, out);
    return;
  }

  for (const name of workbook.sheetNames()) {
    const sheet = workbook.getSheet(name);
    if (sheet === undefined) continue;
    for (const [ref, value] of sortedCells(sheet)) {
      process.stdout.write(`${name}!${ref} = ${formatCell(value)}\n`);
    }
  }
}

function commandConvert(argv: string[]): void {
  const args = parseArgs(argv, ['json']);
  const input = args.positionals[0];
  const output = args.positionals[1];
  if (input === undefined) throw new Error('convert: <input> is required');
  if (output === undefined) throw new Error('convert: <output> is required');

  const workbook = loadWorkbook(input);
  saveWorkbook(workbook, output);
}

function commandEval(argv: string[]): void {
  const args = parseArgs(argv, ['file', 'array', 'json']);
  const raw = args.positionals[0];
  if (raw === undefined) throw new Error('eval: "<formula>" is required');
  applyLocale(args);

  const file = opt(args, 'file');
  let sheet: Sheet | undefined;
  let workbook: Workbook | undefined;
  if (file !== undefined) {
    workbook = loadWorkbook(file);
    new WorkbookEvaluator(workbook, FUNCTIONS).recalcAll();
    const firstName = workbook.sheetNames()[0];
    if (firstName !== undefined) sheet = workbook.getSheet(firstName);
  }

  const formula = raw.startsWith('=') ? raw : `=${raw}`;

  // --array: 配列を返す関数の結果を 2 次元 JSON で出力する
  if (hasOpt(args, 'array')) {
    const result = evaluate(parseFormula(formula), {
      sheet: sheet ?? new Sheet(),
      functions: FUNCTIONS,
      workbook,
    });
    const grid: ExcelValue[][] = Array.isArray(result) ? result : [[result]];
    writeJson(grid.map((row) => row.map(valueToJson)));
    return;
  }

  const value = recalc(formula, sheet, FUNCTIONS, workbook);
  if (hasOpt(args, 'json')) writeJson(valueToJson(value));
  else process.stdout.write(`${formatCell(value)}\n`);
}

function commandFunctions(argv: string[]): void {
  parseArgs(argv, ['json']);
  for (const name of [...FUNCTIONS.keys()].sort()) {
    process.stdout.write(`${name}\n`);
  }
}

function commandSheets(argv: string[]): void {
  const args = parseArgs(argv, ['json']);
  const input = args.positionals[0];
  if (input === undefined) throw new Error('sheets: <input> is required');
  const workbook = loadWorkbook(input);
  const names = workbook.sheetNames();
  if (hasOpt(args, 'json')) {
    writeJson(names);
    return;
  }
  for (const name of names) process.stdout.write(`${name}\n`);
}

function commandCells(argv: string[]): void {
  const args = parseArgs(argv, ['sheet', 'json']);
  const input = args.positionals[0];
  if (input === undefined) throw new Error('cells: <input> is required');
  const workbook = loadWorkbook(input);
  const sheetFilter = opt(args, 'sheet');
  if (sheetFilter !== undefined && !workbook.hasSheet(sheetFilter)) {
    throw new Error(`cells: sheet not found: ${sheetFilter}`);
  }

  const rows = collectCells(workbook).filter(
    (cell) => sheetFilter === undefined || cell.sheet === sheetFilter,
  );

  if (hasOpt(args, 'json')) {
    writeJson(
      rows.map((cell) => ({
        sheet: cell.sheet,
        ref: cell.ref,
        value: valueToJson(cell.value),
        formula: cell.formula === undefined ? null : cell.formula,
      })),
    );
    return;
  }

  for (const cell of rows) {
    const formula =
      cell.formula === undefined
        ? ''
        : ` (${cell.formula.startsWith('=') ? cell.formula : `=${cell.formula}`})`;
    process.stdout.write(`${cell.sheet}!${cell.ref} = ${formatCell(cell.value)}${formula}\n`);
  }
}

/** "Sheet1!A1" を (シート名, セル) に分ける (ソート用)。 */
function splitCellKey(key: string): { sheet: string; ref: string } {
  const bang = key.lastIndexOf('!');
  if (bang < 0) return { sheet: '', ref: key };
  return { sheet: key.slice(0, bang), ref: key.slice(bang + 1) };
}

function compareCellKeys(a: string, b: string): number {
  const ka = splitCellKey(a);
  const kb = splitCellKey(b);
  if (ka.sheet !== kb.sheet) return ka.sheet < kb.sheet ? -1 : 1;
  return compareRefs(ka.ref, kb.ref);
}

function commandDeps(argv: string[]): void {
  const args = parseArgs(argv, ['dirty', 'json']);
  const input = args.positionals[0];
  if (input === undefined) throw new Error('deps: <input> is required');
  const workbook = loadWorkbook(input);

  const cells: { sheet: string; ref: string; formula: string }[] = [];
  for (const name of workbook.sheetNames()) {
    const sheet = workbook.getSheet(name);
    if (sheet === undefined) continue;
    for (const [ref, formula] of sheet.formulaEntries()) {
      cells.push({ sheet: name, ref, formula });
    }
  }

  // --dirty: 指定セルが変わったときに再計算が必要なセルを計算順で表示する
  const dirtySpec = opt(args, 'dirty');
  if (dirtySpec !== undefined) {
    const defaultSheet = workbook.sheetNames()[0];
    if (defaultSheet === undefined) throw new Error('deps: no sheets in workbook');
    const address = parseCellAddress(dirtySpec, defaultSheet);
    if (!workbook.hasSheet(address.sheet)) {
      throw new Error(`deps: sheet not found: ${address.sheet}`);
    }
    const key = cellKey(address.sheet, address.ref);
    const plan = planRecalc(cells);
    const dirty = dirtyCells(plan, [key]);
    if (hasOpt(args, 'json')) writeJson(dirty);
    else for (const cell of dirty) process.stdout.write(`${cell}\n`);
    return;
  }

  const graph = buildDependencyGraph(cells);
  const circular = findCircularReferences(graph);
  const precedents: Record<string, string[]> = {};
  for (const key of [...graph.precedents.keys()].sort(compareCellKeys)) {
    precedents[key] = graph.precedents.get(key) ?? [];
  }

  if (hasOpt(args, 'json')) {
    writeJson({ precedents, circular });
    return;
  }

  for (const [key, targets] of Object.entries(precedents)) {
    process.stdout.write(`${key} -> ${targets.join(', ')}\n`);
  }
  for (const group of circular) {
    process.stdout.write(`circular reference: ${group.join(' <-> ')}\n`);
  }
}

const AGGREGATES = ['sum', 'count', 'average', 'min', 'max'] as const;
type Aggregate = (typeof AGGREGATES)[number];

/** 列指定 (ヘッダー名 / 列文字 / 0 始まりの番号) を列番号にする。 */
function resolveColumn(spec: string, header: ExcelValue[]): number {
  const trimmed = spec.trim();
  for (let i = 0; i < header.length; i++) {
    if (formatCell(header[i] as ExcelValue).trim() === trimmed) return i;
  }
  const upper = trimmed.toUpperCase();
  if (/^[A-Z]+$/.test(upper)) {
    let n = 0;
    for (const ch of upper) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }
  if (/^\d+$/.test(trimmed)) return Number(trimmed);
  throw new Error(`pivot: column not found: ${spec}`);
}

function commandPivot(argv: string[]): void {
  // ピボット定義 XML を解析する
  if (argv[0] === 'parse') {
    const input = argv[1];
    if (input === undefined) throw new Error('pivot parse: <pivotTable.xml> is required');
    const xml = readFileSync(input, 'utf8');
    const def = parsePivotTable(xml);
    if (def === undefined) throw new Error('pivot parse: not a pivot table definition');
    writeJson(def);
    return;
  }

  const args = parseArgs(argv, ['row', 'value', 'func', 'out', 'json']);
  const input = args.positionals[0];
  if (input === undefined) throw new Error('pivot: <input> is required');

  const rowSpecs = optAll(args, 'row');
  const valueSpecs = optAll(args, 'value');
  if (rowSpecs.length === 0) throw new Error('pivot: --row is required');
  if (valueSpecs.length === 0) throw new Error('pivot: --value is required');

  const funcName = (opt(args, 'func') ?? 'sum') as Aggregate;
  if (!AGGREGATES.includes(funcName)) {
    throw new Error(`pivot: --func must be one of ${AGGREGATES.join(', ')}: ${funcName}`);
  }

  const workbook = loadWorkbook(input);
  const firstName = workbook.sheetNames()[0];
  const sheet = firstName === undefined ? undefined : workbook.getSheet(firstName);
  if (sheet === undefined) throw new Error('pivot: no sheets in workbook');
  const range = usedRange(sheet);
  if (range === undefined) throw new Error('pivot: no data');

  const data = sheet.getRange(range.from, range.to);
  const header = data[0] ?? [];

  const fields: PivotField[] = [];
  for (const spec of rowSpecs) {
    const index = resolveColumn(spec, header);
    fields.push({ sourceIndex: index, name: formatCell(header[index] as ExcelValue), area: 'row' });
  }
  for (const spec of valueSpecs) {
    const index = resolveColumn(spec, header);
    fields.push({
      sourceIndex: index,
      name: formatCell(header[index] as ExcelValue),
      area: 'data',
      function: funcName,
    });
  }

  const result = computePivot(data, { fields });
  const rows = [result.header, ...result.rows];
  const text = hasOpt(args, 'json')
    ? `${JSON.stringify(rows.map((row) => row.map(valueToJson)))}\n`
    : `${rows.map((row) => row.map(formatCell).join('\t')).join('\n')}\n`;

  const out = opt(args, 'out');
  if (out !== undefined) writeFileSync(out, text, 'utf8');
  else process.stdout.write(text);
}

/** "Sheet1!B2" / "B2" をセルアドレスにする。 */
function parseCellAddress(text: string, defaultSheet: string): CellAddress {
  const bang = text.lastIndexOf('!');
  let sheet = defaultSheet;
  let ref = text;
  if (bang >= 0) {
    sheet = text.slice(0, bang);
    ref = text.slice(bang + 1);
  }
  if (sheet.startsWith("'") && sheet.endsWith("'")) {
    sheet = sheet.slice(1, -1).replace(/''/g, "'");
  }
  ref = ref.replace(/\$/g, '').toUpperCase();
  if (!/^[A-Z]+[0-9]+$/.test(ref)) throw new Error(`Invalid cell reference: ${text}`);
  return { sheet, ref };
}

/** "1,2,3" / "TRUE,abc" を値の配列にする。 */
function parseValueList(text: string): ExcelValue[] {
  return text.split(',').map((raw): ExcelValue => {
    const value = raw.trim();
    if (value === '') return null;
    if (/^true$/i.test(value)) return true;
    if (/^false$/i.test(value)) return false;
    if (/^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(value)) return Number(value);
    if (
      (value.startsWith('"') && value.endsWith('"')) ||
      (value.startsWith("'") && value.endsWith("'"))
    ) {
      return value.slice(1, -1);
    }
    return value;
  });
}

function commandWhatIf(argv: string[]): void {
  const args = parseArgs(argv, ['formula', 'input', 'values', 'json']);
  const input = args.positionals[0];
  if (input === undefined) throw new Error('whatif: <input> is required');
  const formulaSpec = opt(args, 'formula');
  const inputSpec = opt(args, 'input');
  const valuesSpec = opt(args, 'values');
  if (formulaSpec === undefined) throw new Error('whatif: --formula is required');
  if (inputSpec === undefined) throw new Error('whatif: --input is required');
  if (valuesSpec === undefined) throw new Error('whatif: --values is required');

  const workbook = loadWorkbook(input);
  const defaultSheet = workbook.sheetNames()[0];
  if (defaultSheet === undefined) throw new Error('whatif: no sheets in workbook');

  const formulaCell = parseCellAddress(formulaSpec, defaultSheet);
  const inputCell = parseCellAddress(inputSpec, defaultSheet);
  if (!workbook.hasSheet(formulaCell.sheet)) {
    throw new Error(`whatif: sheet not found: ${formulaCell.sheet}`);
  }
  if (!workbook.hasSheet(inputCell.sheet)) {
    throw new Error(`whatif: sheet not found: ${inputCell.sheet}`);
  }

  const values = parseValueList(valuesSpec);
  const results = whatIf(workbook, formulaCell, inputCell, values, FUNCTIONS);
  for (let i = 0; i < results.length; i++) {
    process.stdout.write(`${formatCell(values[i] ?? null)} -> ${formatCell(results[i] ?? null)}\n`);
  }
}

function commandEncrypt(argv: string[]): void {
  const args = parseArgs(argv, ['password', 'json']);
  const input = args.positionals[0];
  const output = args.positionals[1];
  const password = opt(args, 'password');
  if (input === undefined) throw new Error('encrypt: <input> is required');
  if (output === undefined) throw new Error('encrypt: <output> is required');
  if (password === undefined) throw new Error('encrypt: --password is required');

  const plain = readFileSync(input);
  const encrypted = encryptXlsx(plain, password);
  writeFileSync(output, encrypted);
}

function commandDecrypt(argv: string[]): void {
  const args = parseArgs(argv, ['password', 'json']);
  const input = args.positionals[0];
  const output = args.positionals[1];
  const password = opt(args, 'password');
  if (input === undefined) throw new Error('decrypt: <input> is required');
  if (output === undefined) throw new Error('decrypt: <output> is required');
  if (password === undefined) throw new Error('decrypt: --password is required');

  const encrypted = readFileSync(input);
  if (!isEncrypted(encrypted)) {
    throw new Error('decrypt: not an encrypted Office file');
  }
  const plain = decryptXlsx(encrypted, password);
  writeFileSync(output, plain);
}

function commandSign(argv: string[]): void {
  const args = parseArgs(argv, ['key', 'cert', 'json']);
  const input = args.positionals[0];
  const output = args.positionals[1];
  const key = opt(args, 'key');
  const cert = opt(args, 'cert');
  if (input === undefined) throw new Error('sign: <input> is required');
  if (output === undefined) throw new Error('sign: <output> is required');
  if (key === undefined) throw new Error('sign: --key is required');
  if (cert === undefined) throw new Error('sign: --cert is required');

  const signed = signXlsx(
    readFileSync(input),
    readFileSync(key, 'utf8'),
    readFileSync(cert, 'utf8'),
  );
  writeFileSync(output, signed);
}

function commandVerify(argv: string[]): void {
  const args = parseArgs(argv, ['key', 'json']);
  const input = args.positionals[0];
  const key = opt(args, 'key');
  if (input === undefined) throw new Error('verify: <input> is required');
  if (key === undefined) throw new Error('verify: --key is required');

  const ok = verifyXlsxSignature(readFileSync(input), readFileSync(key, 'utf8'));
  process.stdout.write(`${ok ? 'OK' : 'NG'}\n`);
  if (!ok) process.exitCode = 1;
}

/** 差分比較用のキー (型も区別する)。 */
function valueKey(value: ExcelValue): string {
  if (value === null) return 'null';
  if (value instanceof XlError) return `err:${value.code}`;
  if (typeof value === 'number') return `num:${Object.is(value, -0) ? 0 : value}`;
  if (typeof value === 'boolean') return `bool:${value}`;
  return `str:${value}`;
}

function commandDiff(argv: string[]): void {
  const args = parseArgs(argv, ['json']);
  const pathA = args.positionals[0];
  const pathB = args.positionals[1];
  if (pathA === undefined) throw new Error('diff: <a> is required');
  if (pathB === undefined) throw new Error('diff: <b> is required');

  const bookA = loadWorkbook(pathA);
  const bookB = loadWorkbook(pathB);
  new WorkbookEvaluator(bookA, FUNCTIONS).recalcAll();
  new WorkbookEvaluator(bookB, FUNCTIONS).recalcAll();

  const mapA = new Map<string, ExcelValue>();
  for (const cell of collectCells(bookA)) {
    if (cell.value !== null) mapA.set(cellKey(cell.sheet, cell.ref), cell.value);
  }
  const mapB = new Map<string, ExcelValue>();
  for (const cell of collectCells(bookB)) {
    if (cell.value !== null) mapB.set(cellKey(cell.sheet, cell.ref), cell.value);
  }

  const keys = new Set<string>([...mapA.keys(), ...mapB.keys()]);
  for (const key of [...keys].sort(compareCellKeys)) {
    const a = mapA.get(key);
    const b = mapB.get(key);
    const hasA = a !== undefined;
    const hasB = b !== undefined;
    if (hasA && hasB && valueKey(a) === valueKey(b)) continue;
    if (hasA && hasB) {
      process.stdout.write(`${key}: ${formatCell(a)} -> ${formatCell(b)}\n`);
    } else if (hasA) {
      process.stdout.write(`${key}: (only in a) ${formatCell(a)}\n`);
    } else {
      process.stdout.write(`${key}: (only in b) ${formatCell(b as ExcelValue)}\n`);
    }
  }
}

interface StyleRecord {
  sheet: string;
  ref: string;
  format: string;
  bold: boolean;
  italic: boolean;
  fontColor: string;
  fillColor: string;
  fontSize?: number;
  fontName?: string;
}

function commandStyles(argv: string[]): void {
  const args = parseArgs(argv, ['sheet', 'json']);
  const input = args.positionals[0];
  if (input === undefined) throw new Error('styles: <input> is required');
  const sheetFilter = opt(args, 'sheet');
  const ext = extname(input).toLowerCase();
  const records: StyleRecord[] = [];

  if (ext === '.xlsx' || ext === '.xlsm') {
    const styled = readStyledXlsx(input);
    if (sheetFilter !== undefined && !styled.workbook.hasSheet(sheetFilter)) {
      throw new Error(`styles: sheet not found: ${sheetFilter}`);
    }
    for (const cell of collectCells(styled.workbook)) {
      if (sheetFilter !== undefined && cell.sheet !== sheetFilter) continue;
      const style = styled.styleOf(cell.sheet, cell.ref);
      if (style === undefined) continue;
      records.push({
        sheet: cell.sheet,
        ref: cell.ref,
        format: style.formatCode,
        bold: style.bold,
        italic: style.italic,
        fontColor: style.fontColor ?? '',
        fillColor: style.fillColor ?? '',
        fontSize: style.fontSize,
        fontName: style.fontName,
      });
    }
  } else {
    const workbook = loadWorkbook(input);
    if (sheetFilter !== undefined && !workbook.hasSheet(sheetFilter)) {
      throw new Error(`styles: sheet not found: ${sheetFilter}`);
    }
    for (const cell of collectCells(workbook)) {
      if (sheetFilter !== undefined && cell.sheet !== sheetFilter) continue;
      const sheet = workbook.getSheet(cell.sheet);
      if (sheet === undefined) continue;
      const format = sheet.getFormat(cell.ref);
      const font = sheet.getFont(cell.ref);
      const fill = sheet.getFill(cell.ref);
      if (format === undefined && font === undefined && fill === undefined) continue;
      records.push({
        sheet: cell.sheet,
        ref: cell.ref,
        format: format ?? 'General',
        bold: font?.bold === true,
        italic: font?.italic === true,
        fontColor: font?.color ?? '',
        fillColor: fill?.color ?? '',
        fontSize: font?.size,
        fontName: font?.name,
      });
    }
  }

  if (hasOpt(args, 'json')) {
    writeJson(records);
    return;
  }
  for (const record of records) {
    process.stdout.write(
      `${record.sheet}!${record.ref}: format=${record.format} bold=${record.bold}` +
        ` italic=${record.italic} fontColor=${record.fontColor} fillColor=${record.fillColor}\n`,
    );
  }
}

function commandRead(argv: string[]): void {
  const args = parseArgs(argv, ['stream', 'json']);
  const input = args.positionals[0];
  if (input === undefined) throw new Error('read: <input> is required');

  if (hasOpt(args, 'stream')) {
    let count = 0;
    readXlsxStream(input, () => {
      count++;
    });
    if (hasOpt(args, 'json')) writeJson({ cells: count, stream: true });
    else process.stdout.write(`streamed cells: ${count}\n`);
    return;
  }

  const workbook = loadWorkbook(input);
  let count = 0;
  for (const name of workbook.sheetNames()) {
    const sheet = workbook.getSheet(name);
    if (sheet === undefined) continue;
    for (const [ref] of sheet.cellEntries()) {
      if (sheet.get(ref) !== null) count++;
    }
    count += [...sheet.formulaEntries()].length;
  }
  if (hasOpt(args, 'json')) writeJson({ cells: count, stream: false });
  else process.stdout.write(`cells: ${count}\n`);
}

interface InspectRecord {
  sheet: string;
  ref: string;
  value: unknown;
  formula: string | null;
  format: string;
  bold: boolean;
  italic: boolean;
  fontColor: string;
  fillColor: string;
  fontSize: number | null;
  fontName: string | null;
}

function commandInspect(argv: string[]): void {
  const args = parseArgs(argv, ['json']);
  const input = args.positionals[0];
  const sheetName = args.positionals[1];
  const rawRef = args.positionals[2];
  if (input === undefined) throw new Error('inspect: <input> is required');
  if (sheetName === undefined) throw new Error('inspect: <sheet> is required');
  if (rawRef === undefined) throw new Error('inspect: <ref> is required');

  const ref = rawRef.replace(/\$/g, '').toUpperCase();
  if (!/^[A-Z]+[0-9]+$/.test(ref)) throw new Error(`inspect: invalid cell reference: ${rawRef}`);

  const ext = extname(input).toLowerCase();
  let workbook: Workbook;
  let style: ReturnType<ReturnType<typeof readStyledXlsx>['styleOf']> = undefined;
  if (ext === '.xlsx' || ext === '.xlsm') {
    const styled = readStyledXlsx(input);
    workbook = styled.workbook;
    style = styled.styleOf(sheetName, ref);
  } else {
    workbook = loadWorkbook(input);
  }

  const sheet = workbook.getSheet(sheetName);
  if (sheet === undefined) throw new Error(`inspect: sheet not found: ${sheetName}`);

  const font = sheet.getFont(ref);
  const fill = sheet.getFill(ref);
  const record: InspectRecord = {
    sheet: sheetName,
    ref,
    value: valueToJson(sheet.get(ref)),
    formula: sheet.getFormula(ref) ?? null,
    format: sheet.getFormat(ref) ?? style?.formatCode ?? 'General',
    bold: font?.bold ?? style?.bold ?? false,
    italic: font?.italic ?? style?.italic ?? false,
    fontColor: style?.fontColor ?? font?.color ?? '',
    fillColor: style?.fillColor ?? fill?.color ?? '',
    fontSize: font?.size ?? style?.fontSize ?? null,
    fontName: font?.name ?? style?.fontName ?? null,
  };

  if (hasOpt(args, 'json')) {
    writeJson(record);
    return;
  }

  process.stdout.write(`${record.sheet}!${record.ref}\n`);
  process.stdout.write(`value: ${JSON.stringify(record.value)}\n`);
  process.stdout.write(`formula: ${record.formula ?? '(none)'}\n`);
  process.stdout.write(`format: ${record.format}\n`);
  process.stdout.write(`bold: ${record.bold}\n`);
  process.stdout.write(`italic: ${record.italic}\n`);
  process.stdout.write(`fontColor: ${record.fontColor}\n`);
  process.stdout.write(`fillColor: ${record.fillColor}\n`);
  if (record.fontName !== null) {
    process.stdout.write(`fontName: ${record.fontName}\n`);
  }
  if (record.fontSize !== null) {
    process.stdout.write(`fontSize: ${record.fontSize}\n`);
  }
}

function printUsage(): void {
  process.stdout.write(USAGE);
}

/** package.json の version を表示する。 */
function printVersion(): void {
  // ソース実行 (bin/) でも dist 実行 (dist/bin/) でも package.json を見つけられるよう上へ辿る
  let dir = dirname(fileURLToPath(import.meta.url));
  let pkgPath: string | undefined;
  for (let i = 0; i < 10; i++) {
    const candidate = join(dir, 'package.json');
    if (existsSync(candidate)) {
      pkgPath = candidate;
      break;
    }
    const parent = dirname(dir);
    if (parent === dir) break;
    dir = parent;
  }
  if (pkgPath === undefined) throw new Error('package.json not found');
  const pkg = JSON.parse(readFileSync(pkgPath, 'utf8')) as { version?: string };
  process.stdout.write(`${pkg.version ?? 'unknown'}\n`);
}

/** グローバル --locale を先頭・末尾どこからでも取り出す。 */
function takeGlobalLocale(argv: string[]): { argv: string[]; locale?: string } {
  const rest: string[] = [];
  let locale: string | undefined;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i] as string;
    if (arg === '--locale') {
      const next = argv[i + 1];
      if (next === undefined || next.startsWith('--')) {
        throw new Error('--locale requires a value');
      }
      locale = next;
      i++;
      continue;
    }
    rest.push(arg);
  }
  return { argv: rest, locale };
}

function main(argv: string[]): void {
  const global = takeGlobalLocale(argv);
  argv = global.argv;
  if (global.locale !== undefined) {
    if (global.locale !== 'en-US' && global.locale !== 'ja-JP') {
      throw new Error(`--locale must be en-US or ja-JP: ${global.locale}`);
    }
    setLocale(global.locale);
  }

  if (argv.length === 0) {
    printUsage();
    return;
  }
  const first = argv[0] as string;
  if (first === '--help' || first === '-h') {
    printUsage();
    return;
  }
  if (first === '--version' || first === '-v') {
    printVersion();
    return;
  }

  const command = first;
  const rest = argv.slice(1);

  // コマンド別ヘルプ (`xlcompat eval --help`)。
  if (rest.includes('--help') || rest.includes('-h')) {
    const help = COMMAND_HELP[command];
    if (help === undefined) printUsage();
    else process.stdout.write(`${help}\n`);
    return;
  }

  // --json 非対応コマンドでは黙って無視せずエラーにする。
  if (rest.includes('--json') && !JSON_COMMANDS.has(command) && COMMAND_HELP[command] !== undefined) {
    throw new Error(`${command}: --json is not supported for this command`);
  }

  switch (command) {
    case 'recalc':
      commandRecalc(rest);
      return;
    case 'convert':
      commandConvert(rest);
      return;
    case 'eval':
      commandEval(rest);
      return;
    case 'functions':
      commandFunctions(rest);
      return;
    case 'sheets':
      commandSheets(rest);
      return;
    case 'cells':
      commandCells(rest);
      return;
    case 'deps':
      commandDeps(rest);
      return;
    case 'read':
      commandRead(rest);
      return;
    case 'inspect':
      commandInspect(rest);
      return;
    case 'pivot':
      commandPivot(rest);
      return;
    case 'whatif':
      commandWhatIf(rest);
      return;
    case 'encrypt':
      commandEncrypt(rest);
      return;
    case 'decrypt':
      commandDecrypt(rest);
      return;
    case 'sign':
      commandSign(rest);
      return;
    case 'verify':
      commandVerify(rest);
      return;
    case 'diff':
      commandDiff(rest);
      return;
    case 'styles':
      commandStyles(rest);
      return;
    case 'chart':
      commandChart(rest);
      return;
    case 'build':
      commandBuild(rest);
      return;
    default:
      throw new Error(`Unknown command: ${command}\nRun --help to see available commands.`);
  }
}

// `xlcompat functions | head` のようにパイプが閉じられてもクラッシュしない。
process.stdout.on('error', (error) => {
  if ((error as NodeJS.ErrnoException).code === 'EPIPE') process.exit(0);
  throw error;
});

try {
  main(process.argv.slice(2));
} catch (error) {
  const message = error instanceof Error ? error.message : String(error);
  process.stderr.write(`error: ${message}\n`);
  process.exitCode = 1;
}

function commandChart(argv: string[]): void {
  const sub = argv[0];
  const input = argv[1];
  if (sub === 'parse') {
    if (input === undefined) throw new Error('chart parse: <chart.xml> is required');
    writeJson(parseChart(readFileSync(input, 'utf8')));
    return;
  }
  if (sub === 'render') {
    if (input === undefined) throw new Error('chart render: <definition.json> is required');
    const def = JSON.parse(readFileSync(input, 'utf8'));
    process.stdout.write(renderChart(def) + '\n');
    return;
  }
  throw new Error('chart: use "chart parse <chart.xml>" or "chart render <definition.json>"');
}

// ---------------------------------------------------------------------------
// build: JSON 仕様からワークブックを構築する (API の全機能を CLI から使うため)
// ---------------------------------------------------------------------------

interface BuildFont { bold?: boolean; italic?: boolean; underline?: boolean; size?: number; name?: string; color?: string }
interface BuildAlignment { horizontal?: 'left' | 'center' | 'right'; vertical?: 'top' | 'middle' | 'bottom'; wrapText?: boolean }
interface BuildBorder { top?: string; bottom?: string; left?: string; right?: string }
interface BuildCell {
  value?: ExcelValue;
  formula?: string;
  format?: string;
  font?: BuildFont;
  fill?: { color: string };
  alignment?: BuildAlignment;
  border?: BuildBorder;
  richText?: { text: string; bold?: boolean; italic?: boolean; underline?: boolean; size?: number; font?: string; color?: string }[];
  comment?: { author: string; text: string };
  hyperlink?: { target: string; display?: string };
}
interface BuildSheet {
  name?: string;
  hidden?: boolean;
  tabColor?: string;
  freezePanes?: string;
  autoFilter?: string;
  pageSetup?: { orientation?: 'portrait' | 'landscape'; paperSize?: number; fitToWidth?: number; printArea?: string };
  protection?: { sheet?: boolean; passwordHash?: string };
  columnWidths?: Record<string, number>;
  rowHeights?: Record<string, number>;
  autofit?: boolean;
  columnHidden?: number[];
  rowHidden?: number[];
  rowOutline?: Record<string, number>;
  merged?: string[];
  cells?: Record<string, BuildCell>;
  conditionalFormats?: { sqref: string; type: string; operator?: string; formulas: string[]; priority: number; dxfId?: number }[];
  dataValidations?: { sqref: string; type: string; operator?: string; formula1?: string; formula2?: string; allowBlank?: boolean; error?: string; prompt?: string }[];
  tables?: { name: string; displayName: string; ref: string; headerRowCount: number; totalsRowCount: number; columns: string[] }[];
  charts?: { type: ChartType; title: string | null; series: { nameRef: string | null; categoryRef: string | null; valueRef: string | null }[] }[];
  pivots?: PivotDefinition[];
  images?: { path: string; fromCol: number; fromRow: number; toCol: number; toRow: number }[];
  shapes?: { text: string; anchor: { fromCol: number; fromRow: number; toCol: number; toRow: number }; fillColor?: string }[];
}
interface BuildSpec {
  properties?: DocumentProperties;
  theme?: string;
  date1904?: boolean;
  activeSheet?: string;
  names?: Record<string, string>;
  externalValues?: { book: string; sheet: string; ref: string; value: ExcelValue }[];
  sheets?: BuildSheet[];
}

function commandBuild(argv: string[]): void {
  const input = argv[0];
  const output = argv[1];
  if (input === undefined || output === undefined) {
    throw new Error('build: <spec.json> <output> is required');
  }
  const spec = JSON.parse(readFileSync(input, 'utf8')) as BuildSpec;
  if (spec === null || typeof spec !== 'object' || Array.isArray(spec)) {
    throw new Error('build: spec must be a JSON object');
  }
  const allowedTop = new Set(['properties', 'theme', 'date1904', 'activeSheet', 'names', 'externalValues', 'sheets']);
  for (const key of Object.keys(spec)) {
    if (!allowedTop.has(key)) throw new Error(`build: unknown field: ${key}`);
  }
  if (spec.sheets !== undefined && !Array.isArray(spec.sheets)) {
    throw new Error('build: sheets must be an array');
  }
  for (const s of spec.sheets ?? []) {
    if (s === null || typeof s !== 'object' || Array.isArray(s)) {
      throw new Error('build: each sheet must be an object');
    }
    if (s.cells !== undefined && (s.cells === null || typeof s.cells !== 'object' || Array.isArray(s.cells))) {
      throw new Error('build: sheet.cells must be an object');
    }
  }
  const wb = new Workbook();

  if (spec.properties !== undefined) wb.setProperties(spec.properties);
  if (spec.theme !== undefined) wb.setTheme(spec.theme);
  if (spec.date1904 === true) wb.date1904 = true;
  for (const [name, ref] of Object.entries(spec.names ?? {})) wb.setName(name, ref);
  for (const e of spec.externalValues ?? []) wb.setExternalValue(e.book, e.sheet, e.ref, e.value);

  for (const sheetSpec of spec.sheets ?? []) {
    const sh = wb.addSheet(sheetSpec.name ?? 'Sheet1');
    applySheetSpec(sh, sheetSpec);
    applySheetObjects(sh, sheetSpec, wb, sh.name);
  }
  if (spec.activeSheet !== undefined) wb.setActiveSheet(spec.activeSheet);

  saveWorkbook(wb, output);
}

function applySheetSpec(sh: Sheet, s: BuildSheet): void {
  if (s.hidden === true) sh.setHidden(true);
  if (s.tabColor !== undefined) sh.setTabColor(s.tabColor);
  if (s.freezePanes !== undefined) sh.setFreezePanes(s.freezePanes);
  if (s.autoFilter !== undefined) sh.setAutoFilter(s.autoFilter);
  if (s.pageSetup !== undefined) sh.setPageSetup(s.pageSetup);
  if (s.protection !== undefined) sh.setProtection(s.protection);

  for (const [col, width] of Object.entries(s.columnWidths ?? {})) sh.setColumnWidth(Number(col), width);
  for (const [row, height] of Object.entries(s.rowHeights ?? {})) sh.setRowHeight(Number(row), height);
  for (const col of s.columnHidden ?? []) sh.setColumnHidden(col, true);
  for (const row of s.rowHidden ?? []) sh.setRowHidden(row, true);
  for (const [row, level] of Object.entries(s.rowOutline ?? {})) sh.setRowOutlineLevel(Number(row), level);
  for (const ref of s.merged ?? []) {
    const [from, to] = ref.split(':');
    if (from !== undefined && to !== undefined) sh.addMergedRange(from, to);
  }

  for (const [ref, cell] of Object.entries(s.cells ?? {})) {
    if (cell.formula !== undefined) sh.setFormula(ref, cell.formula);
    if (cell.value !== undefined) sh.set(ref, cell.value);
    if (cell.format !== undefined) sh.setFormat(ref, cell.format);
    if (cell.font !== undefined) sh.setFont(ref, cell.font);
    if (cell.fill !== undefined) sh.setFill(ref, cell.fill);
    if (cell.alignment !== undefined) sh.setAlignment(ref, cell.alignment);
    if (cell.border !== undefined) sh.setBorder(ref, cell.border);
    if (cell.richText !== undefined) sh.setRichText(ref, cell.richText);
    if (cell.comment !== undefined) sh.addComment({ ref, author: cell.comment.author, text: cell.comment.text });
    if (cell.hyperlink !== undefined) sh.addHyperlink({ ref, target: cell.hyperlink.target, display: cell.hyperlink.display });
  }

  for (const rule of s.conditionalFormats ?? []) sh.addConditionalFormat(rule);
  for (const dv of s.dataValidations ?? []) sh.addDataValidation(dv);

  if (s.autofit === true) sh.autofitColumns({ min: 8, max: 255 });
}

function applySheetObjects(sh: Sheet, s: BuildSheet, wb: Workbook, sheetName: string): void {
  for (const t of s.tables ?? []) wb.addTable({ ...t, sheet: sheetName });
  for (const c of s.charts ?? []) wb.addChart(c);
  for (const p of s.pivots ?? []) wb.addPivot(p);
  for (const img of s.images ?? []) {
    wb.addImageFromFile(img.path, { fromCol: img.fromCol, fromRow: img.fromRow, toCol: img.toCol, toRow: img.toRow }, sheetName);
  }
  for (const shape of s.shapes ?? []) {
    wb.addShape({ text: shape.text, anchor: shape.anchor, sheet: sheetName, fillColor: shape.fillColor });
  }
}
