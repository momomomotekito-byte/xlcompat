/**
 * xlcompat 公開 API の型宣言。
 *
 * 実装は src/index.ts が再エクスポートする各モジュールにある。
 * ここでは主要 API を手書きで宣言する。すべてを網羅するものではない。
 */

// ---------------------------------------------------------------------------
// 値モデル
// ---------------------------------------------------------------------------

export type ExcelErrorCode =
  | '#NULL!'
  | '#DIV/0!'
  | '#VALUE!'
  | '#REF!'
  | '#NAME?'
  | '#NUM!'
  | '#N/A'
  | '#SPILL!';

/** Excel のエラー値。コードだけを持つ不変オブジェクト。 */
export class XlError {
  readonly code: ExcelErrorCode;
  constructor(code: ExcelErrorCode);
  toString(): string;
}

export type ExcelValue = number | string | boolean | XlError | null;

export const ERR: {
  readonly NULL: () => XlError;
  readonly DIV0: () => XlError;
  readonly VALUE: () => XlError;
  readonly REF: () => XlError;
  readonly NAME: () => XlError;
  readonly NUM: () => XlError;
  readonly NA: () => XlError;
};

export function isError(v: ExcelValue): v is XlError;

// ---------------------------------------------------------------------------
// 評価
// ---------------------------------------------------------------------------

/** 関数の引数。スカラーまたは範囲・配列。 */
export type ArgValue = ExcelValue | ExcelValue[][];

/** 引数の由来。セル参照由来かリテラルかを区別する。 */
export interface ArgMeta {
  fromRef: boolean;
  ref?: string;
}

export type FunctionImpl = (args: ArgValue[], meta?: ArgMeta[]) => ExcelValue;

export interface EvalContext {
  sheet: Sheet;
  functions: ReadonlyMap<string, FunctionImpl>;
  workbook?: Workbook;
  locals?: ReadonlyMap<string, ArgValue>;
}

export const FUNCTIONS: ReadonlyMap<string, FunctionImpl>;

export function recalc(
  formula: string,
  sheet?: Sheet,
  functions?: ReadonlyMap<string, FunctionImpl>,
  workbook?: Workbook,
): ExcelValue;

export function recalcArray(
  formula: string,
  sheet?: Sheet,
  functions?: ReadonlyMap<string, FunctionImpl>,
  workbook?: Workbook,
): ArgValue;

export function recalcWorkbook(
  workbook: Workbook,
  functions?: ReadonlyMap<string, FunctionImpl>,
): { errors: number };

export class WorkbookEvaluator {
  constructor(source: Workbook | Sheet, functions: ReadonlyMap<string, FunctionImpl>);
  recalcAll(): { errors: number };
}

// ---------------------------------------------------------------------------
// 数式の構文木
// ---------------------------------------------------------------------------

export type Node =
  | { kind: 'number'; value: number }
  | { kind: 'string'; value: string }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error'; code: string }
  | { kind: 'ref'; ref: string; sheet?: string; book?: string }
  | { kind: 'range'; from: string; to: string; sheet?: string; book?: string }
  | { kind: 'name'; name: string }
  | { kind: 'structured'; table: string; selector: string }
  | { kind: 'array'; rows: Node[][] }
  | { kind: 'spill'; ref: Node }
  | { kind: 'implicit'; expr: Node }
  | { kind: 'missing' }
  | { kind: 'func'; name: string; args: Node[] }
  | { kind: 'apply'; callee: Node; args: Node[] }
  | { kind: 'unary'; op: '-' | '+'; expr: Node }
  | { kind: 'percent'; expr: Node }
  | { kind: 'binary'; op: string; left: Node; right: Node };

export interface Token {
  type: string;
  value: string;
  pos: number;
}

export function parseFormula(input: string): Node;
export function tokenize(input: string): Token[];
export function serializeFormula(node: Node): string;
export function evaluate(node: Node, ctx: EvalContext): ArgValue;

// ---------------------------------------------------------------------------
// シートとブック
// ---------------------------------------------------------------------------

export class Sheet {
  readonly name: string;
  constructor(name?: string);
  set(ref: string, value: ExcelValue): void;
  get(ref: string): ExcelValue;
  setFormula(ref: string, formula: string): void;
  getFormula(ref: string): string | undefined;
  formulaEntries(): [string, string][];
  cellEntries(): [string, ExcelValue][];
  getRange(from: string, to: string): ExcelValue[][];
  setFormat(ref: string, formatCode: string): void;
  getFormat(ref: string): string | undefined;
  formatEntries(): [string, string][];
  addMergedRange(from: string, to: string): void;
  get mergedRanges(): string[];
  setColumnWidth(col: number, width: number): void;
  getColumnWidth(col: number): number | undefined;
  setRowHeight(row: number, height: number): void;
  getRowHeight(row: number): number | undefined;
  setHidden(hidden: boolean): void;
  isHidden(): boolean;
  setFreezePanes(ref: string): void;
  getFreezePanes(): string | undefined;
  setTabColor(color: string): void;
  getTabColor(): string | undefined;
}

export class Workbook {
  date1904: boolean;
  addSheet(name: string): Sheet;
  addExistingSheet(sheet: Sheet): void;
  getSheet(name: string): Sheet | undefined;
  hasSheet(name: string): boolean;
  sheetNames(): string[];
  get activeSheet(): Sheet | undefined;
  setActiveSheet(name: string): void;
  get activeSheetName(): string | undefined;
  setName(name: string, ref: string): void;
  getName(name: string): string | undefined;
  nameEntries(): [string, string][];
  setExternalValue(book: string, sheet: string, ref: string, value: ExcelValue): void;
  getExternalValue(book: string, sheet: string | undefined, ref: string): ExcelValue | undefined;
}

// ---------------------------------------------------------------------------
// xlsx / xls / xlsb / ods の読み書き
// ---------------------------------------------------------------------------

export interface XlsxWorkbook {
  workbook: Workbook;
  sheet: Sheet;
  formulas: Map<string, string>;
  styleIds: Map<string, number>;
  vbaProject?: Buffer;
}

export interface StreamCell {
  sheet: string;
  ref: string;
  value: ExcelValue;
  formula: string | null;
}

export interface OdsWorkbook {
  workbook: Workbook;
  sheet: Sheet;
  formulas: Map<string, string>;
}

export interface XlsReadResult {
  workbook: Workbook;
  sheet: Sheet;
  formulas: Map<string, string>;
}

export interface XlsbWorkbook {
  workbook: Workbook;
  sheet: Sheet;
  formulas: Map<string, string>;
}

export function readXlsx(path: string): XlsxWorkbook;
export function readXlsxBuffer(buf: Buffer): XlsxWorkbook;
export function readXlsxStream(path: string, onCell: (cell: StreamCell) => void): void;
export function writeXlsx(workbook: Workbook, path: string): void;
export function writeXlsxBuffer(workbook: Workbook): Buffer;

export function readXls(path: string): XlsReadResult;
export function readXlsBuffer(buf: Buffer): XlsReadResult;
export function writeXls(workbook: Workbook, path: string): void;
export function writeXlsBuffer(workbook: Workbook): Buffer;

export function readXlsb(path: string): XlsbWorkbook;
export function readXlsbBuffer(buf: Buffer): XlsbWorkbook;
export function writeXlsb(workbook: Workbook, path: string): void;
export function writeXlsbBuffer(workbook: Workbook): Buffer;

export function readOds(path: string): OdsWorkbook;
export function readOdsBuffer(buf: Buffer): OdsWorkbook;
export function writeOds(workbook: Workbook, path: string): void;
export function writeOdsBuffer(workbook: Workbook): Buffer;
export function excelFormulaToOdf(formula: string): string;

export class XlsxStreamWriter {
  constructor(path: string, sheetName?: string);
  writeCell(ref: string, value: ExcelValue): void;
  close(): void;
}

// ---------------------------------------------------------------------------
// CSV
// ---------------------------------------------------------------------------

export interface ParseCsvOptions {
  delimiter?: string;
  inferTypes?: boolean;
  emptyAs?: 'null' | 'empty' | 'zero';
  errorLiterals?: boolean;
}

export interface ToCsvOptions {
  delimiter?: string;
  eol?: string;
}

export function parseCsv(text: string, options?: ParseCsvOptions): ExcelValue[][];
export function toCsv(rows: ExcelValue[][], options?: ToCsvOptions): string;
export function sheetFromCsv(text: string, name?: string, options?: ParseCsvOptions): Sheet;
export function sheetToCsv(
  sheet: Sheet,
  range: { from: string; to: string },
  options?: ToCsvOptions,
): string;

// ---------------------------------------------------------------------------
// 出力
// ---------------------------------------------------------------------------

export interface ToHtmlOptions {
  sheet?: string;
}

export interface ToJsonOptions {
  sheet?: string;
}

export interface ToMarkdownOptions {
  sheet?: string;
}

export interface ToTsvOptions {
  sheet?: string;
}

export function toHtml(workbook: Workbook, options?: ToHtmlOptions): string;
export function toJson(workbook: Workbook, options?: ToJsonOptions): string;
export function toMarkdown(workbook: Workbook, options?: ToMarkdownOptions): string;
export function toTsv(workbook: Workbook, options?: ToTsvOptions): string;
export function toSpreadsheetML(workbook: Workbook): string;
export function toMhtml(workbook: Workbook, options?: { sheet?: string }): string;
export function escapeHtml(text: string): string;
export function formatValue(value: ExcelValue, formatCode: string): string;

export function sheetToPdf(
  workbook: Workbook,
  options?: { sheet?: string; landscape?: boolean },
): Buffer;
export function sheetToPdfJa(
  workbook: Workbook,
  options?: { sheet?: string; fontPath?: string; landscape?: boolean },
): Buffer;
export function sheetToXps(
  workbook: Workbook,
  options?: { sheet?: string; landscape?: boolean },
): Buffer;

// ---------------------------------------------------------------------------
// 依存関係と再計算計画
// ---------------------------------------------------------------------------

export interface CellRef {
  sheet: string;
  ref: string;
}

export type RefKind = 'cell' | 'range' | 'name';

export interface ExtractedRef {
  kind: RefKind;
  sheet: string;
  from: string;
  to: string;
}

export interface FormulaRefs {
  sheet: string;
  ref: string;
  refs: ExtractedRef[];
}

export interface DependencyGraph {
  precedents: Map<string, string[]>;
  dependents: Map<string, string[]>;
  allRefs: Map<string, ExtractedRef[]>;
}

export function extractRefs(node: Node, defaultSheet?: string): ExtractedRef[];
export function buildDependencyGraph(
  cells: { sheet: string; ref: string; formula: string }[],
): DependencyGraph;
export function findCircularReferences(
  graph: Pick<DependencyGraph, 'precedents' | 'dependents'>,
): string[][];

export interface RecalcPlan {
  order: string[];
  circular: string[][];
  volatile: string[];
}

export function planRecalc(
  cells: { sheet: string; ref: string; formula: string }[],
): RecalcPlan;
export function dirtyCells(plan: RecalcPlan, changed: string[]): string[];

// ---------------------------------------------------------------------------
// ピボット・グラフ・テーブル
// ---------------------------------------------------------------------------

export type PivotArea = 'row' | 'column' | 'page' | 'data' | 'hidden';

export interface PivotField {
  name: string;
  area: PivotArea;
  aggregate?: string;
}

export interface PivotDefinition {
  source: string;
  fields: PivotField[];
  name?: string;
}

export interface PivotResult {
  rows: ExcelValue[][];
  rowFields: string[];
  columnFields: string[];
  dataFields: string[];
}

export interface PivotOptions {
  grandTotals?: boolean;
}

export function computePivot(
  data: ExcelValue[][],
  def: PivotDefinition,
  options?: PivotOptions,
): PivotResult;
export function parsePivotTable(xml: string): PivotDefinition | undefined;

export type ChartType = 'bar' | 'column' | 'line' | 'pie' | 'scatter' | 'area' | 'unknown';

export interface ChartSeries {
  name: string | null;
  categories: string | null;
  values: string | null;
}

export interface ChartDefinition {
  type: ChartType;
  title?: string;
  series: ChartSeries[];
}

export function parseChart(xml: string): ChartDefinition;
export function renderChart(def: ChartDefinition): string;
export function seriesFromRange(
  sheetName: string,
  nameCell: string,
  categoryRange: string,
  valueRange: string,
): ChartSeries;

export interface TableDefinition {
  name: string;
  ref: string;
  headerRowCount?: number;
  columns?: string[];
}

export function isValidTableName(name: string): boolean;
export function resolveTableSelection(
  def: TableDefinition,
  selector: string,
): { from: string; to: string } | undefined;

// ---------------------------------------------------------------------------
// スタイルと付加情報
// ---------------------------------------------------------------------------

export interface CellStyle {
  numFmtId?: number;
  fontId?: number;
  fillId?: number;
  borderId?: number;
}

export function parseStyles(stylesXml: string): {
  styles: CellStyle[];
  byId: (id: number) => CellStyle | undefined;
};
export function cellStyleId(cellAttrs: Record<string, string>): number;
export function readStyledXlsx(path: string): {
  workbook: Workbook;
  styleOf(sheet: string, ref: string): CellStyle | undefined;
};
export function readStyles(path: string): {
  styles: CellStyle[];
  byId: (id: number) => CellStyle | undefined;
};

export interface ConditionalFormat {
  range: string;
  type: string;
  formula?: string;
}

export interface DataValidation {
  range: string;
  type: string;
  formula1?: string;
  formula2?: string;
}

export interface SheetProtection {
  sheet?: boolean;
  password?: string;
  objects?: boolean;
  scenarios?: boolean;
}

export function parseConditionalFormats(sheetXml: string): ConditionalFormat[];
export function parseDataValidations(sheetXml: string): DataValidation[];
export function parseSheetProtection(sheetXml: string): SheetProtection;

// ---------------------------------------------------------------------------
// セキュリティ
// ---------------------------------------------------------------------------

export function isEncrypted(buf: Buffer): boolean;
export function encryptXlsx(plain: Buffer, password: string): Buffer;
export function decryptXlsx(encrypted: Buffer, password: string): Buffer;
export function signXlsx(buffer: Buffer, privateKeyPem: string, certPem: string): Buffer;
export function verifyXlsxSignature(buffer: Buffer, publicKeyPem: string): boolean;

// ---------------------------------------------------------------------------
// その他
// ---------------------------------------------------------------------------

export type Locale = 'en-US' | 'ja-JP';

export function setLocale(locale: Locale): void;
export function getLocale(): Locale;

export interface CellAddress {
  sheet: string;
  ref: string;
}

export function whatIf(
  workbook: Workbook,
  formulaCell: CellAddress,
  inputCell: CellAddress,
  values: ExcelValue[],
  functions: ReadonlyMap<string, FunctionImpl>,
): ExcelValue[];
export function whatIf2D(
  workbook: Workbook,
  formulaCell: CellAddress,
  rowInput: CellAddress,
  rowValues: ExcelValue[],
  colInput: CellAddress,
  colValues: ExcelValue[],
  functions: ReadonlyMap<string, FunctionImpl>,
): ExcelValue[][];

export function encodePtgs(node: Node, valueMode?: boolean): Buffer | null;
export function decodePtgs(rgce: Buffer): Node;
