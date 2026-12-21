/**
 * 最小限の .ods (OpenDocument Spreadsheet) リーダー。
 *
 * - ZIP と XML の展開は xlsx リーダーの readZip / parseXml を再利用する
 * - content.xml の table:table / table:table-row / table:table-cell を走査する
 * - 値 (float / percentage / currency / string / boolean / date) と数式を読む
 * - ODF 形式の数式 (of:=SUM([.A1:.A3])) は可能な範囲で Excel 形式に直す
 *
 * 外部依存なし。
 */

import { readFileSync } from 'node:fs';
import { readZip, parseXml } from './xlsx.ts';
import type { XmlElement } from './xlsx.ts';
import { Workbook } from './workbook.ts';
import { Sheet, formatRef } from './sheet.ts';
import type { ExcelValue } from './value.ts';

// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------

export interface OdsWorkbook {
  /** ブック全体 (複数シート・日付システム) */
  workbook: Workbook;
  /** 最初のシート */
  sheet: Sheet;
  /** 最初のシートの "A1" -> "=SUM(...)" */
  formulas: Map<string, string>;
}

export function readOds(path: string): OdsWorkbook {
  return readOdsBuffer(readFileSync(path));
}

export function readOdsBuffer(buf: Buffer): OdsWorkbook {
  const zip = readZip(buf);
  const content = zip.get('content.xml');
  if (!content) throw new Error('ods: content.xml not found');

  const workbook = new Workbook();

  // settings.xml の IsDate1904 を尊重する (無ければ 1900 システム)
  const settings = zip.get('settings.xml');
  if (settings) workbook.date1904 = readDate1904(settings.toString('utf8'));

  const root = parseXml(content.toString('utf8'));
  const spreadsheet = findSpreadsheet(root);
  if (!spreadsheet) throw new Error('ods: office:spreadsheet not found');

  let firstSheet: Sheet | undefined;
  let index = 0;

  for (const table of childElements(spreadsheet, 'table:table')) {
    index++;
    const name = table.attrs['table:name'] ?? `Sheet${index}`;
    const sheet = new Sheet(name);

    const rows: XmlElement[] = [];
    collectRows(table, rows);
    readRows(rows, sheet, workbook.date1904);

    workbook.addExistingSheet(sheet);
    if (!firstSheet) firstSheet = sheet;
  }

  if (!firstSheet) throw new Error('ods: no readable sheets');

  const formulas = new Map<string, string>(firstSheet.formulaEntries());
  return { workbook, sheet: firstSheet, formulas };
}

// ---------------------------------------------------------------------------
// XML 走査ユーティリティ
// ---------------------------------------------------------------------------

function childElements(el: XmlElement, name?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c !== 'string' && (name === undefined || c.name === name)) out.push(c);
  }
  return out;
}

function collectElements(el: XmlElement, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c === 'string') continue;
    if (c.name === name) out.push(c);
    out.push(...collectElements(c, name));
  }
  return out;
}

function findSpreadsheet(root: XmlElement): XmlElement | undefined {
  const found = collectElements(root, 'office:spreadsheet');
  return found[0];
}

/** table:table 直下、および header-rows / row-group / rows の中の行を集める。 */
function collectRows(el: XmlElement, out: XmlElement[]): void {
  const containers = new Set([
    'table:table-header-rows',
    'table:table-row-group',
    'table:table-rows',
  ]);
  for (const c of el.children) {
    if (typeof c === 'string') continue;
    if (c.name === 'table:table-row') out.push(c);
    else if (containers.has(c.name)) collectRows(c, out);
  }
}

/** text:p / text:s / text:tab / text:line-break を考慮したインラインテキスト。 */
function inlineText(el: XmlElement): string {
  let out = '';
  for (const c of el.children) {
    if (typeof c === 'string') {
      out += c;
    } else if (c.name === 'text:s') {
      out += ' '.repeat(Number(c.attrs['text:c'] ?? 1));
    } else if (c.name === 'text:tab') {
      out += '\t';
    } else if (c.name === 'text:line-break') {
      out += '\n';
    } else {
      out += inlineText(c);
    }
  }
  return out;
}

function cellText(el: XmlElement): string {
  const paragraphs = collectElements(el, 'text:p');
  if (paragraphs.length === 0) return inlineText(el).trim();
  return paragraphs.map(inlineText).join('\n');
}

// ---------------------------------------------------------------------------
// 値の変換
// ---------------------------------------------------------------------------

const MS_PER_DAY = 86_400_000;
/** 1900 日付システムのシリアル 0 に対応する UTC 日時 (1899-12-30)。 */
const EPOCH_1900 = Date.UTC(1899, 11, 30);
/** 1904 日付システムとの差 (1904-01-01 は 1900 システムで 1462)。 */
const OFFSET_1904 = 1462;

/** ISO 8601 の日付/日時を Excel のシリアル値にする。 */
export function dateValueToSerial(value: string, date1904 = false): number | undefined {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?)?/.exec(value);
  if (!m) return undefined;
  const [, y, mo, d, h, mi, s, frac] = m;
  const ms =
    Date.UTC(Number(y), Number(mo) - 1, Number(d), Number(h ?? 0), Number(mi ?? 0), Number(s ?? 0)) +
    (frac ? Number(`0.${frac}`) * 1000 : 0);
  let days = (ms - EPOCH_1900) / MS_PER_DAY;
  // Excel の 1900-02-29 (存在しない日) の分を補正する
  if (days < 61) days -= 1;
  return date1904 ? days - OFFSET_1904 : days;
}

/** ISO 8601 の期間 (PT1H30M) を日の小数にする。 */
function durationToSerial(value: string): number | undefined {
  const m = /^P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?)?$/.exec(value);
  if (!m || value === 'P') return undefined;
  const days = Number(m[1] ?? 0);
  const hours = Number(m[2] ?? 0);
  const minutes = Number(m[3] ?? 0);
  const seconds = Number(m[4] ?? 0);
  return days + hours / 24 + minutes / 1440 + seconds / 86400;
}

function cellValue(el: XmlElement, date1904: boolean): ExcelValue | undefined {
  const type = el.attrs['office:value-type'];
  switch (type) {
    case 'float':
    case 'percentage':
    case 'currency': {
      const raw = el.attrs['office:value'];
      if (raw === undefined) return undefined;
      const n = Number(raw);
      return Number.isNaN(n) ? undefined : n;
    }
    case 'boolean':
      return el.attrs['office:boolean-value'] === 'true';
    case 'date': {
      const raw = el.attrs['office:date-value'];
      return raw === undefined ? undefined : dateValueToSerial(raw, date1904);
    }
    case 'time': {
      const raw = el.attrs['office:time-value'];
      return raw === undefined ? undefined : durationToSerial(raw);
    }
    case 'string':
      return cellText(el);
    default:
      return undefined;
  }
}

// ---------------------------------------------------------------------------
// 数式 (ODF -> Excel)
// ---------------------------------------------------------------------------

interface OdfRef {
  sheet: string | undefined;
  cell: string;
}

function parseOdfRefPart(part: string): OdfRef {
  const p = part.trim();
  if (p.startsWith('.')) return { sheet: undefined, cell: p.slice(1) };
  const dot = p.lastIndexOf('.');
  if (dot < 0) return { sheet: undefined, cell: p };
  let sheet = p.slice(0, dot);
  if (sheet.startsWith('$')) sheet = sheet.slice(1);
  return { sheet: sheet === '' ? undefined : sheet, cell: p.slice(dot + 1) };
}

function convertBracketRef(inner: string): string {
  const parts = inner.split(':');
  const first = parseOdfRefPart(parts[0] ?? '');
  let out = (first.sheet ? `${first.sheet}!` : '') + first.cell;
  if (parts.length > 1) {
    const second = parseOdfRefPart(parts.slice(1).join(':'));
    // 範囲の 2 つ目は 1 つ目と同じシートを指すのが通常
    out += `:${second.cell}`;
  }
  return out;
}

/** 文字列リテラルを避けながら ; を , に置き換える。 */
function convertSeparators(formula: string): string {
  let out = '';
  let inString = false;
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!;
    if (ch === '"') {
      inString = !inString;
      out += ch;
    } else if (!inString && ch === ';') {
      out += ',';
    } else {
      out += ch;
    }
  }
  return out;
}

/**
 * ODF 数式を Excel 形式に変換する。完全な変換は狙わず、
 * 参照 ([.A1], [.A1:.A3], [Sheet2.A1]) と引数区切り (; -> ,) を直す。
 */
export function odfFormulaToExcel(formula: string): string | undefined {
  let f = formula.trim();
  if (f === '') return undefined;
  if (f.startsWith('of:=')) f = f.slice(4);
  else if (f.startsWith('of:')) f = f.slice(3);
  else if (f.startsWith('=')) f = f.slice(1);

  f = f.replace(/\[([^\]]*)\]/g, (_m, inner: string) => convertBracketRef(inner));
  f = convertSeparators(f);
  f = f.replace(/\b(TRUE|FALSE)\(\)/gi, (_m, word: string) => word.toUpperCase());

  return `=${f}`;
}

// ---------------------------------------------------------------------------
// 行・セルの読み取り
// ---------------------------------------------------------------------------

/** 繰り返し指定の上限 (壊れた/巨大な ODS でも暴走しないように)。 */
const MAX_REPEAT = 1024;

function repeatCount(el: XmlElement, attr: string): number {
  const raw = el.attrs[attr];
  if (raw === undefined) return 1;
  const n = Number(raw);
  return Number.isFinite(n) && n > 0 ? Math.floor(n) : 1;
}

function readRows(rows: XmlElement[], sheet: Sheet, date1904: boolean): void {
  let rowIndex = 0;
  for (const row of rows) {
    const rowRepeat = repeatCount(row, 'table:number-rows-repeated');
    const copies = Math.min(rowRepeat, MAX_REPEAT);
    for (let r = 0; r < copies; r++) {
      readRow(row, sheet, rowIndex + r, date1904);
    }
    rowIndex += rowRepeat;
  }
}

function readRow(row: XmlElement, sheet: Sheet, rowIndex: number, date1904: boolean): void {
  let col = 0;
  for (const cell of childElements(row)) {
    if (cell.name !== 'table:table-cell' && cell.name !== 'table:covered-table-cell') continue;

    const colRepeat = repeatCount(cell, 'table:number-columns-repeated');
    const formula = cell.attrs['table:formula'];
    const excelFormula = formula === undefined ? undefined : odfFormulaToExcel(formula);
    const value = cellValue(cell, date1904);
    const copies = Math.min(colRepeat, MAX_REPEAT);

    if (excelFormula !== undefined || value !== undefined) {
      for (let c = 0; c < copies; c++) {
        const ref = formatRef(col + c, rowIndex);
        if (excelFormula !== undefined) sheet.setFormula(ref, excelFormula);
        if (value !== undefined) sheet.set(ref, value);
      }
    }
    col += colRepeat;
  }
}

// ---------------------------------------------------------------------------
// settings.xml
// ---------------------------------------------------------------------------

function readDate1904(xml: string): boolean {
  try {
    const root = parseXml(xml);
    for (const item of collectElements(root, 'config:config-item')) {
      if (item.attrs['config:name'] === 'IsDate1904') {
        return inlineText(item).trim().toLowerCase() === 'true';
      }
    }
  } catch {
    // 壊れた settings.xml は無視して 1900 システムにする
  }
  return false;
}
