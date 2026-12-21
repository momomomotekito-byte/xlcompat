/**
 * エンジニアリング関数 (基数変換) とデータベース関数。
 *
 * 基数変換 (Excel 準拠):
 *  - 入力は最大 10 桁。最上位ビットが立っていれば 2 の補数の負数として解釈する
 *    (2 進 = 10 bit, 8 進 = 30 bit, 16 進 = 40 bit)。
 *  - 負数の出力は常に 10 桁の 2 の補数表記。places は無視される。
 *  - places は省略時「必要な最小桁数」。0 以下・10 超・桁不足は #NUM!。
 *  - 変換先の範囲を外れると #NUM!。
 *
 * データベース関数:
 *  - database の 1 行目がフィールド名、2 行目以降がレコード。
 *  - field はフィールド名 (大文字小文字無視) か 1 始まりの列番号。
 *  - criteria は 1 行目がフィールド名、2 行目以降が条件。
 *    1 行内の複数セルは AND、複数行は OR (Excel と同じ)。
 *  - 条件セルが空ならその条件は無視 (任意)。">5" などの演算子に対応。
 */

import { firstOf, isRange } from '../evaluator.ts';
import type { ArgValue, FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber, toText } from '../value.ts';
import type { ExcelValue, XlError } from '../value.ts';

// ---------------------------------------------------------------------------
// 基数変換
// ---------------------------------------------------------------------------

interface BaseSpec {
  /** 基数 (2 / 8 / 16) */
  base: number;
  /** 10 桁で表せるビット幅 (2 進 = 10, 8 進 = 30, 16 進 = 40) */
  bits: number;
}

const BIN: BaseSpec = { base: 2, bits: 10 };
const OCT: BaseSpec = { base: 8, bits: 30 };
const HEX: BaseSpec = { base: 16, bits: 40 };

/** 各基数で表現できる符号付き整数の範囲 */
const BIN_MIN = -512;
const BIN_MAX = 511;
const OCT_MIN = -536870912;
const OCT_MAX = 536870911;
const HEX_MIN = -549755813888;
const HEX_MAX = 549755813887;

const MAX_DIGITS = 10;
const DIGITS = '0123456789ABCDEF';

function pow2(n: number): number {
  return Math.pow(2, n);
}

/** 基数付きの数値引数を読み、符号付き整数 (2 の補数) にする。 */
function readBase(arg: ArgValue | undefined, spec: BaseSpec): number | XlError {
  if (arg === undefined) return ERR.VALUE();
  const v = firstOf(arg);
  if (isError(v)) return v;
  if (typeof v === 'boolean') return ERR.VALUE();

  let text: string;
  if (v === null) {
    text = '0';
  } else if (typeof v === 'number') {
    if (!Number.isInteger(v) || v < 0) return ERR.NUM();
    text = String(v);
  } else {
    text = v.trim();
  }

  if (text === '' || text.length > MAX_DIGITS) return ERR.NUM();
  const up = text.toUpperCase();
  for (const ch of up) {
    const d = DIGITS.indexOf(ch);
    if (d < 0 || d >= spec.base) return ERR.NUM();
  }

  let value = parseInt(up, spec.base);
  if (!Number.isFinite(value)) return ERR.NUM();
  const half = pow2(spec.bits - 1);
  if (value >= half) value -= pow2(spec.bits);
  return value;
}

/** places 引数を読む。省略なら undefined。 */
function readPlaces(arg: ArgValue | undefined): number | undefined | XlError {
  if (arg === undefined) return undefined;
  const v = firstOf(arg);
  if (isError(v)) return v;
  const n = toNumber(v);
  if (isError(n)) return n;
  return Math.trunc(n);
}

/** 符号付き整数を基数付き文字列にする (範囲チェックは呼び出し側)。 */
function formatBase(value: number, spec: BaseSpec, places: number | undefined): ExcelValue {
  if (value < 0) {
    // 負数は常に 10 桁の 2 の補数。places は無視する。
    return (pow2(spec.bits) + value).toString(spec.base).toUpperCase().padStart(MAX_DIGITS, '0');
  }
  const digits = value.toString(spec.base).toUpperCase();
  if (places === undefined) return digits;
  if (places <= 0 || places > MAX_DIGITS || places < digits.length) return ERR.NUM();
  return digits.padStart(places, '0');
}

/** 10 進の数値引数を読む (小数は 0 方向に切り捨て)。 */
function readDecimal(arg: ArgValue | undefined): number | XlError {
  if (arg === undefined) return ERR.VALUE();
  const v = firstOf(arg);
  if (isError(v)) return v;
  if (typeof v === 'boolean') return ERR.VALUE();
  const n = toNumber(v);
  if (isError(n)) return n;
  return Math.trunc(n);
}

/** from 進数 -> to 進数。変換先の範囲 [min, max] を検査する。 */
function convertBase(
  arg: ArgValue | undefined,
  placesArg: ArgValue | undefined,
  from: BaseSpec,
  to: BaseSpec,
  min: number,
  max: number,
): ExcelValue {
  const value = readBase(arg, from);
  if (isError(value)) return value;
  const places = readPlaces(placesArg);
  if (isError(places)) return places;
  if (value < min || value > max) return ERR.NUM();
  return formatBase(value, to, places);
}

/** dec 進数 -> to 進数。 */
function fromDecimal(
  arg: ArgValue | undefined,
  placesArg: ArgValue | undefined,
  to: BaseSpec,
  min: number,
  max: number,
): ExcelValue {
  const value = readDecimal(arg);
  if (isError(value)) return value;
  const places = readPlaces(placesArg);
  if (isError(places)) return places;
  if (value < min || value > max) return ERR.NUM();
  return formatBase(value, to, places);
}

const BIN2DEC: FunctionImpl = (args) => readBase(args[0], BIN);
const BIN2HEX: FunctionImpl = (args) => convertBase(args[0], args[1], BIN, HEX, HEX_MIN, HEX_MAX);
const BIN2OCT: FunctionImpl = (args) => convertBase(args[0], args[1], BIN, OCT, OCT_MIN, OCT_MAX);

const DEC2BIN: FunctionImpl = (args) => fromDecimal(args[0], args[1], BIN, BIN_MIN, BIN_MAX);
const DEC2HEX: FunctionImpl = (args) => fromDecimal(args[0], args[1], HEX, HEX_MIN, HEX_MAX);
const DEC2OCT: FunctionImpl = (args) => fromDecimal(args[0], args[1], OCT, OCT_MIN, OCT_MAX);

const HEX2BIN: FunctionImpl = (args) => convertBase(args[0], args[1], HEX, BIN, BIN_MIN, BIN_MAX);
const HEX2DEC: FunctionImpl = (args) => readBase(args[0], HEX);
const HEX2OCT: FunctionImpl = (args) => convertBase(args[0], args[1], HEX, OCT, OCT_MIN, OCT_MAX);

const OCT2BIN: FunctionImpl = (args) => convertBase(args[0], args[1], OCT, BIN, BIN_MIN, BIN_MAX);
const OCT2DEC: FunctionImpl = (args) => readBase(args[0], OCT);
const OCT2HEX: FunctionImpl = (args) => convertBase(args[0], args[1], OCT, HEX, HEX_MIN, HEX_MAX);

// ---------------------------------------------------------------------------
// データベース関数
// ---------------------------------------------------------------------------

interface CriteriaTerm {
  /** database 内の 0 始まり列番号 */
  column: number;
  /** 条件セルの値 */
  value: ExcelValue;
}

/** criteria の 1 行分 (AND 条件)。空配列は全レコード一致。 */
type CriteriaRow = CriteriaTerm[];

/** 範囲引数を 2 次元配列として取り出す。 */
function asMatrix(arg: ArgValue | undefined): ExcelValue[][] | XlError {
  if (arg === undefined || !isRange(arg)) return ERR.VALUE();
  return arg;
}

function cellAt(row: ExcelValue[], col: number): ExcelValue {
  return row[col] ?? null;
}

/** field 引数を 0 始まりの列番号に解決する。 */
function resolveField(db: ExcelValue[][], field: ArgValue | undefined): number | XlError {
  if (field === undefined) return ERR.VALUE();
  const header = db[0] ?? [];
  const f = firstOf(field);
  if (isError(f)) return f;
  if (typeof f === 'number') {
    if (!Number.isInteger(f) || f < 1 || f > header.length) return ERR.VALUE();
    return f - 1;
  }
  if (typeof f === 'string') {
    const key = f.toUpperCase();
    for (let i = 0; i < header.length; i++) {
      if (toText(header[i] ?? null).toUpperCase() === key) return i;
    }
    return ERR.VALUE();
  }
  return ERR.VALUE();
}

/** criteria 範囲を条件行の配列に変換する。 */
function parseCriteria(db: ExcelValue[][], criteria: ArgValue | undefined): CriteriaRow[] | XlError {
  if (criteria === undefined || !isRange(criteria)) return ERR.VALUE();
  const dbHeader = db[0] ?? [];
  const critHeader = criteria[0] ?? [];

  // criteria の各列 -> database の列
  const columns: { critCol: number; dbCol: number }[] = [];
  for (let j = 0; j < critHeader.length; j++) {
    const h = critHeader[j] ?? null;
    if (h === null || h === '') continue; // 見出しが空の列は無視
    if (isError(h)) return h;
    const key = toText(h).toUpperCase();
    let found = -1;
    for (let i = 0; i < dbHeader.length; i++) {
      if (toText(dbHeader[i] ?? null).toUpperCase() === key) {
        found = i;
        break;
      }
    }
    if (found < 0) return ERR.VALUE();
    columns.push({ critCol: j, dbCol: found });
  }

  const rows: CriteriaRow[] = [];
  for (let r = 1; r < criteria.length; r++) {
    const row = criteria[r] ?? [];
    const terms: CriteriaTerm[] = [];
    for (const c of columns) {
      const v = cellAt(row, c.critCol);
      if (v === null || v === '') continue; // 空条件は任意
      terms.push({ column: c.dbCol, value: v });
    }
    rows.push(terms);
  }
  // 条件行が無い (= 見出しのみ) なら全レコード一致
  if (rows.length === 0) rows.push([]);
  return rows;
}

interface DbSelection {
  field: number;
  records: ExcelValue[][];
}

/** database / field / criteria を解釈し、一致レコードを選ぶ。 */
function selectRecords(args: ArgValue[]): DbSelection | XlError {
  const db = asMatrix(args[0]);
  if (isError(db)) return db;
  if (db.length === 0) return ERR.VALUE();
  const field = resolveField(db, args[1]);
  if (isError(field)) return field;
  const rows = parseCriteria(db, args[2]);
  if (isError(rows)) return rows;

  const records: ExcelValue[][] = [];
  for (let r = 1; r < db.length; r++) {
    const record = db[r] ?? [];
    if (rows.some((terms) => terms.every((t) => criterionMatches(cellAt(record, t.column), t.value)))) {
      records.push(record);
    }
  }
  return { field, records };
}

// --- 条件セルのマッチング -------------------------------------------------

type Operand =
  | { kind: 'blank' }
  | { kind: 'number'; num: number }
  | { kind: 'boolean'; bool: boolean }
  | { kind: 'text'; text: string; wildcard: boolean };

function parseOperand(rest: string): Operand {
  if (rest === '') return { kind: 'blank' };
  const n = Number(rest);
  if (rest.trim() !== '' && Number.isFinite(n)) return { kind: 'number', num: n };
  const up = rest.toUpperCase();
  if (up === 'TRUE' || up === 'FALSE') return { kind: 'boolean', bool: up === 'TRUE' };
  return { kind: 'text', text: up, wildcard: /[*?]/.test(rest) };
}

function escapeRegExp(ch: string): string {
  return ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Excel のワイルドカード (* ? ~) を正規表現にする。 */
function wildcardToRegExp(pattern: string): RegExp {
  let out = '^';
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]!;
    if (ch === '~') {
      const next = pattern[i + 1];
      if (next !== undefined) {
        out += escapeRegExp(next);
        i++;
      } else {
        out += '~';
      }
    } else if (ch === '*') {
      out += '.*';
    } else if (ch === '?') {
      out += '.';
    } else {
      out += escapeRegExp(ch);
    }
  }
  return new RegExp(out + '$', 'i');
}

function textEquals(cell: string, o: Extract<Operand, { kind: 'text' }>): boolean {
  if (!o.wildcard) return cell.toUpperCase() === o.text;
  return wildcardToRegExp(o.text).test(cell);
}

/** 等価比較 (= と <> の基礎)。 */
function equalMatch(cell: ExcelValue, o: Operand): boolean {
  switch (o.kind) {
    case 'blank':
      return cell === null || cell === '';
    case 'number':
      return typeof cell === 'number' && cell === o.num;
    case 'boolean':
      return typeof cell === 'boolean' && cell === o.bool;
    case 'text':
      return typeof cell === 'string' && textEquals(cell, o);
  }
}

/** 順序比較 (< > <= >=)。両辺が同じ型のときだけ比較する。 */
function orderedMatch(cell: ExcelValue, op: string, o: Operand): boolean {
  let cmp: number;
  if (o.kind === 'number') {
    if (typeof cell !== 'number') return false;
    cmp = cell === o.num ? 0 : cell < o.num ? -1 : 1;
  } else if (o.kind === 'text') {
    if (typeof cell !== 'string') return false;
    const a = cell.toUpperCase();
    cmp = a === o.text ? 0 : a < o.text ? -1 : 1;
  } else if (o.kind === 'boolean') {
    if (typeof cell !== 'boolean') return false;
    cmp = cell === o.bool ? 0 : cell ? 1 : -1;
  } else {
    if (cell !== null && cell !== '') return false;
    cmp = 0;
  }
  switch (op) {
    case '<':
      return cmp < 0;
    case '>':
      return cmp > 0;
    case '<=':
      return cmp <= 0;
    case '>=':
      return cmp >= 0;
    default:
      return false;
  }
}

/** 1 セルが条件セルに一致するか。 */
function criterionMatches(cell: ExcelValue, criterion: ExcelValue): boolean {
  if (criterion === null) return true;
  if (isError(criterion)) return false;

  if (typeof criterion === 'string') {
    const m = /^(<=|>=|<>|=|<|>)/.exec(criterion);
    const op = m ? m[1]! : '=';
    const rest = m ? criterion.slice(m[1]!.length) : criterion;
    const operand = parseOperand(rest);
    if (op === '=') return equalMatch(cell, operand);
    if (op === '<>') return !equalMatch(cell, operand);
    return orderedMatch(cell, op, operand);
  }
  if (typeof criterion === 'number') return typeof cell === 'number' && cell === criterion;
  if (typeof criterion === 'boolean') return typeof cell === 'boolean' && cell === criterion;
  return false;
}

// --- 集計 -----------------------------------------------------------------

/** 一致レコードの対象列から数値だけを取り出す (エラーは伝播)。 */
function numericField(records: ExcelValue[][], field: number): number[] | XlError {
  const out: number[] = [];
  for (const record of records) {
    const v = cellAt(record, field);
    if (isError(v)) return v;
    if (typeof v === 'number') out.push(v);
  }
  return out;
}

function aggregate(args: ArgValue[], reduce: (nums: number[]) => ExcelValue): ExcelValue {
  const sel = selectRecords(args);
  if (isError(sel)) return sel;
  const nums = numericField(sel.records, sel.field);
  if (isError(nums)) return nums;
  return reduce(nums);
}

const DSUM: FunctionImpl = (args) =>
  aggregate(args, (nums) => nums.reduce((a, b) => a + b, 0));

const DCOUNT: FunctionImpl = (args) =>
  aggregate(args, (nums) => nums.length);

const DAVERAGE: FunctionImpl = (args) =>
  aggregate(args, (nums) => (nums.length === 0 ? ERR.DIV0() : nums.reduce((a, b) => a + b, 0) / nums.length));

const DMAX: FunctionImpl = (args) =>
  aggregate(args, (nums) => (nums.length === 0 ? 0 : Math.max(...nums)));

const DMIN: FunctionImpl = (args) =>
  aggregate(args, (nums) => (nums.length === 0 ? 0 : Math.min(...nums)));

const DPRODUCT: FunctionImpl = (args) =>
  aggregate(args, (nums) => (nums.length === 0 ? 0 : nums.reduce((a, b) => a * b, 1)));

const DCOUNTA: FunctionImpl = (args) => {
  const sel = selectRecords(args);
  if (isError(sel)) return sel;
  let n = 0;
  for (const record of sel.records) {
    const v = cellAt(record, sel.field);
    if (v !== null && v !== '') n++;
  }
  return n;
};

const DGET: FunctionImpl = (args) => {
  const sel = selectRecords(args);
  if (isError(sel)) return sel;
  if (sel.records.length !== 1) return ERR.VALUE();
  return cellAt(sel.records[0]!, sel.field);
};

// ---------------------------------------------------------------------------

export const DELTA: FunctionImpl = (args) => {
  const a = toNumber(firstOf(args[0] ?? null));
  if (isError(a)) return a;
  const b = args[1] === undefined ? 0 : toNumber(firstOf(args[1]!));
  if (isError(b)) return b;
  return a === b ? 1 : 0;
};

export const GESTEP: FunctionImpl = (args) => {
  const a = toNumber(firstOf(args[0] ?? null));
  if (isError(a)) return a;
  const step = args[1] === undefined ? 0 : toNumber(firstOf(args[1]!));
  if (isError(step)) return step;
  return a >= step ? 1 : 0;
};

export const ENG_FUNCTIONS: Record<string, FunctionImpl> = {
  DELTA,
  GESTEP,
  // 基数変換
  BIN2DEC,
  BIN2HEX,
  BIN2OCT,
  DEC2BIN,
  DEC2HEX,
  DEC2OCT,
  HEX2BIN,
  HEX2DEC,
  HEX2OCT,
  OCT2BIN,
  OCT2DEC,
  OCT2HEX,
  // データベース
  DSUM,
  DCOUNT,
  DCOUNTA,
  DAVERAGE,
  DMAX,
  DMIN,
  DGET,
  DPRODUCT,
};
