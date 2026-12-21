/**
 * 参照・位置情報系の関数。
 *
 *  - ROW / COLUMN: 参照の行番号・列番号
 *  - ROWS / COLUMNS: 範囲の行数・列数
 *  - ADDRESS: セル参照文字列 ("A1" / "R1C1")
 *  - CELL: セルのメタ情報
 *  - INFO: 環境情報 (固定値)
 *  - ISREF: 参照かどうか
 *  - HYPERLINK: リンク (値としては表示文字列)
 *
 * 注意: FunctionImpl に渡るのは評価済みの値だけで、参照の座標情報は
 * 含まれない (ArgMeta は fromRef のみ)。そのため ROW / COLUMN や
 * CELL の address/col/row は、範囲の左上を「1 行目・1 列目」として返す。
 */

import { firstOf, isRange, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toBool, toNumber, toText, XlError } from '../value.ts';
import { parseRef } from '../sheet.ts';
import type { ExcelValue } from '../value.ts';
import { formatRef } from '../sheet.ts';
import { getLocale } from '../locale.ts';

/** Excel の最大行数・最大列数 (ADDRESS の検証に使う)。 */
const MAX_ROW = 1048576;
const MAX_COL = 16384;

/** スカラー引数 (欠落は null、範囲は左上)。 */
function scalarArg(v: ArgValue | undefined): ExcelValue {
  return v === undefined ? null : firstOf(v);
}

/** 整数引数。欠落は既定値。 */
function intArg(v: ArgValue | undefined, def: number): number | XlError {
  if (v === undefined) return def;
  const n = toNumber(firstOf(v));
  if (isError(n)) return n;
  return Math.trunc(n);
}

/** 真偽値引数。欠落は既定値。 */
function boolArg(v: ArgValue | undefined, def: boolean): boolean | XlError {
  if (v === undefined) return def;
  const x = firstOf(v);
  if (x instanceof XlError) return x;
  return toBool(x);
}

/* ------------------------------------------------------------------ */
/* ROW / ROWS / COLUMN / COLUMNS                                        */
/* ------------------------------------------------------------------ */

export const ROW: FunctionImpl = (args, meta) => {
  const v = args[0] === undefined ? null : firstOf(args[0]);
  if (isError(v)) return v;
  const refText = meta?.[0]?.ref;
  if (refText === undefined) return 1; // 現在セルの情報はコンテキストに無い
  return parseRef(refText).row + 1;
};

export const ROWS: FunctionImpl = (args) => {
  const v = args[0];
  if (v === undefined) return ERR.VALUE();
  if (isRange(v)) return v.length;
  if (isError(v)) return v;
  return 1;
};

export const COLUMN: FunctionImpl = (args, meta) => {
  const v = args[0] === undefined ? null : firstOf(args[0]);
  if (isError(v)) return v;
  const refText = meta?.[0]?.ref;
  if (refText === undefined) return 1;
  return parseRef(refText).col + 1;
};

export const COLUMNS: FunctionImpl = (args) => {
  const v = args[0];
  if (v === undefined) return ERR.VALUE();
  if (isRange(v)) return Math.max(0, ...v.map((row) => row.length));
  if (isError(v)) return v;
  return 1;
};

/* ------------------------------------------------------------------ */
/* ADDRESS                                                             */
/* ------------------------------------------------------------------ */

/** シート名を数式に埋め込める形にする (必要なら '...' で囲む)。 */
function quoteSheetName(name: string): string {
  if (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)) return name;
  return `'${name.replace(/'/g, "''")}'`;
}

export const ADDRESS: FunctionImpl = (args) => {
  const rowNum = intArg(args[0], Number.NaN);
  if (isError(rowNum)) return rowNum;
  const colNum = intArg(args[1], Number.NaN);
  if (isError(colNum)) return colNum;
  if (Number.isNaN(rowNum) || Number.isNaN(colNum)) return ERR.VALUE();

  const absNum = intArg(args[2], 1);
  if (isError(absNum)) return absNum;
  if (absNum < 1 || absNum > 4) return ERR.VALUE();

  const a1 = boolArg(args[3], true);
  if (isError(a1)) return a1;

  if (rowNum < 1 || rowNum > MAX_ROW || colNum < 1 || colNum > MAX_COL) {
    return ERR.VALUE();
  }

  // abs_num: 1=行絶対/列絶対, 2=行絶対/列相対, 3=行相対/列絶対, 4=行相対/列相対
  const absRow = absNum === 1 || absNum === 2;
  const absCol = absNum === 1 || absNum === 3;

  let addr: string;
  if (a1) {
    const letters = formatRef(colNum - 1, rowNum - 1).replace(/[0-9]+$/, '');
    addr = `${absCol ? '$' : ''}${letters}${absRow ? '$' : ''}${rowNum}`;
  } else {
    addr = `R${absRow ? String(rowNum) : `[${rowNum}]`}C${absCol ? String(colNum) : `[${colNum}]`}`;
  }

  if (args[4] !== undefined) {
    const sheetText = toText(firstOf(args[4]));
    if (sheetText !== '') addr = `${quoteSheetName(sheetText)}!${addr}`;
  }
  return addr;
};

/* ------------------------------------------------------------------ */
/* CELL                                                                */
/* ------------------------------------------------------------------ */

export const CELL: FunctionImpl = (args, meta) => {
  const infoVal = scalarArg(args[0]);
  if (isError(infoVal)) return infoVal;
  const info = toText(infoVal).toLowerCase();

  const ref = args[1];
  const hasRef = ref !== undefined;
  const refIsRange = hasRef && isRange(ref);
  const cell = hasRef ? firstOf(ref) : null;
  if (isError(cell)) return cell;

  // 参照の座標 (ArgMeta から)
  const refText = meta?.[1]?.ref;
  const coord = refText !== undefined ? parseRef(refText) : null;

  switch (info) {
    case 'address':
      if (coord === null) return hasRef && !refIsRange ? ERR.VALUE() : formatRef(0, 0);
      return formatRef(coord.col, coord.row);
    case 'col':
      if (coord === null) return hasRef && !refIsRange ? ERR.VALUE() : 1;
      return coord.col + 1;
    case 'row':
      if (coord === null) return hasRef && !refIsRange ? ERR.VALUE() : 1;
      return coord.row + 1;
    case 'contents':
      return cell;
    case 'type':
      if (cell === null) return 'b'; // 空白
      if (isError(cell)) return 'e';
      if (typeof cell === 'string') return 'l'; // テキスト
      return 'v'; // 数値・論理値
    case 'prefix':
      return '';
    case 'format':
      return 'General';
    case 'color':
      return 0;
    case 'parentheses':
      return 0;
    case 'protect':
      return 1;
    case 'width':
      return 8;
    case 'filename':
      return '';
    default:
      return ERR.VALUE();
  }
};

/* ------------------------------------------------------------------ */
/* INFO                                                                */
/* ------------------------------------------------------------------ */

const INFO_VALUES: Readonly<Record<string, string | number>> = {
  numfile: 1,
  recalc: 'Automatic',
  release: '24',
  system: 'pcdos',
  osversion: 'Windows (32-bit) NT',
  origin: '$A:$A$1',
};

export const INFO: FunctionImpl = (args) => {
  const t = scalarArg(args[0]);
  if (isError(t)) return t;
  const key = toText(t).toLowerCase();
  if (key === 'recalc') return getLocale() === 'ja-JP' ? '自動' : 'Automatic';
  const v = INFO_VALUES[key];
  return v === undefined ? ERR.NA() : v;
};

/* ------------------------------------------------------------------ */
/* ISREF / HYPERLINK                                                   */
/* ------------------------------------------------------------------ */

export const ISREF: FunctionImpl = (args, meta) => {
  const v = args[0];
  if (v === undefined) return ERR.VALUE();
  // 範囲、またはセル参照由来なら参照
  return isRange(v) || (meta?.[0]?.fromRef ?? false);
};

export const HYPERLINK: FunctionImpl = (args) => {
  const link = scalarArg(args[0]);
  if (isError(link)) return link;
  if (args[1] !== undefined) {
    const friendly = firstOf(args[1]);
    if (isError(friendly)) return friendly;
    return friendly;
  }
  return link;
};

export const REF_FUNCTIONS: Record<string, FunctionImpl> = {
  ROW,
  ROWS,
  COLUMN,
  COLUMNS,
  ADDRESS,
  CELL,
  INFO,
  ISREF,
  HYPERLINK,
};
