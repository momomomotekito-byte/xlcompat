/**
 * 行列演算関数。
 *
 * MDETERM / MINVERSE / MMULT / MUNIT を実装する。
 * 範囲 (ExcelValue[][]) を数値行列に変換し、非数値セルは #VALUE!、
 * エラーセルはそのエラーを伝播させる。空セルは 0 として扱う。
 */

import { isRange, firstOf, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber } from '../value.ts';
import type { ExcelValue } from '../value.ts';
import { XlError } from '../value.ts';

/** 引数を 2 次元行列として取り出す (範囲でなければ 1x1)。 */
function asMatrix(v: ArgValue | undefined): ExcelValue[][] | XlError {
  if (v === undefined) return ERR.VALUE();
  if (isRange(v)) return v;
  return [[v]];
}

/**
 * ExcelValue[][] を数値行列へ変換する。
 * - エラー値はそのまま返す (Excel のエラー伝播)
 * - number はそのまま、空セル (null / 欠損) は 0
 * - それ以外 (文字列・論理値) は #VALUE!
 * 行の長さは最大幅に揃える。
 */
function numericMatrix(m: ExcelValue[][]): number[][] | XlError {
  const width = Math.max(0, ...m.map((r) => r.length));
  const out: number[][] = [];
  for (const row of m) {
    const r: number[] = [];
    for (let c = 0; c < width; c++) {
      const cell = row[c] ?? null;
      if (cell instanceof XlError) return cell;
      if (typeof cell === 'number') r.push(cell);
      else if (cell === null) r.push(0);
      else return ERR.VALUE();
    }
    out.push(r);
  }
  return out;
}

/** 正方行列か (空は不可)。 */
function isSquare(a: number[][]): boolean {
  const n = a.length;
  if (n === 0) return false;
  return a.every((row) => row.length === n);
}

const EPS = 1e-14;

/** LU 分解 (部分ピボット選択) で行列式を求める。 */
function determinant(a: number[][]): number {
  const n = a.length;
  const m = a.map((row) => row.slice());
  let det = 1;
  for (let i = 0; i < n; i++) {
    let pivot = i;
    for (let r = i + 1; r < n; r++) {
      if (Math.abs(m[r]![i]!) > Math.abs(m[pivot]![i]!)) pivot = r;
    }
    if (Math.abs(m[pivot]![i]!) < EPS) return 0;
    if (pivot !== i) {
      const tmp = m[i]!;
      m[i] = m[pivot]!;
      m[pivot] = tmp;
      det = -det;
    }
    det *= m[i]![i]!;
    for (let r = i + 1; r < n; r++) {
      const f = m[r]![i]! / m[i]![i]!;
      for (let c = i; c < n; c++) m[r]![c]! -= f * m[i]![c]!;
    }
  }
  return det;
}

/**
 * ガウスの消去法 (ガウス・ジョルダン、部分ピボット) で逆行列を求める。
 * 特異行列なら null。
 */
function inverse(a: number[][]): number[][] | null {
  const n = a.length;
  const m: number[][] = a.map((row, i) => [
    ...row,
    ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0)),
  ]);
  for (let col = 0; col < n; col++) {
    let pivot = col;
    for (let r = col + 1; r < n; r++) {
      if (Math.abs(m[r]![col]!) > Math.abs(m[pivot]![col]!)) pivot = r;
    }
    if (Math.abs(m[pivot]![col]!) < EPS) return null;
    if (pivot !== col) {
      const tmp = m[col]!;
      m[col] = m[pivot]!;
      m[pivot] = tmp;
    }
    const pv = m[col]![col]!;
    for (let c = 0; c < 2 * n; c++) m[col]![c]! /= pv;
    for (let r = 0; r < n; r++) {
      if (r === col) continue;
      const f = m[r]![col]!;
      if (f === 0) continue;
      for (let c = 0; c < 2 * n; c++) m[r]![c]! -= f * m[col]![c]!;
    }
  }
  return m.map((row) => row.slice(n).map((v) => (Math.abs(v) < 1e-15 ? 0 : v)));
}

export const MDETERM: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const num = numericMatrix(m);
  if (isError(num)) return num;
  if (!isSquare(num)) return ERR.VALUE();
  const d = determinant(num);
  return Number.isFinite(d) ? d : ERR.NUM();
};

export const MINVERSE: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const num = numericMatrix(m);
  if (isError(num)) return num;
  if (!isSquare(num)) return ERR.VALUE();
  const inv = inverse(num);
  if (inv === null) return ERR.NUM();
  return inv as ExcelValue[][];
};

export const MMULT: FunctionImpl = (args) => {
  const am = asMatrix(args[0]);
  if (isError(am)) return am;
  const bm = asMatrix(args[1]);
  if (isError(bm)) return bm;
  const a = numericMatrix(am);
  if (isError(a)) return a;
  const b = numericMatrix(bm);
  if (isError(b)) return b;

  const rowsA = a.length;
  const colsA = rowsA === 0 ? 0 : a[0]!.length;
  const rowsB = b.length;
  const colsB = rowsB === 0 ? 0 : b[0]!.length;
  if (rowsA === 0 || rowsB === 0 || colsA !== rowsB) return ERR.VALUE();

  const out: ExcelValue[][] = [];
  for (let r = 0; r < rowsA; r++) {
    const row: ExcelValue[] = [];
    for (let c = 0; c < colsB; c++) {
      let sum = 0;
      for (let k = 0; k < colsA; k++) sum += a[r]![k]! * b[k]![c]!;
      row.push(sum);
    }
    out.push(row);
  }
  return out;
};

export const MUNIT: FunctionImpl = (args) => {
  if (args[0] === undefined) return ERR.VALUE();
  const n = toNumber(firstOf(args[0]));
  if (isError(n)) return n;
  const dim = Math.trunc(n);
  if (!Number.isFinite(dim) || dim < 1) return ERR.VALUE();
  const out: ExcelValue[][] = [];
  for (let r = 0; r < dim; r++) {
    const row: ExcelValue[] = [];
    for (let c = 0; c < dim; c++) row.push(r === c ? 1 : 0);
    out.push(row);
  }
  return out;
};

export const MATRIX_FUNCTIONS: Record<string, FunctionImpl> = {
  MDETERM, MINVERSE, MMULT, MUNIT,
};
