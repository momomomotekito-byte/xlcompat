/**
 * 三角関数・双曲線関数 (拡張)。
 *
 * Excel の規則:
 *  - 引数は 1 つ。範囲なら左上セルを使う
 *  - 数値化できないテキストは #VALUE!
 *  - エラー値は伝播する
 *  - 定義域外は #NUM!、0 除算は #DIV/0!
 */

import { firstOf } from '../evaluator.ts';
import type { ArgValue, FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber } from '../value.ts';
import type { XlError } from '../value.ts';

// ---------------------------------------------------------------------------
// 共通ヘルパー
// ---------------------------------------------------------------------------

/** 1 引数を数値に変換してから計算する (範囲なら左上を使う)。 */
function unary(args: ArgValue[], f: (x: number) => number | XlError): ReturnType<FunctionImpl> {
  const x = toNumber(firstOf(args[0] ?? null));
  if (isError(x)) return x;
  return f(x);
}

// ---------------------------------------------------------------------------
// 逆三角・逆双曲線
// ---------------------------------------------------------------------------

export const ASINH: FunctionImpl = (args) => unary(args, (x) => Math.asinh(x));

/** ACOSH: 定義域は x >= 1。 */
export const ACOSH: FunctionImpl = (args) =>
  unary(args, (x) => (x < 1 ? ERR.NUM() : Math.acosh(x)));

/** ATANH: 定義域は |x| < 1。 */
export const ATANH: FunctionImpl = (args) =>
  unary(args, (x) => (Math.abs(x) >= 1 ? ERR.NUM() : Math.atanh(x)));

// ---------------------------------------------------------------------------
// 三角
// ---------------------------------------------------------------------------

/** SEC(x) = 1 / cos(x)。 */
export const SEC: FunctionImpl = (args) =>
  unary(args, (x) => {
    const c = Math.cos(x);
    return c === 0 ? ERR.DIV0() : 1 / c;
  });

/** CSC(x) = 1 / sin(x)。x = 0 は #DIV/0!。 */
export const CSC: FunctionImpl = (args) =>
  unary(args, (x) => {
    const s = Math.sin(x);
    return s === 0 ? ERR.DIV0() : 1 / s;
  });

/** COT(x) = 1 / tan(x)。x = 0 は #DIV/0!。 */
export const COT: FunctionImpl = (args) =>
  unary(args, (x) => {
    const t = Math.tan(x);
    return t === 0 ? ERR.DIV0() : 1 / t;
  });

// ---------------------------------------------------------------------------
// 双曲線
// ---------------------------------------------------------------------------

/** SECH(x) = 1 / cosh(x)。cosh は常に 1 以上なので 0 除算は起きない。 */
export const SECH: FunctionImpl = (args) => unary(args, (x) => 1 / Math.cosh(x));

/** CSCH(x) = 1 / sinh(x)。x = 0 は #DIV/0!。 */
export const CSCH: FunctionImpl = (args) =>
  unary(args, (x) => {
    const s = Math.sinh(x);
    return s === 0 ? ERR.DIV0() : 1 / s;
  });

/** COTH(x) = 1 / tanh(x)。x = 0 は #DIV/0!。 */
export const COTH: FunctionImpl = (args) =>
  unary(args, (x) => {
    const t = Math.tanh(x);
    return t === 0 ? ERR.DIV0() : 1 / t;
  });

// ---------------------------------------------------------------------------
// 関数表
// ---------------------------------------------------------------------------

export const TRIG_FUNCTIONS: Record<string, FunctionImpl> = {
  ASINH,
  ACOSH,
  ATANH,
  SEC,
  CSC,
  COT,
  SECH,
  CSCH,
  COTH,
};
