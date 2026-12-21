/**
 * 財務関数と情報関数。
 *
 * 財務: NPV, IRR, PMT, FV, PV, RATE, NPER, XNPV, XIRR, IPMT, PPMT, SLN, EFFECT, NOMINAL
 * 情報: ISERROR, ISERR, ISNA, ISNUMBER, ISTEXT, ISNONTEXT, ISBLANK, ISLOGICAL,
 *       ISEVEN, ISODD, NA, TYPE, ERROR.TYPE, N
 *
 * 収束が必要な IRR / XIRR / RATE はニュートン法を試し、失敗したら
 * 符号変化を探して二分法にフォールバックする。収束しなければ #NUM!。
 */

import { flatten, firstOf, isRange, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber, XlError } from '../value.ts';
import type { ExcelValue } from '../value.ts';

// ---------------------------------------------------------------------------
// 共通ヘルパー
// ---------------------------------------------------------------------------

/** 引数をスカラーとして取り出す（範囲なら左上）。 */
function scalar(args: ArgValue[], i: number): ExcelValue {
  return firstOf(args[i] ?? null);
}

/** i 番目の引数を数値として取り出す。省略・空セルは def（既定 0）。 */
function numArg(args: ArgValue[], i: number, def = 0): number | XlError {
  const v = scalar(args, i);
  if (v === null) return def;
  return toNumber(v);
}

function isNum(v: number | XlError): v is number {
  return typeof v === 'number';
}

/** 参照・配列から数値セルだけを集める（テキスト・論理値・空セルは無視）。 */
function numbersFrom(arg: ArgValue): number[] | XlError {
  const out: number[] = [];
  for (const cell of flatten(arg)) {
    if (cell === null) continue;
    if (isError(cell)) return cell;
    if (typeof cell === 'number') out.push(cell);
  }
  return out;
}

// --- 年金の基本式 -----------------------------------------------------------

function fvValue(rate: number, nper: number, pmt: number, pv: number, type: number): number {
  if (rate === 0) return -(pv + pmt * nper);
  const g = Math.pow(1 + rate, nper);
  return -(pv * g + (pmt * (1 + rate * type) * (g - 1)) / rate);
}

function pvValue(rate: number, nper: number, pmt: number, fv: number, type: number): number {
  if (rate === 0) return -(fv + pmt * nper);
  const g = Math.pow(1 + rate, nper);
  return -(fv + (pmt * (1 + rate * type) * (g - 1)) / rate) / g;
}

function pmtValue(rate: number, nper: number, pv: number, fv: number, type: number): number {
  if (nper === 0) return Number.NaN;
  if (rate === 0) return -(pv + fv) / nper;
  const g = Math.pow(1 + rate, nper);
  return (-(pv * g + fv) * rate) / ((g - 1) * (1 + rate * type));
}

/** 元利均等返済の per 期目の利息部分。 */
function interestPart(rate: number, per: number, nper: number, pv: number, fv: number, type: number): number {
  const pmt = pmtValue(rate, nper, pv, fv, type);
  // 期首払いの 1 期目は利息が発生しない
  if (per === 1 && type === 1) return 0;
  return fvValue(rate, per - 1, pmt, pv, type) * rate;
}

// --- 収束ソルバ -------------------------------------------------------------

/**
 * f(x) = 0 を解く。ニュートン法 → 二分法の順。
 * 収束しなければ null。
 */
function solve(f: (x: number) => number, guess: number): number | null {
  // 0 が厳密な解なら即返す (RATE など真の解が 0 のケース)
  if (f(0) === 0) return 0;
  // 1) ニュートン法
  let x = guess;
  for (let i = 0; i < 100; i++) {
    const fx = f(x);
    if (!Number.isFinite(fx)) break;
    if (Math.abs(fx) < 1e-14) return x;
    const h = 1e-6 * Math.max(1, Math.abs(x));
    const dfx = (f(x + h) - f(x - h)) / (2 * h);
    if (!Number.isFinite(dfx) || dfx === 0) break;
    let nx = x - fx / dfx;
    if (!Number.isFinite(nx)) break;
    // 利率は -100% より大きい必要がある
    if (nx <= -1) nx = (x - 1) / 2;
    if (Math.abs(nx - x) < 1e-15) {
      x = nx;
      break;
    }
    x = nx;
  }
  if (Number.isFinite(f(x)) && Math.abs(f(x)) < 1e-12) {
    // 0 の方が残差が小さいなら 0 に寄せる (RATE など真の解が 0 のケース)
    const f0 = f(0);
    if (Number.isFinite(f0) && Math.abs(f0) <= Math.abs(f(x))) return 0;
    return x;
  }

  // 2) 符号変化を探して二分法
  const start = -0.999999;
  let prevX = start;
  let prevY = f(prevX);
  for (let k = 1; k <= 2000; k++) {
    const cx = start + k * 0.01;
    if (cx > 100) break;
    const cy = f(cx);
    if (!Number.isFinite(prevY) || !Number.isFinite(cy)) {
      prevX = cx;
      prevY = cy;
      continue;
    }
    if (prevY === 0) return prevX;
    if (prevY * cy < 0) {
      let a = prevX;
      let b = cx;
      let fa = prevY;
      for (let j = 0; j < 200; j++) {
        const m = (a + b) / 2;
        const fm = f(m);
        if (!Number.isFinite(fm)) break;
        if (fa * fm <= 0) {
          b = m;
        } else {
          a = m;
          fa = fm;
        }
      }
      return (a + b) / 2;
    }
    prevX = cx;
    prevY = cy;
  }
  return null;
}

// ---------------------------------------------------------------------------
// 財務関数
// ---------------------------------------------------------------------------

/** NPV(rate, value1, [value2], ...) — 1 期目から割り引く。 */
export const NPV: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  if (rate === -1) return ERR.DIV0();
  let sum = 0;
  let period = 0;
  for (let i = 1; i < args.length; i++) {
    for (const cell of flatten(args[i] ?? null)) {
      if (cell === null) continue;
      if (isError(cell)) return cell;
      // テキスト・論理値はキャッシュフローとして数えない
      if (typeof cell !== 'number') continue;
      period++;
      sum += cell / Math.pow(1 + rate, period);
    }
  }
  return sum;
};

/** IRR(values, [guess]) */
export const IRR: FunctionImpl = (args) => {
  const vals = numbersFrom(args[0] ?? null);
  if (!Array.isArray(vals)) return vals;
  if (vals.length < 2) return ERR.NUM();
  if (!vals.some((v) => v > 0) || !vals.some((v) => v < 0)) return ERR.NUM();
  const guess = numArg(args, 1, 0.1);
  if (!isNum(guess)) return guess;
  const f = (r: number): number => {
    let s = 0;
    for (let i = 0; i < vals.length; i++) s += vals[i]! / Math.pow(1 + r, i);
    return s;
  };
  const r = solve(f, guess);
  return r === null ? ERR.NUM() : r;
};

/** PMT(rate, nper, pv, [fv], [type]) */
export const PMT: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const nper = numArg(args, 1);
  if (!isNum(nper)) return nper;
  const pv = numArg(args, 2);
  if (!isNum(pv)) return pv;
  const fv = numArg(args, 3, 0);
  if (!isNum(fv)) return fv;
  const type = numArg(args, 4, 0);
  if (!isNum(type)) return type;
  if (nper === 0) return ERR.NUM();
  const r = pmtValue(rate, nper, pv, fv, type);
  return Number.isFinite(r) ? r : ERR.NUM();
};

/** FV(rate, nper, pmt, [pv], [type]) */
export const FV: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const nper = numArg(args, 1);
  if (!isNum(nper)) return nper;
  const pmt = numArg(args, 2);
  if (!isNum(pmt)) return pmt;
  const pv = numArg(args, 3, 0);
  if (!isNum(pv)) return pv;
  const type = numArg(args, 4, 0);
  if (!isNum(type)) return type;
  const r = fvValue(rate, nper, pmt, pv, type);
  return Number.isFinite(r) ? r : ERR.NUM();
};

/** PV(rate, nper, pmt, [fv], [type]) */
export const PV: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const nper = numArg(args, 1);
  if (!isNum(nper)) return nper;
  const pmt = numArg(args, 2);
  if (!isNum(pmt)) return pmt;
  const fv = numArg(args, 3, 0);
  if (!isNum(fv)) return fv;
  const type = numArg(args, 4, 0);
  if (!isNum(type)) return type;
  const r = pvValue(rate, nper, pmt, fv, type);
  return Number.isFinite(r) ? r : ERR.NUM();
};

/** RATE(nper, pmt, pv, [fv], [type], [guess]) */
export const RATE: FunctionImpl = (args) => {
  const nper = numArg(args, 0);
  if (!isNum(nper)) return nper;
  const pmt = numArg(args, 1);
  if (!isNum(pmt)) return pmt;
  const pv = numArg(args, 2);
  if (!isNum(pv)) return pv;
  const fv = numArg(args, 3, 0);
  if (!isNum(fv)) return fv;
  const type = numArg(args, 4, 0);
  if (!isNum(type)) return type;
  const guess = numArg(args, 5, 0.1);
  if (!isNum(guess)) return guess;
  if (nper <= 0) return ERR.NUM();
  const f = (r: number): number => {
    if (r === 0) return pv + pmt * nper + fv;
    const g = Math.pow(1 + r, nper);
    return pv * g + (pmt * (1 + r * type) * (g - 1)) / r + fv;
  };
  const r = solve(f, guess);
  return r === null ? ERR.NUM() : r;
};

/** NPER(rate, pmt, pv, [fv], [type]) */
export const NPER: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const pmt = numArg(args, 1);
  if (!isNum(pmt)) return pmt;
  const pv = numArg(args, 2);
  if (!isNum(pv)) return pv;
  const fv = numArg(args, 3, 0);
  if (!isNum(fv)) return fv;
  const type = numArg(args, 4, 0);
  if (!isNum(type)) return type;
  if (rate === 0) {
    if (pmt === 0) return ERR.DIV0();
    const n = -(pv + fv) / pmt;
    return Number.isFinite(n) ? n : ERR.NUM();
  }
  if (rate <= -1) return ERR.NUM();
  const base = 1 + rate * type;
  const num = pmt * base - fv * rate;
  const den = pv * rate + pmt * base;
  if (den === 0 || num / den <= 0) return ERR.NUM();
  const n = Math.log(num / den) / Math.log(1 + rate);
  return Number.isFinite(n) && n > 0 ? n : ERR.NUM();
};

/** 値と日付の組をそろえて取り出す（XNPV / XIRR 共通）。 */
function valueDatePairs(
  valuesArg: ArgValue,
  datesArg: ArgValue,
): { values: number[]; dates: number[] } | XlError {
  const values: number[] = [];
  for (const cell of flatten(valuesArg)) {
    if (cell === null) continue;
    if (isError(cell)) return cell;
    if (typeof cell !== 'number') return ERR.VALUE();
    values.push(cell);
  }
  const dates: number[] = [];
  for (const cell of flatten(datesArg)) {
    if (cell === null) continue;
    if (isError(cell)) return cell;
    if (typeof cell !== 'number') return ERR.VALUE();
    dates.push(cell);
  }
  if (values.length !== dates.length) return ERR.NUM();
  if (dates.length > 0 && dates.some((d) => d < dates[0]!)) return ERR.NUM();
  return { values, dates };
}

/** XNPV(rate, values, dates) */
export const XNPV: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const pair = valueDatePairs(args[1] ?? null, args[2] ?? null);
  if (pair instanceof XlError) return pair;
  if (rate <= -1) return ERR.NUM();
  const { values, dates } = pair;
  if (values.length === 0) return 0;
  const d0 = dates[0]!;
  let sum = 0;
  for (let i = 0; i < values.length; i++) {
    sum += values[i]! / Math.pow(1 + rate, (dates[i]! - d0) / 365);
  }
  return sum;
};

/** XIRR(values, dates, [guess]) */
export const XIRR: FunctionImpl = (args) => {
  const pair = valueDatePairs(args[0] ?? null, args[1] ?? null);
  if (pair instanceof XlError) return pair;
  const { values, dates } = pair;
  if (values.length < 2) return ERR.NUM();
  if (!values.some((v) => v > 0) || !values.some((v) => v < 0)) return ERR.NUM();
  const guess = numArg(args, 2, 0.1);
  if (!isNum(guess)) return guess;
  const d0 = dates[0]!;
  const f = (r: number): number => {
    let s = 0;
    for (let i = 0; i < values.length; i++) {
      s += values[i]! / Math.pow(1 + r, (dates[i]! - d0) / 365);
    }
    return s;
  };
  const r = solve(f, guess);
  return r === null ? ERR.NUM() : r;
};

/** IPMT(rate, per, nper, pv, [fv], [type]) */
export const IPMT: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const per = numArg(args, 1);
  if (!isNum(per)) return per;
  const nper = numArg(args, 2);
  if (!isNum(nper)) return nper;
  const pv = numArg(args, 3);
  if (!isNum(pv)) return pv;
  const fv = numArg(args, 4, 0);
  if (!isNum(fv)) return fv;
  const type = numArg(args, 5, 0);
  if (!isNum(type)) return type;
  if (per < 1 || per > nper) return ERR.NUM();
  const r = interestPart(rate, per, nper, pv, fv, type);
  return Number.isFinite(r) ? r : ERR.NUM();
};

/** PPMT(rate, per, nper, pv, [fv], [type]) */
export const PPMT: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const per = numArg(args, 1);
  if (!isNum(per)) return per;
  const nper = numArg(args, 2);
  if (!isNum(nper)) return nper;
  const pv = numArg(args, 3);
  if (!isNum(pv)) return pv;
  const fv = numArg(args, 4, 0);
  if (!isNum(fv)) return fv;
  const type = numArg(args, 5, 0);
  if (!isNum(type)) return type;
  if (per < 1 || per > nper) return ERR.NUM();
  const pmt = pmtValue(rate, nper, pv, fv, type);
  const interest = interestPart(rate, per, nper, pv, fv, type);
  const r = pmt - interest;
  return Number.isFinite(r) ? r : ERR.NUM();
};

/** SLN(cost, salvage, life) */
export const SLN: FunctionImpl = (args) => {
  const cost = numArg(args, 0);
  if (!isNum(cost)) return cost;
  const salvage = numArg(args, 1);
  if (!isNum(salvage)) return salvage;
  const life = numArg(args, 2);
  if (!isNum(life)) return life;
  if (life === 0) return ERR.DIV0();
  return (cost - salvage) / life;
};

/** EFFECT(nominal_rate, npery) */
export const EFFECT: FunctionImpl = (args) => {
  const nominal = numArg(args, 0);
  if (!isNum(nominal)) return nominal;
  const nperyRaw = numArg(args, 1);
  if (!isNum(nperyRaw)) return nperyRaw;
  const npery = Math.trunc(nperyRaw);
  if (nominal <= 0 || npery < 1) return ERR.NUM();
  return Math.pow(1 + nominal / npery, npery) - 1;
};

/** NOMINAL(effect_rate, npery) */
export const NOMINAL: FunctionImpl = (args) => {
  const effect = numArg(args, 0);
  if (!isNum(effect)) return effect;
  const nperyRaw = numArg(args, 1);
  if (!isNum(nperyRaw)) return nperyRaw;
  const npery = Math.trunc(nperyRaw);
  if (effect <= 0 || npery < 1) return ERR.NUM();
  return npery * (Math.pow(1 + effect, 1 / npery) - 1);
};

// ---------------------------------------------------------------------------
// 情報関数
// ---------------------------------------------------------------------------

/** 情報関数は範囲なら左上のセルを見る（Excel の旧来の挙動）。 */
function infoValue(args: ArgValue[]): ExcelValue {
  return firstOf(args[0] ?? null);
}

export const ISERROR: FunctionImpl = (args) => isError(infoValue(args));

export const ISERR: FunctionImpl = (args) => {
  const v = infoValue(args);
  return isError(v) && v.code !== '#N/A';
};

export const ISNA: FunctionImpl = (args) => {
  const v = infoValue(args);
  return isError(v) && v.code === '#N/A';
};

export const ISNUMBER: FunctionImpl = (args) => typeof infoValue(args) === 'number';

export const ISTEXT: FunctionImpl = (args) => typeof infoValue(args) === 'string';

export const ISNONTEXT: FunctionImpl = (args) => typeof infoValue(args) !== 'string';

export const ISBLANK: FunctionImpl = (args) => infoValue(args) === null;

export const ISLOGICAL: FunctionImpl = (args) => typeof infoValue(args) === 'boolean';

function parity(args: ArgValue[], wantEven: boolean): ExcelValue {
  const v = infoValue(args);
  if (isError(v)) return v;
  const n = toNumber(v);
  if (isError(n)) return n;
  const t = Math.trunc(n);
  return wantEven ? t % 2 === 0 : t % 2 !== 0;
}

export const ISEVEN: FunctionImpl = (args) => parity(args, true);

export const ISODD: FunctionImpl = (args) => parity(args, false);

export const NA: FunctionImpl = () => ERR.NA();

export const TYPE: FunctionImpl = (args) => {
  const raw = args[0] ?? null;
  // 配列（範囲）は 64
  if (isRange(raw)) return 64;
  if (isError(raw)) return 16;
  if (typeof raw === 'number') return 1;
  if (typeof raw === 'string') return 2;
  if (typeof raw === 'boolean') return 4;
  // 空セルは 0 とみなされる
  return 1;
};

const ERROR_TYPE_CODES: Readonly<Record<string, number>> = {
  '#NULL!': 1,
  '#DIV/0!': 2,
  '#VALUE!': 3,
  '#REF!': 4,
  '#NAME?': 5,
  '#NUM!': 6,
  '#N/A': 7,
};

export const ERROR_TYPE: FunctionImpl = (args) => {
  const v = infoValue(args);
  if (!isError(v)) return ERR.NA();
  return ERROR_TYPE_CODES[v.code] ?? ERR.NA();
};

export const N: FunctionImpl = (args) => {
  const v = infoValue(args);
  if (isError(v)) return v;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  // テキスト・空セルは 0
  return 0;
};

// ---------------------------------------------------------------------------
// 関数表
// ---------------------------------------------------------------------------

export const FINANCIAL_FUNCTIONS: Record<string, FunctionImpl> = {
  // 財務
  NPV,
  IRR,
  PMT,
  FV,
  PV,
  RATE,
  NPER,
  XNPV,
  XIRR,
  IPMT,
  PPMT,
  SLN,
  EFFECT,
  NOMINAL,
  // 情報
  ISERROR,
  ISERR,
  ISNA,
  ISNUMBER,
  ISTEXT,
  ISNONTEXT,
  ISBLANK,
  ISLOGICAL,
  ISEVEN,
  ISODD,
  NA,
  TYPE,
  'ERROR.TYPE': ERROR_TYPE,
  N,
};
