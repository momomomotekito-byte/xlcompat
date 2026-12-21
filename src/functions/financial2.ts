/**
 * 財務関数 (その 2)。
 *
 * 年金系:   CUMIPMT, CUMPRINC, ISPMT, FVSCHEDULE, PDURATION, RRI
 * 端数処理: DOLLARDE, DOLLARFR
 * 短期証券: TBILLPRICE, TBILLYIELD, TBILLEQ
 * 債券/利付: COUPNUM, COUPPCD, COUPNCD, COUPDAYBS, COUPDAYS, COUPDAYSNC,
 *           PRICE, YIELD, DURATION, MDURATION
 * その他:   ACCRINT, DISC, INTRATE, RECEIVED
 *
 * 日付は Excel のシリアル値。日数計算の基準 (basis) は
 *   0: US 30/360, 1: actual/actual, 2: actual/360, 3: actual/365, 4: 欧州 30/360
 * をサポートする。
 */

import { flatten, firstOf, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber, XlError } from '../value.ts';
import type { ExcelValue } from '../value.ts';
import { dateToSerial, serialToDate } from './date.ts';

type NumOrErr = number | XlError;

// ---------------------------------------------------------------------------
// 共通ヘルパー
// ---------------------------------------------------------------------------

/** 引数をスカラーとして取り出す（範囲なら左上）。 */
function scalar(args: ArgValue[], i: number): ExcelValue {
  return firstOf(args[i] ?? null);
}

/** i 番目の引数を数値として取り出す。省略・空セルは def。 */
function numArg(args: ArgValue[], i: number, def = 0): NumOrErr {
  const v = scalar(args, i);
  if (v === null) return def;
  return toNumber(v);
}

function isNum(v: NumOrErr): v is number {
  return typeof v === 'number';
}

const DAY_MS = 86400000;
const EPOCH_UTC = Date.UTC(1899, 11, 31);

/** 指定年月の日数。1900 年 2 月は Excel のうるう年バグで 29 日。 */
function daysInMonth(y: number, m: number): number {
  if (y === 1900 && m === 2) return 29;
  return new Date(Date.UTC(y, m, 0)).getUTCDate();
}

/** シリアル値に月を加算する。日は月末でクランプ。 */
function addMonths(serial: number, months: number): number {
  const { y, m, d } = serialToDate(Math.trunc(serial));
  const idx = y * 12 + (m - 1) + months;
  const yy = Math.floor(idx / 12);
  const mm = idx - yy * 12 + 1;
  return dateToSerial(yy, mm, Math.min(d, daysInMonth(yy, mm)));
}

/** 日付引数（切り捨て、負値は #NUM!）。 */
function dateArg(args: ArgValue[], i: number): NumOrErr {
  const v = numArg(args, i);
  if (!isNum(v)) return v;
  const t = Math.trunc(v);
  return t < 0 ? ERR.NUM() : t;
}

/** 基準 (basis)。省略時 0、整数化して 0..4 以外は #NUM!。 */
function basisArg(args: ArgValue[], i: number): NumOrErr {
  const v = numArg(args, i, 0);
  if (!isNum(v)) return v;
  const b = Math.trunc(v);
  return b < 0 || b > 4 ? ERR.NUM() : b;
}

/** 頻度。1, 2, 4 以外は #NUM!。 */
function freqArg(args: ArgValue[], i: number): NumOrErr {
  const v = numArg(args, i);
  if (!isNum(v)) return v;
  const f = Math.trunc(v);
  return f === 1 || f === 2 || f === 4 ? f : ERR.NUM();
}

// --- 日数計算 ---------------------------------------------------------------

/** 30/360 日数。basis 4 は欧州方式、それ以外は米国 (NASD) 方式。 */
function days360(serial1: number, serial2: number, basis: number): number {
  const p1 = serialToDate(Math.trunc(serial1));
  const p2 = serialToDate(Math.trunc(serial2));
  let d1 = p1.d;
  let d2 = p2.d;
  if (basis === 4) {
    if (d1 === 31) d1 = 30;
    if (d2 === 31) d2 = 30;
  } else {
    if (d1 === 31 || (p1.m === 2 && d1 === daysInMonth(p1.y, 2))) d1 = 30;
    if (d2 === 31 && d1 === 30) d2 = 30;
  }
  return (p2.y - p1.y) * 360 + (p2.m - p1.m) * 30 + (d2 - d1);
}

/** basis に応じた 2 日付間の日数。 */
function dayCount(serial1: number, serial2: number, basis: number): number {
  if (basis === 0 || basis === 4) return days360(serial1, serial2, basis);
  return Math.trunc(serial2) - Math.trunc(serial1);
}

/** basis に応じた 1 年の日数。 */
function yearDays(basis: number): number {
  switch (basis) {
    case 0:
    case 2:
    case 4:
      return 360;
    default:
      return 365; // 1, 3
  }
}

// --- クーポン情報 -----------------------------------------------------------

interface CouponInfo {
  /** 直前のクーポン日 */
  pcd: number;
  /** 次のクーポン日 */
  ncd: number;
  /** 残クーポン回数 */
  n: number;
  /** クーポン期間の日数 (basis ごと) */
  e: number;
  /** 経過日数 */
  a: number;
  /** 次クーポンまでの日数 */
  dsc: number;
}

function couponInfo(
  settlement: number,
  maturity: number,
  freq: number,
  basis: number,
): CouponInfo | XlError {
  if (settlement >= maturity) return ERR.NUM();
  const step = 12 / freq;
  const coupon = (k: number): number => addMonths(maturity, -k * step);
  let k = 1;
  while (coupon(k) > settlement) {
    k++;
    if (k > 100000) return ERR.NUM();
  }
  // coupon(k) <= settlement < coupon(k-1)
  const pcd = coupon(k);
  const ncd = coupon(k - 1);
  let e: number;
  switch (basis) {
    case 2:
      e = 360 / freq;
      break;
    case 3:
      e = 365 / freq;
      break;
    case 1:
      e = ncd - pcd;
      break;
    default: // 0, 4
      e = 360 / freq;
      break;
  }
  return {
    pcd,
    ncd,
    n: k,
    e,
    a: dayCount(pcd, settlement, basis),
    dsc: dayCount(settlement, ncd, basis),
  };
}

/** 債券系関数の共通引数 (settlement, maturity, freq, basis) をまとめて取る。 */
function bondArgs(
  args: ArgValue[],
): { settlement: number; maturity: number; freq: number; basis: number } | XlError {
  const settlement = dateArg(args, 0);
  if (!isNum(settlement)) return settlement;
  const maturity = dateArg(args, 1);
  if (!isNum(maturity)) return maturity;
  const freq = freqArg(args, 2);
  if (!isNum(freq)) return freq;
  const basis = basisArg(args, 3);
  if (!isNum(basis)) return basis;
  return { settlement, maturity, freq, basis };
}

function couponOf(
  args: ArgValue[],
  pick: (info: CouponInfo) => number,
): ExcelValue {
  const ba = bondArgs(args);
  if (ba instanceof XlError) return ba;
  const info = couponInfo(ba.settlement, ba.maturity, ba.freq, ba.basis);
  if (info instanceof XlError) return info;
  return pick(info);
}

// ---------------------------------------------------------------------------
// 年金系
// ---------------------------------------------------------------------------

function pmtValue(rate: number, nper: number, pv: number, fv: number, type: number): number {
  if (nper === 0) return Number.NaN;
  if (rate === 0) return -(pv + fv) / nper;
  const g = Math.pow(1 + rate, nper);
  return (-(pv * g + fv) * rate) / ((g - 1) * (1 + rate * type));
}

function fvValue(rate: number, nper: number, pmt: number, pv: number, type: number): number {
  if (rate === 0) return -(pv + pmt * nper);
  const g = Math.pow(1 + rate, nper);
  return -(pv * g + (pmt * (1 + rate * type) * (g - 1)) / rate);
}

/** per 期目の利息部分。 */
function interestPart(rate: number, per: number, nper: number, pv: number, type: number): number {
  const pmt = pmtValue(rate, nper, pv, 0, type);
  if (per === 1 && type === 1) return 0;
  return fvValue(rate, per - 1, pmt, pv, type) * rate;
}

interface CumulativeArgs {
  rate: number;
  nper: number;
  pv: number;
  start: number;
  end: number;
  type: number;
}

function cumulativeArgs(args: ArgValue[]): CumulativeArgs | XlError {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const nper = numArg(args, 1);
  if (!isNum(nper)) return nper;
  const pv = numArg(args, 2);
  if (!isNum(pv)) return pv;
  const start = numArg(args, 3);
  if (!isNum(start)) return start;
  const end = numArg(args, 4);
  if (!isNum(end)) return end;
  const typeRaw = numArg(args, 5);
  if (!isNum(typeRaw)) return typeRaw;
  const type = Math.trunc(typeRaw);
  if (rate <= 0 || nper <= 0 || pv <= 0) return ERR.NUM();
  if (start < 1 || end < start || end > nper) return ERR.NUM();
  if (type !== 0 && type !== 1) return ERR.NUM();
  return { rate, nper, pv, start: Math.trunc(start), end: Math.trunc(end), type };
}

/** CUMIPMT(rate, nper, pv, start_period, end_period, type) */
export const CUMIPMT: FunctionImpl = (args) => {
  const ca = cumulativeArgs(args);
  if (ca instanceof XlError) return ca;
  let sum = 0;
  for (let per = ca.start; per <= ca.end; per++) {
    sum += interestPart(ca.rate, per, ca.nper, ca.pv, ca.type);
  }
  return Number.isFinite(sum) ? sum : ERR.NUM();
};

/** CUMPRINC(rate, nper, pv, start_period, end_period, type) */
export const CUMPRINC: FunctionImpl = (args) => {
  const ca = cumulativeArgs(args);
  if (ca instanceof XlError) return ca;
  const pmt = pmtValue(ca.rate, ca.nper, ca.pv, 0, ca.type);
  let sum = 0;
  for (let per = ca.start; per <= ca.end; per++) {
    sum += pmt - interestPart(ca.rate, per, ca.nper, ca.pv, ca.type);
  }
  return Number.isFinite(sum) ? sum : ERR.NUM();
};

/** ISPMT(rate, per, nper, pv) — 元本均等返済の per 期目利息。 */
export const ISPMT: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const per = numArg(args, 1);
  if (!isNum(per)) return per;
  const nper = numArg(args, 2);
  if (!isNum(nper)) return nper;
  const pv = numArg(args, 3);
  if (!isNum(pv)) return pv;
  if (nper === 0) return ERR.DIV0();
  return pv * rate * (per / nper - 1);
};

/** FVSCHEDULE(principal, schedule) */
export const FVSCHEDULE: FunctionImpl = (args) => {
  const principal = numArg(args, 0);
  if (!isNum(principal)) return principal;
  const schedule = args[1] ?? null;
  let factor = 1;
  for (const cell of flatten(schedule)) {
    if (cell === null) continue;
    if (isError(cell)) return cell;
    const r = toNumber(cell);
    if (isError(r)) return r;
    factor *= 1 + r;
  }
  return principal * factor;
};

/** PDURATION(rate, pv, fv) */
export const PDURATION: FunctionImpl = (args) => {
  const rate = numArg(args, 0);
  if (!isNum(rate)) return rate;
  const pv = numArg(args, 1);
  if (!isNum(pv)) return pv;
  const fv = numArg(args, 2);
  if (!isNum(fv)) return fv;
  if (rate <= 0 || pv <= 0 || fv <= 0) return ERR.NUM();
  const r = (Math.log(fv) - Math.log(pv)) / Math.log(1 + rate);
  return Number.isFinite(r) ? r : ERR.NUM();
};

/** RRI(nper, pv, fv) */
export const RRI: FunctionImpl = (args) => {
  const nper = numArg(args, 0);
  if (!isNum(nper)) return nper;
  const pv = numArg(args, 1);
  if (!isNum(pv)) return pv;
  const fv = numArg(args, 2);
  if (!isNum(fv)) return fv;
  if (nper <= 0 || pv <= 0) return ERR.NUM();
  if (fv / pv < 0) return ERR.NUM();
  const r = Math.pow(fv / pv, 1 / nper) - 1;
  return Number.isFinite(r) ? r : ERR.NUM();
};

// ---------------------------------------------------------------------------
// 端数処理
// ---------------------------------------------------------------------------

/** fraction を検証する。0 は #DIV/0!、負は #NUM!。 */
function fractionArg(args: ArgValue[], i: number): NumOrErr {
  const v = numArg(args, i);
  if (!isNum(v)) return v;
  const f = Math.trunc(v);
  if (f < 0) return ERR.NUM();
  if (f === 0) return ERR.DIV0();
  return f;
}

/** fraction の桁数 (10 の累乗)。 */
function fractionDigits(fraction: number): number {
  return Math.ceil(Math.log10(fraction));
}

/** DOLLARDE(fractional_dollar, fraction) */
export const DOLLARDE: FunctionImpl = (args) => {
  const fd = numArg(args, 0);
  if (!isNum(fd)) return fd;
  const fraction = fractionArg(args, 1);
  if (!isNum(fraction)) return fraction;
  const base = Math.pow(10, fractionDigits(fraction));
  const int = Math.trunc(fd);
  return int + ((fd - int) * base) / fraction;
};

/** DOLLARFR(decimal_dollar, fraction) */
export const DOLLARFR: FunctionImpl = (args) => {
  const dd = numArg(args, 0);
  if (!isNum(dd)) return dd;
  const fraction = fractionArg(args, 1);
  if (!isNum(fraction)) return fraction;
  const base = Math.pow(10, fractionDigits(fraction));
  const int = Math.trunc(dd);
  return int + ((dd - int) * fraction) / base;
};

// ---------------------------------------------------------------------------
// 短期証券 (T-bill)
// ---------------------------------------------------------------------------

interface TBillArgs {
  settlement: number;
  maturity: number;
  /** settlement から maturity までの実日数 */
  dsm: number;
}

function tbillArgs(args: ArgValue[]): TBillArgs | XlError {
  const settlement = dateArg(args, 0);
  if (!isNum(settlement)) return settlement;
  const maturity = dateArg(args, 1);
  if (!isNum(maturity)) return maturity;
  if (settlement >= maturity) return ERR.NUM();
  const dsm = maturity - settlement;
  // 満期が 1 年を超えると #NUM!
  if (dsm > 365) return ERR.NUM();
  return { settlement, maturity, dsm };
}

/** TBILLPRICE(settlement, maturity, discount) */
export const TBILLPRICE: FunctionImpl = (args) => {
  const tb = tbillArgs(args);
  if (tb instanceof XlError) return tb;
  const discount = numArg(args, 2);
  if (!isNum(discount)) return discount;
  if (discount <= 0) return ERR.NUM();
  return 100 * (1 - (discount * tb.dsm) / 360);
};

/** TBILLYIELD(settlement, maturity, price) */
export const TBILLYIELD: FunctionImpl = (args) => {
  const tb = tbillArgs(args);
  if (tb instanceof XlError) return tb;
  const price = numArg(args, 2);
  if (!isNum(price)) return price;
  if (price <= 0) return ERR.NUM();
  return ((100 - price) / price) * (360 / tb.dsm);
};

/** TBILLEQ(settlement, maturity, discount) */
export const TBILLEQ: FunctionImpl = (args) => {
  const tb = tbillArgs(args);
  if (tb instanceof XlError) return tb;
  const discount = numArg(args, 2);
  if (!isNum(discount)) return discount;
  if (discount <= 0) return ERR.NUM();
  const den = 360 - discount * tb.dsm;
  if (den <= 0) return ERR.NUM();
  return (365 * discount) / den;
};

// ---------------------------------------------------------------------------
// クーポン日・日数
// ---------------------------------------------------------------------------

/** COUPPCD(settlement, maturity, frequency, [basis]) */
export const COUPPCD: FunctionImpl = (args) => couponOf(args, (i) => i.pcd);

/** COUPNCD(settlement, maturity, frequency, [basis]) */
export const COUPNCD: FunctionImpl = (args) => couponOf(args, (i) => i.ncd);

/** COUPNUM(settlement, maturity, frequency, [basis]) */
export const COUPNUM: FunctionImpl = (args) => couponOf(args, (i) => i.n);

/** COUPDAYBS(settlement, maturity, frequency, [basis]) */
export const COUPDAYBS: FunctionImpl = (args) => couponOf(args, (i) => i.a);

/** COUPDAYS(settlement, maturity, frequency, [basis]) */
export const COUPDAYS: FunctionImpl = (args) => couponOf(args, (i) => i.e);

/** COUPDAYSNC(settlement, maturity, frequency, [basis]) */
export const COUPDAYSNC: FunctionImpl = (args) => couponOf(args, (i) => i.dsc);

// ---------------------------------------------------------------------------
// 債券価格・利回り・デュレーション
// ---------------------------------------------------------------------------

/** 債券価格の理論値。 */
function priceValue(
  settlement: number,
  maturity: number,
  rate: number,
  yld: number,
  redemption: number,
  freq: number,
  basis: number,
): number | XlError {
  const info = couponInfo(settlement, maturity, freq, basis);
  if (info instanceof XlError) return info;
  const { n, e, a, dsc } = info;
  if (e <= 0) return ERR.NUM();
  const coupon = (100 * rate) / freq;
  const q = 1 + yld / freq;
  if (q <= 0) return ERR.NUM();
  const t = dsc / e;
  let price = redemption / Math.pow(q, n - 1 + t);
  for (let k = 1; k <= n; k++) price += coupon / Math.pow(q, k - 1 + t);
  price -= coupon * (a / e);
  return Number.isFinite(price) ? price : ERR.NUM();
}

/** PRICE(settlement, maturity, rate, yld, redemption, frequency, [basis]) */
export const PRICE: FunctionImpl = (args) => {
  const ba = bondArgs([args[0] ?? null, args[1] ?? null, args[5] ?? null, args[6] ?? null]);
  if (ba instanceof XlError) return ba;
  const rate = numArg(args, 2);
  if (!isNum(rate)) return rate;
  const yld = numArg(args, 3);
  if (!isNum(yld)) return yld;
  const redemption = numArg(args, 4);
  if (!isNum(redemption)) return redemption;
  if (rate < 0 || yld < 0 || redemption <= 0) return ERR.NUM();
  return priceValue(ba.settlement, ba.maturity, rate, yld, redemption, ba.freq, ba.basis);
};

/** YIELD(settlement, maturity, rate, pr, redemption, frequency, [basis]) */
export const YIELD: FunctionImpl = (args) => {
  const ba = bondArgs([args[0] ?? null, args[1] ?? null, args[5] ?? null, args[6] ?? null]);
  if (ba instanceof XlError) return ba;
  const rate = numArg(args, 2);
  if (!isNum(rate)) return rate;
  const pr = numArg(args, 3);
  if (!isNum(pr)) return pr;
  const redemption = numArg(args, 4);
  if (!isNum(redemption)) return redemption;
  if (rate < 0 || pr <= 0 || redemption <= 0) return ERR.NUM();

  const f = (y: number): number => {
    const p = priceValue(ba.settlement, ba.maturity, rate, y, redemption, ba.freq, ba.basis);
    return p instanceof XlError ? Number.NaN : p;
  };

  // 価格は利回りに対して単調減少。区間を拡げて符号変化を探す。
  let lo = -ba.freq * 0.999999;
  let hi = 1;
  let flo = f(lo) - pr;
  let fhi = f(hi) - pr;
  let guard = 0;
  while ((!Number.isFinite(flo) || !Number.isFinite(fhi) || flo * fhi > 0) && guard < 200) {
    if (!Number.isFinite(flo)) {
      lo = (lo + hi) / 2;
    } else {
      hi *= 2;
    }
    flo = f(lo) - pr;
    fhi = f(hi) - pr;
    guard++;
    if (hi > 1e9) break;
  }
  if (!Number.isFinite(flo) || !Number.isFinite(fhi) || flo * fhi > 0) return ERR.NUM();
  for (let i = 0; i < 300; i++) {
    const mid = (lo + hi) / 2;
    const fm = f(mid) - pr;
    if (flo * fm <= 0) {
      hi = mid;
      fhi = fm;
    } else {
      lo = mid;
      flo = fm;
    }
  }
  return (lo + hi) / 2;
};

/** マコーレー・デュレーション (年)。 */
function durationValue(
  settlement: number,
  maturity: number,
  couponRate: number,
  yld: number,
  freq: number,
  basis: number,
): number | XlError {
  const info = couponInfo(settlement, maturity, freq, basis);
  if (info instanceof XlError) return info;
  const { n, e, dsc } = info;
  if (e <= 0) return ERR.NUM();
  const coupon = (100 * couponRate) / freq;
  const q = 1 + yld / freq;
  if (q <= 0) return ERR.NUM();
  const t = dsc / e;
  let pv = 0;
  let weighted = 0;
  for (let k = 1; k <= n; k++) {
    const cf = k === n ? coupon + 100 : coupon;
    const tk = k - 1 + t;
    const disc = cf / Math.pow(q, tk);
    pv += disc;
    weighted += tk * disc;
  }
  if (pv === 0) return ERR.NUM();
  return weighted / pv / freq;
}

/** DURATION(settlement, maturity, coupon, yld, frequency, [basis]) */
export const DURATION: FunctionImpl = (args) => {
  const ba = bondArgs([args[0] ?? null, args[1] ?? null, args[4] ?? null, args[5] ?? null]);
  if (ba instanceof XlError) return ba;
  const coupon = numArg(args, 2);
  if (!isNum(coupon)) return coupon;
  const yld = numArg(args, 3);
  if (!isNum(yld)) return yld;
  if (coupon < 0 || yld < 0) return ERR.NUM();
  return durationValue(ba.settlement, ba.maturity, coupon, yld, ba.freq, ba.basis);
};

/** MDURATION(settlement, maturity, coupon, yld, frequency, [basis]) */
export const MDURATION: FunctionImpl = (args) => {
  const ba = bondArgs([args[0] ?? null, args[1] ?? null, args[4] ?? null, args[5] ?? null]);
  if (ba instanceof XlError) return ba;
  const coupon = numArg(args, 2);
  if (!isNum(coupon)) return coupon;
  const yld = numArg(args, 3);
  if (!isNum(yld)) return yld;
  if (coupon < 0 || yld < 0) return ERR.NUM();
  const d = durationValue(ba.settlement, ba.maturity, coupon, yld, ba.freq, ba.basis);
  if (d instanceof XlError) return d;
  return d / (1 + yld / ba.freq);
};

// ---------------------------------------------------------------------------
// その他の証券関数
// ---------------------------------------------------------------------------

/** 債券系の前 2 引数 (settlement, maturity) と basis を取り出す。 */
function settlementMaturity(
  args: ArgValue[],
  basisIndex: number,
): { settlement: number; maturity: number; basis: number } | XlError {
  const settlement = dateArg(args, 0);
  if (!isNum(settlement)) return settlement;
  const maturity = dateArg(args, 1);
  if (!isNum(maturity)) return maturity;
  const basis = basisArg(args, basisIndex);
  if (!isNum(basis)) return basis;
  if (settlement >= maturity) return ERR.NUM();
  return { settlement, maturity, basis };
}

/** DISC(settlement, maturity, pr, redemption, [basis]) */
export const DISC: FunctionImpl = (args) => {
  const sm = settlementMaturity(args, 4);
  if (sm instanceof XlError) return sm;
  const pr = numArg(args, 2);
  if (!isNum(pr)) return pr;
  const redemption = numArg(args, 3);
  if (!isNum(redemption)) return redemption;
  if (pr <= 0 || redemption <= 0) return ERR.NUM();
  const dsm = dayCount(sm.settlement, sm.maturity, sm.basis);
  if (dsm <= 0) return ERR.NUM();
  return ((redemption - pr) / redemption) * (yearDays(sm.basis) / dsm);
};

/** INTRATE(settlement, maturity, investment, redemption, [basis]) */
export const INTRATE: FunctionImpl = (args) => {
  const sm = settlementMaturity(args, 4);
  if (sm instanceof XlError) return sm;
  const investment = numArg(args, 2);
  if (!isNum(investment)) return investment;
  const redemption = numArg(args, 3);
  if (!isNum(redemption)) return redemption;
  if (investment <= 0 || redemption <= 0) return ERR.NUM();
  const dsm = dayCount(sm.settlement, sm.maturity, sm.basis);
  if (dsm <= 0) return ERR.NUM();
  return ((redemption - investment) / investment) * (yearDays(sm.basis) / dsm);
};

/** RECEIVED(settlement, maturity, investment, discount, [basis]) */
export const RECEIVED: FunctionImpl = (args) => {
  const sm = settlementMaturity(args, 4);
  if (sm instanceof XlError) return sm;
  const investment = numArg(args, 2);
  if (!isNum(investment)) return investment;
  const discount = numArg(args, 3);
  if (!isNum(discount)) return discount;
  if (investment <= 0 || discount <= 0) return ERR.NUM();
  const dsm = dayCount(sm.settlement, sm.maturity, sm.basis);
  if (dsm <= 0) return ERR.NUM();
  const den = 1 - (discount * dsm) / yearDays(sm.basis);
  if (den <= 0) return ERR.NUM();
  return investment / den;
};

/**
 * ACCRINT(issue, first_interest, settlement, rate, par, frequency, [basis], [calc_method])
 * 発行日 (または first_interest) から決済日までの経過利息をクーポン期間ごとに按分して合計する。
 */
export const ACCRINT: FunctionImpl = (args) => {
  const issue = dateArg(args, 0);
  if (!isNum(issue)) return issue;
  const firstInterest = dateArg(args, 1);
  if (!isNum(firstInterest)) return firstInterest;
  const settlement = dateArg(args, 2);
  if (!isNum(settlement)) return settlement;
  const rate = numArg(args, 3);
  if (!isNum(rate)) return rate;
  const par = numArg(args, 4);
  if (!isNum(par)) return par;
  const freq = freqArg(args, 5);
  if (!isNum(freq)) return freq;
  const basis = basisArg(args, 6);
  if (!isNum(basis)) return basis;
  const calcMethod = numArg(args, 7, 1);
  if (!isNum(calcMethod)) return calcMethod;

  if (rate <= 0 || par <= 0) return ERR.NUM();
  if (issue >= settlement) return ERR.NUM();

  const start = calcMethod === 0 ? firstInterest : issue;
  if (start >= settlement) return 0;

  const step = 12 / freq;
  const coupon = (k: number): number => addMonths(firstInterest, k * step);
  // coupon(-k) <= start < coupon(-k+1) となる k を求める
  let k = 0;
  while (coupon(-k) > start) {
    k++;
    if (k > 100000) return ERR.NUM();
  }
  let idx = -k;
  let total = 0;
  while (coupon(idx) < settlement) {
    const lo = coupon(idx);
    const hi = coupon(idx + 1);
    const from = Math.max(lo, start);
    const to = Math.min(hi, settlement);
    if (to > from) {
      const periodDays = dayCount(lo, hi, basis);
      const accDays = dayCount(from, to, basis);
      if (periodDays > 0) total += ((par * rate) / freq) * (accDays / periodDays);
    }
    idx++;
    if (idx > 100000) break;
  }
  return total;
};

// ---------------------------------------------------------------------------
// 関数表
// ---------------------------------------------------------------------------

export const FINANCIAL2_FUNCTIONS: Record<string, FunctionImpl> = {
  CUMIPMT,
  CUMPRINC,
  ISPMT,
  FVSCHEDULE,
  PDURATION,
  RRI,
  DOLLARDE,
  DOLLARFR,
  TBILLPRICE,
  TBILLYIELD,
  TBILLEQ,
  COUPPCD,
  COUPNCD,
  COUPNUM,
  COUPDAYBS,
  COUPDAYS,
  COUPDAYSNC,
  PRICE,
  YIELD,
  DURATION,
  MDURATION,
  ACCRINT,
  DISC,
  INTRATE,
  RECEIVED,
};
