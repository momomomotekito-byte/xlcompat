/**
 * 日付・時刻関数。
 *
 * Excel は 1900 年 1 月 1 日を 1 とするシリアル値を使い、
 * 1900 年をうるう年と誤認している (存在しない 1900-02-29 = 60)。
 * このモジュールはその挙動を再現する。
 */

import { firstOf, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber } from '../value.ts';

const DAY_MS = 86400000;
const EPOCH_UTC = Date.UTC(1899, 11, 31); // シリアル 0 の前日

/** (y, m, d) → Excel シリアル値。m, d は 0 以下や 13 以上でもよい。 */
export function dateToSerial(y0: number, m0: number, d0: number): number {
  let y = Math.trunc(y0);
  let m = Math.trunc(m0);
  const d = Math.trunc(d0);

  // 月の正規化
  const mIndex = m - 1;
  y += Math.floor(mIndex / 12);
  m = ((mIndex % 12) + 12) % 12 + 1;

  // 1900 年の 1〜2 月は架空の 1900-02-29 を含む暦で数える
  if (y === 1900 && m <= 2) {
    const base = m === 1 ? 1 : 32; // 1/1 = 1, 2/1 = 32
    return base + (d - 1);
  }

  const dt = Date.UTC(y, m - 1, 1);
  const base = Math.round((dt - EPOCH_UTC) / DAY_MS) + 1;
  return base + (d - 1);
}

/** Excel シリアル値 → (y, m, d) */
export function serialToDate(serial: number): { y: number; m: number; d: number } {
  const s = Math.trunc(serial);
  if (s === 60) return { y: 1900, m: 2, d: 29 };
  const days = s >= 61 ? s - 1 : s;
  const dt = new Date(EPOCH_UTC + days * DAY_MS);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
}

function numArg(v: ArgValue | undefined): number | ReturnType<typeof ERR.VALUE> {
  return toNumber(firstOf(v ?? null));
}

export const DATE: FunctionImpl = (args) => {
  const y = numArg(args[0]);
  if (isError(y)) return y;
  const m = numArg(args[1]);
  if (isError(m)) return m;
  const d = numArg(args[2]);
  if (isError(d)) return d;
  if (y < 0 || y > 9999) return ERR.NUM();
  return dateToSerial(y, m, d);
};

export const YEAR: FunctionImpl = (args) => {
  const s = numArg(args[0]);
  if (isError(s)) return s;
  if (s < 0 || s > 2958465) return ERR.NUM();
  return serialToDate(s).y;
};

export const MONTH: FunctionImpl = (args) => {
  const s = numArg(args[0]);
  if (isError(s)) return s;
  if (s < 0 || s > 2958465) return ERR.NUM();
  return serialToDate(s).m;
};

export const DAY: FunctionImpl = (args) => {
  const s = numArg(args[0]);
  if (isError(s)) return s;
  if (s < 0 || s > 2958465) return ERR.NUM();
  return serialToDate(s).d;
};

export const DATE_FUNCTIONS: Record<string, FunctionImpl> = {
  DATE, YEAR, MONTH, DAY,
};
