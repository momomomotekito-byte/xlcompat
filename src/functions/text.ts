/**
 * 文字列関数。
 */

import { flatten, isRange, firstOf, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber, toText, XlError } from '../value.ts';
import type { ExcelValue } from '../value.ts';
import { formatValue } from '../format.ts';

function textArg(v: ArgValue | undefined): string | XlError {
  const s = firstOf(v ?? null);
  if (s instanceof XlError) return s;
  return toText(s);
}

function numArg(v: ArgValue | undefined): number | XlError {
  return toNumber(firstOf(v ?? null));
}

export const LEN: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  return isError(s) ? s : s.length;
};

export const LEFT: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  const n = args[1] === undefined ? 1 : numArg(args[1]);
  if (isError(n)) return n;
  return s.slice(0, Math.max(0, n));
};

export const RIGHT: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  const n = args[1] === undefined ? 1 : numArg(args[1]);
  if (isError(n)) return n;
  return n <= 0 ? '' : s.slice(-n);
};

export const MID: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  const start = numArg(args[1]);
  if (isError(start)) return start;
  const n = numArg(args[2]);
  if (isError(n)) return n;
  if (start < 1 || n < 0) return ERR.VALUE();
  return s.slice(start - 1, start - 1 + n);
};

export const UPPER: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  return isError(s) ? s : s.toUpperCase();
};

export const LOWER: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  return isError(s) ? s : s.toLowerCase();
};

export const TRIM: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  return isError(s) ? s : s.replace(/ +/g, ' ').trim();
};

export const REPT: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  const n = numArg(args[1]);
  if (isError(n)) return n;
  return s.repeat(Math.max(0, Math.trunc(n)));
};

export const CONCATENATE: FunctionImpl = (args) => {
  let out = '';
  for (const arg of args) {
    const cells = isRange(arg) ? flatten(arg) : [arg as ExcelValue];
    for (const cell of cells) {
      if (cell instanceof XlError) return cell;
      out += toText(cell);
    }
  }
  return out;
};

export const CONCAT = CONCATENATE;

export const TEXTJOIN: FunctionImpl = (args) => {
  const delim = textArg(args[0]);
  if (isError(delim)) return delim;
  const ignoreEmpty = toNumber(firstOf(args[1] ?? null));
  if (isError(ignoreEmpty)) return ignoreEmpty;
  const parts: string[] = [];
  for (let i = 2; i < args.length; i++) {
    const arg = args[i]!;
    const cells = isRange(arg) ? flatten(arg) : [arg as ExcelValue];
    for (const cell of cells) {
      if (cell instanceof XlError) return cell;
      if (ignoreEmpty !== 0 && cell === null) continue;
      parts.push(toText(cell));
    }
  }
  return parts.join(delim);
};

export const SUBSTITUTE: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  const oldText = textArg(args[1]);
  if (isError(oldText)) return oldText;
  const newText = textArg(args[2]);
  if (isError(newText)) return newText;
  if (oldText === '') return s;

  // 4 番目の引数は「何番目の出現を置換するか」(省略時はすべて)
  const occArg = args[3] === undefined ? 0 : numArg(args[3]);
  if (isError(occArg)) return occArg;
  const occ = Math.trunc(occArg);
  if (occ <= 0) return s.split(oldText).join(newText);

  let count = 0;
  let from = 0;
  for (;;) {
    const idx = s.indexOf(oldText, from);
    if (idx < 0) return s;
    count++;
    if (count === occ) return s.slice(0, idx) + newText + s.slice(idx + oldText.length);
    from = idx + oldText.length;
  }
};

export const FIND: FunctionImpl = (args) => {
  const needle = textArg(args[0]);
  if (isError(needle)) return needle;
  const hay = textArg(args[1]);
  if (isError(hay)) return hay;
  const start = args[2] === undefined ? 1 : numArg(args[2]);
  if (isError(start)) return start;
  const idx = hay.indexOf(needle, start - 1);
  return idx < 0 ? ERR.VALUE() : idx + 1;
};

export const SEARCH: FunctionImpl = (args) => {
  const needle = textArg(args[0]);
  if (isError(needle)) return needle;
  const hay = textArg(args[1]);
  if (isError(hay)) return hay;
  const start = args[2] === undefined ? 1 : numArg(args[2]);
  if (isError(start)) return start;
  const idx = hay.toLowerCase().indexOf(needle.toLowerCase(), start - 1);
  return idx < 0 ? ERR.VALUE() : idx + 1;
};

export const VALUE: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  const cleaned = s.replace(/[, ]/g, '');
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : ERR.VALUE();
};

export const EXACT: FunctionImpl = (args) => {
  const a = textArg(args[0]);
  if (isError(a)) return a;
  const b = textArg(args[1]);
  if (isError(b)) return b;
  return a === b;
};

/** 数値書式の最小実装 (0, #,##0, 0.00, 0%, など) */
function formatNumber(n: number, fmt: string): string {
  if (fmt.toUpperCase() === 'GENERAL') return toText(n);

  const percent = fmt.includes('%');
  let v = percent ? n * 100 : n;

  const decimalsMatch = /\.([0#]+)/.exec(fmt);
  const decimals = decimalsMatch ? decimalsMatch[1]!.replace(/#/g, '').length : 0;

  const useGrouping = /#,##0/.test(fmt);
  const rounded = Math.abs(v).toFixed(decimals);
  let [intPart, fracPart] = rounded.split('.');
  if (useGrouping) intPart = intPart!.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  let out = intPart! + (decimals > 0 ? `.${fracPart}` : '');
  if (v < 0) out = `-${out}`;
  if (percent) out += '%';
  return out;
}

export const TEXT: FunctionImpl = (args) => {
  const v = firstOf(args[0] ?? null);
  if (v instanceof XlError) return v;
  const fmt = textArg(args[1]);
  if (isError(fmt)) return fmt;
  if (typeof v === 'string') {
    // Excel は数値に見える文字列を数値化して書式を適用する ("1" → "1.0")
    const n = Number(v.trim());
    if (v.trim() !== '' && Number.isFinite(n)) return formatValue(n, fmt);
    return v;
  }
  // 空セルは 0 として書式を適用する
  return formatValue(v === null ? 0 : v, fmt);
};

export const TEXT_FUNCTIONS: Record<string, FunctionImpl> = {
  LEN, LEFT, RIGHT, MID, UPPER, LOWER, TRIM, REPT,
  CONCATENATE, CONCAT, TEXTJOIN, SUBSTITUTE, FIND, SEARCH,
  VALUE, EXACT, TEXT,
};
