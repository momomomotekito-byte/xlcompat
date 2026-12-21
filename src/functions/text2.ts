/**
 * 文字列関数の補完モジュール (text.ts を拡張する)。
 *
 *  - PROPER / REPLACE / CHAR / CODE / UNICHAR / UNICODE
 *  - NUMBERVALUE / TEXTBEFORE / TEXTAFTER
 *  - FIXED / DOLLAR / T / CLEAN
 */

import { firstOf, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber, toText, XlError } from '../value.ts';
import type { ExcelValue } from '../value.ts';
import { currencySymbol } from '../locale.ts';

type StrOrErr = string | XlError;
type NumOrErr = number | XlError;

/** スカラー引数を文字列化する (範囲は左上、欠落は空文字)。 */
function textArg(v: ArgValue | undefined): StrOrErr {
  const s = firstOf(v ?? null);
  if (s instanceof XlError) return s;
  return toText(s);
}

/** スカラー引数を数値化する。 */
function numArg(v: ArgValue | undefined): NumOrErr {
  return toNumber(firstOf(v ?? null));
}

/** 省略可能な数値引数。 */
function optionalNum(v: ArgValue | undefined, fallback: number): NumOrErr {
  return v === undefined ? fallback : toNumber(firstOf(v));
}

/* ------------------------------------------------------------------ */
/* Windows-1252 (Excel の CHAR / CODE が使う 8 ビット文字集合)          */
/* ------------------------------------------------------------------ */

/** 0x80..0x9F の Windows-1252 対応。未定義バイトは null。 */
const CP1252_HIGH: ReadonlyArray<string | null> = [
  '\u20AC', null, '\u201A', '\u0192', '\u201E', '\u2026', '\u2020', '\u2021',
  '\u02C6', '\u2030', '\u0160', '\u2039', '\u0152', null, '\u017D', null,
  null, '\u2018', '\u2019', '\u201C', '\u201D', '\u2022', '\u2013', '\u2014',
  '\u02DC', '\u2122', '\u0161', '\u203A', '\u0153', null, '\u017E', '\u0178',
];

/** コード (1..255) → 文字。 */
function charOf(code: number): string {
  if (code >= 0x80 && code <= 0x9F) {
    return CP1252_HIGH[code - 0x80] ?? String.fromCharCode(code);
  }
  return String.fromCharCode(code);
}

/** 文字 → Windows-1252 のコード (対応表に無ければ Unicode コードポイント)。 */
function codeOf(ch: string): number {
  const cp = ch.codePointAt(0)!;
  const idx = CP1252_HIGH.indexOf(String.fromCodePoint(cp));
  return idx >= 0 ? idx + 0x80 : cp;
}

/* ------------------------------------------------------------------ */
/* 単純な文字列関数                                                    */
/* ------------------------------------------------------------------ */

export const PROPER: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  let out = '';
  let prevLetter = false;
  for (const ch of s) {
    const isLetter = /\p{L}/u.test(ch);
    out += isLetter && !prevLetter ? ch.toUpperCase() : ch.toLowerCase();
    prevLetter = isLetter;
  }
  return out;
};

export const REPLACE: FunctionImpl = (args) => {
  const oldText = textArg(args[0]);
  if (isError(oldText)) return oldText;
  const start = numArg(args[1]);
  if (isError(start)) return start;
  const count = numArg(args[2]);
  if (isError(count)) return count;
  const newText = textArg(args[3]);
  if (isError(newText)) return newText;
  if (start < 1 || count < 0) return ERR.VALUE();
  // サロゲートペアを 1 文字として扱う
  const chars = Array.from(oldText);
  const from = Math.trunc(start) - 1;
  const n = Math.trunc(count);
  return chars.slice(0, from).join('') + newText + chars.slice(from + n).join('');
};

export const CHAR: FunctionImpl = (args) => {
  const n = numArg(args[0]);
  if (isError(n)) return n;
  const code = Math.trunc(n);
  if (code < 1 || code > 255) return ERR.VALUE();
  return charOf(code);
};

export const CODE: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  if (s === '') return ERR.VALUE();
  return codeOf(String.fromCodePoint(s.codePointAt(0)!));
};

export const UNICHAR: FunctionImpl = (args) => {
  const n = numArg(args[0]);
  if (isError(n)) return n;
  const cp = Math.trunc(n);
  // 0 とサロゲート単体は不正
  if (cp < 1 || cp > 0x10FFFF || (cp >= 0xD800 && cp <= 0xDFFF)) return ERR.VALUE();
  return String.fromCodePoint(cp);
};

export const UNICODE: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  if (s === '') return ERR.VALUE();
  return s.codePointAt(0)!;
};

export const CLEAN: FunctionImpl = (args) => {
  const s = textArg(args[0]);
  if (isError(s)) return s;
  // Excel の CLEAN は非表示の制御文字 (0..31) を除去する
  return s.replace(/[\u0000-\u001F]/g, '');
};

export const T: FunctionImpl = (args) => {
  const v = firstOf(args[0] ?? null);
  if (v instanceof XlError) return v; // Excel はエラーを伝播する
  return typeof v === 'string' ? v : '';
};

/* ------------------------------------------------------------------ */
/* 数値文字列の解析                                                    */
/* ------------------------------------------------------------------ */

/** 区切り引数の先頭 1 文字 (省略・空文字は既定値)。 */
function separatorArg(v: ArgValue | undefined, fallback: string): StrOrErr {
  if (v === undefined) return fallback;
  const s = textArg(v);
  if (isError(s)) return s;
  return s === '' ? fallback : String.fromCodePoint(s.codePointAt(0)!);
}

export const NUMBERVALUE: FunctionImpl = (args) => {
  const text = textArg(args[0]);
  if (isError(text)) return text;
  const dec = separatorArg(args[1], '.');
  if (isError(dec)) return dec;
  const grp = separatorArg(args[2], ',');
  if (isError(grp)) return grp;
  if (dec === grp) return ERR.VALUE();

  let s = text.trim();
  // 末尾の % は 1 つにつき 1/100
  let percent = 0;
  while (s.endsWith('%')) {
    s = s.slice(0, -1);
    percent++;
  }
  // 空白は無視される
  s = s.replace(/\s+/g, '');
  if (s === '') return 0;
  if (grp !== '') s = s.split(grp).join('');
  if (dec !== '.') s = s.split(dec).join('.');

  if (!/^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(s)) return ERR.VALUE();
  const n = Number(s);
  if (!Number.isFinite(n)) return ERR.VALUE();
  return n / 100 ** percent;
};

/* ------------------------------------------------------------------ */
/* TEXTBEFORE / TEXTAFTER                                              */
/* ------------------------------------------------------------------ */

/** delimiter の出現位置 (先頭インデックス) を列挙する。 */
function occurrences(text: string, delim: string, caseInsensitive: boolean): number[] {
  const out: number[] = [];
  const hay = caseInsensitive ? text.toLowerCase() : text;
  const needle = caseInsensitive ? delim.toLowerCase() : delim;
  if (needle === '') return out;
  let idx = hay.indexOf(needle);
  while (idx >= 0) {
    out.push(idx);
    idx = hay.indexOf(needle, idx + needle.length);
  }
  return out;
}

function textSplit(args: ArgValue[], side: 'before' | 'after'): ExcelValue {
  const text = textArg(args[0]);
  if (isError(text)) return text;
  const delim = textArg(args[1]);
  if (isError(delim)) return delim;
  if (delim === '') return ERR.VALUE();

  const instance = optionalNum(args[2], 1);
  if (isError(instance)) return instance;
  const n = Math.trunc(instance);
  if (n === 0) return ERR.VALUE();

  const matchMode = optionalNum(args[3], 0);
  if (isError(matchMode)) return matchMode;
  const mm = Math.trunc(matchMode);
  if (mm !== 0 && mm !== 1) return ERR.VALUE();

  const matchEnd = optionalNum(args[4], 0);
  if (isError(matchEnd)) return matchEnd;
  const me = Math.trunc(matchEnd);
  if (me !== 0 && me !== 1) return ERR.VALUE();

  const ifNotFound: ExcelValue | undefined =
    args[5] === undefined ? undefined : firstOf(args[5]);

  const positions = occurrences(text, delim, mm === 1);
  if (me === 1) positions.push(text.length); // 文字列末尾も区切りとみなす

  const idx = n > 0 ? n - 1 : positions.length + n;
  if (idx < 0 || idx >= positions.length) {
    return ifNotFound === undefined ? ERR.NA() : ifNotFound;
  }
  const at = positions[idx]!;
  return side === 'before' ? text.slice(0, at) : text.slice(at + delim.length);
}

export const TEXTBEFORE: FunctionImpl = (args) => textSplit(args, 'before');
export const TEXTAFTER: FunctionImpl = (args) => textSplit(args, 'after');

/* ------------------------------------------------------------------ */
/* 数値の書式化                                                        */
/* ------------------------------------------------------------------ */

/** Excel と同じ「0 から遠ざかる方向への四捨五入」。 */
function roundHalfAway(n: number, decimals: number): number {
  const f = 10 ** decimals;
  const scaled = n * f;
  const abs = Math.abs(scaled);
  // 2.675 のような 2 進誤差対策として相対イプシロンを足す
  const rounded = Math.floor(abs + 0.5 + Number.EPSILON * abs);
  return (n < 0 ? -rounded : rounded) / f;
}

function formatFixed(n: number, decimals: number, noCommas: boolean): string {
  const d = Math.max(0, Math.trunc(decimals));
  const rounded = roundHalfAway(n, Math.trunc(decimals));
  const negative = rounded < 0;
  const abs = Math.abs(rounded);

  let body = abs.toFixed(d);
  if (!noCommas) {
    const [intPart, fracPart] = body.split('.');
    const grouped = intPart!.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    body = fracPart === undefined ? grouped : `${grouped}.${fracPart}`;
  }
  return negative ? `-${body}` : body;
}

export const FIXED: FunctionImpl = (args) => {
  const n = numArg(args[0]);
  if (isError(n)) return n;
  const decimals = optionalNum(args[1], 2);
  if (isError(decimals)) return decimals;
  const noCommas = optionalNum(args[2], 0);
  if (isError(noCommas)) return noCommas;
  return formatFixed(n, Math.trunc(decimals), noCommas !== 0);
};

export const DOLLAR: FunctionImpl = (args) => {
  const n = numArg(args[0]);
  if (isError(n)) return n;
  const decimals = optionalNum(args[1], 2);
  if (isError(decimals)) return decimals;
  const body = formatFixed(Math.abs(n), Math.trunc(decimals), false);
  const sym = currencySymbol();
  // Excel の通貨書式: 負値は括弧で囲む
  return n < 0 ? `(${sym}${body})` : `${sym}${body}`;
};

export const TEXT2_FUNCTIONS: Record<string, FunctionImpl> = {
  PROPER, REPLACE, CHAR, CODE, UNICHAR, UNICODE, NUMBERVALUE,
  TEXTBEFORE, TEXTAFTER, FIXED, DOLLAR, T, CLEAN,
};
