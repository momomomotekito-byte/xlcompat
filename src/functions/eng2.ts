/**
 * エンジニアリング関数 (第 2 弾)。
 *
 *  - CONVERT: 単位変換 (長さ・重さ・時間・温度・体積・面積・速度・情報量)
 *  - BITLSHIFT / BITRSHIFT: ビットシフト
 *  - 複素数関数 (COMPLEX, IM*)
 *
 * 複素数は内部では { re, im } で計算し、Excel の表示形式
 * ("3+4i", "3-4i", "3", "4i", "i", "-i") に戻す。
 */

import { firstOf, flatten } from '../evaluator.ts';
import type { ArgValue, FunctionImpl } from '../evaluator.ts';
import { ERR, isError, numberToText, toNumber } from '../value.ts';
import type { ExcelValue, XlError } from '../value.ts';

// ---------------------------------------------------------------------------
// 引数ヘルパー
// ---------------------------------------------------------------------------

/** 先頭セルを数値として読む。 */
function numArg(arg: ArgValue | undefined): number | XlError {
  if (arg === undefined) return ERR.VALUE();
  const v = firstOf(arg);
  if (isError(v)) return v;
  return toNumber(v);
}

/** 先頭セルを文字列として読む (単位名など)。 */
function textArg(arg: ArgValue | undefined): string | XlError {
  if (arg === undefined) return ERR.VALUE();
  const v = firstOf(arg);
  if (isError(v)) return v;
  if (v === null) return '';
  if (typeof v === 'string') return v;
  return ERR.NA();
}

// ---------------------------------------------------------------------------
// CONVERT
// ---------------------------------------------------------------------------

interface Unit {
  /** 次元 (同じ次元同士でのみ変換できる) */
  dim: string;
  /** 基準単位への倍率 */
  factor: number;
}

const UNITS: Record<string, Unit> = {
  // 長さ (基準: m)
  m: { dim: 'length', factor: 1 },
  km: { dim: 'length', factor: 1000 },
  cm: { dim: 'length', factor: 0.01 },
  mm: { dim: 'length', factor: 0.001 },
  in: { dim: 'length', factor: 0.0254 },
  ft: { dim: 'length', factor: 0.3048 },
  yd: { dim: 'length', factor: 0.9144 },
  mi: { dim: 'length', factor: 1609.344 },
  Nmi: { dim: 'length', factor: 1852 },

  // 重さ (基準: g)
  g: { dim: 'mass', factor: 1 },
  kg: { dim: 'mass', factor: 1000 },
  lbm: { dim: 'mass', factor: 453.59237 },
  ozm: { dim: 'mass', factor: 28.349523125 },
  ton: { dim: 'mass', factor: 907184.74 }, // Excel の "ton" は米トン (2000 lbm)

  // 時間 (基準: sec)
  sec: { dim: 'time', factor: 1 },
  min: { dim: 'time', factor: 60 },
  hr: { dim: 'time', factor: 3600 },
  day: { dim: 'time', factor: 86400 },
  yr: { dim: 'time', factor: 31557600 }, // 365.25 日

  // 体積 (基準: l)
  l: { dim: 'volume', factor: 1 },
  gal: { dim: 'volume', factor: 3.785411784 },
  qt: { dim: 'volume', factor: 0.946352946 },
  pt: { dim: 'volume', factor: 0.473176473 },
  cup: { dim: 'volume', factor: 0.2365882365 },
  floz: { dim: 'volume', factor: 0.0295735295625 },
  m3: { dim: 'volume', factor: 1000 },

  // 面積 (基準: m2)
  m2: { dim: 'area', factor: 1 },
  ft2: { dim: 'area', factor: 0.09290304 },
  in2: { dim: 'area', factor: 0.00064516 },
  ha: { dim: 'area', factor: 10000 },
  ac: { dim: 'area', factor: 4046.8564224 },

  // 速度 (基準: m/s)
  'm/s': { dim: 'speed', factor: 1 },
  mph: { dim: 'speed', factor: 0.44704 },
  kn: { dim: 'speed', factor: 1852 / 3600 },

  // 情報量 (基準: bit)
  bit: { dim: 'info', factor: 1 },
  byte: { dim: 'info', factor: 8 },
};

const TEMP_UNITS = new Set(['C', 'F', 'K']);

function toKelvin(n: number, unit: string): number {
  if (unit === 'C') return n + 273.15;
  if (unit === 'F') return ((n - 32) * 5) / 9 + 273.15;
  return n; // K
}

function fromKelvin(k: number, unit: string): number {
  if (unit === 'C') return k - 273.15;
  if (unit === 'F') return ((k - 273.15) * 9) / 5 + 32;
  return k; // K
}

const CONVERT: FunctionImpl = (args) => {
  const n = numArg(args[0]);
  if (isError(n)) return n;
  const from = textArg(args[1]);
  if (isError(from)) return from;
  const to = textArg(args[2]);
  if (isError(to)) return to;

  const fromTemp = TEMP_UNITS.has(from);
  const toTemp = TEMP_UNITS.has(to);
  if (fromTemp || toTemp) {
    if (!fromTemp || !toTemp) return ERR.NA();
    if (from === to) return n;
    const k = toKelvin(n, from);
    if (k < 0) return ERR.NUM(); // 絶対零度未満
    return fromKelvin(k, to);
  }

  const u = UNITS[from];
  const t = UNITS[to];
  if (u === undefined || t === undefined) return ERR.NA(); // 未知の単位
  if (u.dim !== t.dim) return ERR.NA(); // 次元が違う
  return (n * u.factor) / t.factor;
};

// ---------------------------------------------------------------------------
// BITLSHIFT / BITRSHIFT
// ---------------------------------------------------------------------------

const MAX_BIT_VALUE = 2 ** 48 - 1;

/** eff > 0 なら左シフト、eff < 0 なら右シフト。 */
function bitShift(nArg: ArgValue | undefined, shiftArg: ArgValue | undefined, effSign: 1 | -1): ExcelValue {
  const n = numArg(nArg);
  if (isError(n)) return n;
  const s = numArg(shiftArg);
  if (isError(s)) return s;

  const value = Math.trunc(n);
  const shift = Math.trunc(s);
  if (value < 0 || value > MAX_BIT_VALUE) return ERR.NUM();
  if (shift < -53 || shift > 53) return ERR.NUM();

  const eff = shift * effSign;
  const big = BigInt(value);
  const r = eff >= 0 ? big << BigInt(eff) : big >> BigInt(-eff);
  if (r < 0n || r > BigInt(MAX_BIT_VALUE)) return ERR.NUM();
  return Number(r);
}

const BITLSHIFT: FunctionImpl = (args) => bitShift(args[0], args[1], 1);
const BITRSHIFT: FunctionImpl = (args) => bitShift(args[0], args[1], -1);

// ---------------------------------------------------------------------------
// 複素数
// ---------------------------------------------------------------------------

interface Complex {
  re: number;
  im: number;
}

const NUMBER_PATTERN = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/**
 * 複素数文字列を { re, im } に変換する。
 * 受け付ける形式: "a+bi", "a-bi", "a", "bi", "i", "-i", "a+bj" など。
 * 不正なら #NUM!。
 */
function parseComplex(value: ExcelValue): Complex | XlError {
  if (isError(value)) return value;
  if (value === null) return { re: 0, im: 0 };
  if (typeof value === 'number') return { re: value, im: 0 };
  if (typeof value === 'boolean') return ERR.VALUE();

  // 空白は無視する
  const s = value.replace(/\s+/g, '');
  if (s === '') return ERR.NUM();

  const last = s.slice(-1).toLowerCase();
  const hasImaginaryUnit = last === 'i' || last === 'j' || last === 'k';

  if (!hasImaginaryUnit) {
    if (!NUMBER_PATTERN.test(s)) return ERR.NUM();
    const re = Number(s);
    return Number.isFinite(re) ? { re, im: 0 } : ERR.NUM();
  }

  const body = s.slice(0, -1);
  if (body === '' || body === '+') return { re: 0, im: 1 };
  if (body === '-') return { re: 0, im: -1 };

  // 実部と虚部の境界: 指数部 (e/E の直後) ではない最後の符号
  let split = -1;
  for (let i = body.length - 1; i > 0; i--) {
    const ch = body[i];
    if (ch !== '+' && ch !== '-') continue;
    const prev = body[i - 1];
    if (prev === 'e' || prev === 'E') continue;
    split = i;
    break;
  }

  let reText = '0';
  let imText = body;
  if (split > 0) {
    reText = body.slice(0, split);
    imText = body.slice(split);
  }
  if (imText === '+') imText = '+1';
  if (imText === '-') imText = '-1';

  if (!NUMBER_PATTERN.test(reText) || !NUMBER_PATTERN.test(imText)) return ERR.NUM();
  const re = Number(reText);
  const im = Number(imText);
  if (!Number.isFinite(re) || !Number.isFinite(im)) return ERR.NUM();
  return { re, im };
}

/** 15 桁有効数字に丸め、-0 を 0 にする。 */
function tidy(x: number): number {
  if (!Number.isFinite(x)) return x;
  const r = Number.parseFloat(x.toPrecision(15));
  return Object.is(r, -0) ? 0 : r;
}

/** 複素数を Excel の表示形式にする。微小な誤差は 0 に丸める。 */
function formatComplex(c: Complex): string {
  const scale = Math.max(1, Math.abs(c.re), Math.abs(c.im));
  let re = Math.abs(c.re) < 1e-12 * scale ? 0 : c.re;
  let im = Math.abs(c.im) < 1e-12 * scale ? 0 : c.im;
  re = tidy(re);
  im = tidy(im);

  if (im === 0) return numberToText(re);
  const imText = im === 1 ? 'i' : im === -1 ? '-i' : `${numberToText(im)}i`;
  if (re === 0) return imText;
  return `${numberToText(re)}${im > 0 ? '+' : ''}${imText}`;
}

/** 有限性を確認してから文字列化する。 */
function complexResult(c: Complex): ExcelValue {
  if (!Number.isFinite(c.re) || !Number.isFinite(c.im)) return ERR.NUM();
  return formatComplex(c);
}

function complexArg(arg: ArgValue | undefined): Complex | XlError {
  if (arg === undefined) return ERR.VALUE();
  return parseComplex(firstOf(arg));
}

function cAdd(a: Complex, b: Complex): Complex {
  return { re: a.re + b.re, im: a.im + b.im };
}
function cSub(a: Complex, b: Complex): Complex {
  return { re: a.re - b.re, im: a.im - b.im };
}
function cMul(a: Complex, b: Complex): Complex {
  return { re: a.re * b.re - a.im * b.im, im: a.re * b.im + a.im * b.re };
}
function cDiv(a: Complex, b: Complex): Complex | XlError {
  const den = b.re * b.re + b.im * b.im;
  if (den === 0) return ERR.NUM();
  return { re: (a.re * b.re + a.im * b.im) / den, im: (a.im * b.re - a.re * b.im) / den };
}
function cAbs(z: Complex): number {
  return Math.hypot(z.re, z.im);
}

const COMPLEX: FunctionImpl = (args) => {
  const re = numArg(args[0]);
  if (isError(re)) return re;
  const im = numArg(args[1]);
  if (isError(im)) return im;

  let suffix = 'i';
  if (args[2] !== undefined) {
    const s = textArg(args[2]);
    if (isError(s)) return s;
    if (s !== 'i' && s !== 'j' && s !== 'k') return ERR.VALUE();
    suffix = s;
  }

  // suffix を差し替えて整形する
  const text = formatComplex({ re, im });
  return suffix === 'i' ? text : text.replace(/i/g, suffix);
};

const IMREAL: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  return isError(z) ? z : z.re;
};

const IMAGINARY: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  return isError(z) ? z : z.im;
};

const IMABS: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  return isError(z) ? z : cAbs(z);
};

const IMARGUMENT: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  if (z.re === 0 && z.im === 0) return ERR.DIV0();
  return Math.atan2(z.im, z.re);
};

const IMSUM: FunctionImpl = (args) => {
  let acc: Complex = { re: 0, im: 0 };
  for (const arg of args) {
    for (const cell of flatten(arg)) {
      const z = parseComplex(cell);
      if (isError(z)) return z;
      acc = cAdd(acc, z);
    }
  }
  return complexResult(acc);
};

const IMPRODUCT: FunctionImpl = (args) => {
  let acc: Complex = { re: 1, im: 0 };
  for (const arg of args) {
    for (const cell of flatten(arg)) {
      const z = parseComplex(cell);
      if (isError(z)) return z;
      acc = cMul(acc, z);
    }
  }
  return complexResult(acc);
};

const IMSUB: FunctionImpl = (args) => {
  const a = complexArg(args[0]);
  if (isError(a)) return a;
  const b = complexArg(args[1]);
  if (isError(b)) return b;
  return complexResult(cSub(a, b));
};

const IMDIV: FunctionImpl = (args) => {
  const a = complexArg(args[0]);
  if (isError(a)) return a;
  const b = complexArg(args[1]);
  if (isError(b)) return b;
  const r = cDiv(a, b);
  return isError(r) ? r : complexResult(r);
};

/** 整数乗 (誤差を抑えるため繰り返し二乗法)。 */
function integerPower(base: Complex, n: number): Complex | XlError {
  if (n === 0) {
    return base.re === 0 && base.im === 0 ? ERR.NUM() : { re: 1, im: 0 };
  }
  let exp = Math.abs(n);
  let result: Complex = { re: 1, im: 0 };
  let b = base;
  while (exp > 0) {
    if (exp % 2 === 1) result = cMul(result, b);
    b = cMul(b, b);
    exp = Math.floor(exp / 2);
  }
  if (n < 0) {
    const inv = cDiv({ re: 1, im: 0 }, result);
    if (isError(inv)) return inv;
    return inv;
  }
  return result;
}

const IMPOWER: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  const n = numArg(args[1]);
  if (isError(n)) return n;

  if (Number.isInteger(n) && Math.abs(n) <= 1000) {
    const r = integerPower(z, n);
    return isError(r) ? r : complexResult(r);
  }

  const r = cAbs(z);
  const theta = Math.atan2(z.im, z.re);
  if (r === 0) return n > 0 ? '0' : ERR.NUM();
  const mag = Math.pow(r, n);
  return complexResult({ re: mag * Math.cos(n * theta), im: mag * Math.sin(n * theta) });
};

const IMSQRT: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  if (z.re === 0 && z.im === 0) return '0';
  const r = Math.sqrt(cAbs(z));
  const theta = Math.atan2(z.im, z.re) / 2;
  return complexResult({ re: r * Math.cos(theta), im: r * Math.sin(theta) });
};

const IMCONJUGATE: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  return isError(z) ? z : complexResult({ re: z.re, im: -z.im });
};

const IMEXP: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  const mag = Math.exp(z.re);
  return complexResult({ re: mag * Math.cos(z.im), im: mag * Math.sin(z.im) });
};

const IMLN: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  if (z.re === 0 && z.im === 0) return ERR.NUM();
  return complexResult({ re: Math.log(cAbs(z)), im: Math.atan2(z.im, z.re) });
};

const IMLOG10: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  if (z.re === 0 && z.im === 0) return ERR.NUM();
  return complexResult({ re: Math.log10(cAbs(z)), im: Math.atan2(z.im, z.re) / Math.LN10 });
};

const IMLOG2: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  if (z.re === 0 && z.im === 0) return ERR.NUM();
  return complexResult({ re: Math.log2(cAbs(z)), im: Math.atan2(z.im, z.re) / Math.LN2 });
};

const IMLOG: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  if (z.re === 0 && z.im === 0) return ERR.NUM();
  const base = args[1] === undefined ? 10 : toNumber(firstOf(args[1]));
  if (isError(base)) return base;
  if (base <= 0 || base === 1) return ERR.NUM();
  const lnBase = Math.log(base);
  return complexResult({ re: Math.log(cAbs(z)) / lnBase, im: Math.atan2(z.im, z.re) / lnBase });
};

const IMSIN: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  return complexResult({
    re: Math.sin(z.re) * Math.cosh(z.im),
    im: Math.cos(z.re) * Math.sinh(z.im),
  });
};

const IMCOS: FunctionImpl = (args) => {
  const z = complexArg(args[0]);
  if (isError(z)) return z;
  return complexResult({
    re: Math.cos(z.re) * Math.cosh(z.im),
    im: -Math.sin(z.re) * Math.sinh(z.im),
  });
};

// ---------------------------------------------------------------------------

export const ENG2_FUNCTIONS: Record<string, FunctionImpl> = {
  CONVERT,
  BITLSHIFT,
  BITRSHIFT,
  COMPLEX,
  IMREAL,
  IMAGINARY,
  IMABS,
  IMARGUMENT,
  IMSUM,
  IMSUB,
  IMPRODUCT,
  IMDIV,
  IMPOWER,
  IMSQRT,
  IMCONJUGATE,
  IMEXP,
  IMLN,
  IMLOG,
  IMLOG10,
  IMLOG2,
  IMSIN,
  IMCOS,
};
