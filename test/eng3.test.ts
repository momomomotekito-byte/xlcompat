import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { ENG3_FUNCTIONS } from '../src/functions/eng3.ts';
import type { FunctionImpl } from '../src/evaluator.ts';
import type { ExcelValue } from '../src/value.ts';

// index.ts は編集しない。eng3 関数だけを合成した関数表で評価する。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(ENG3_FUNCTIONS),
]);

function calc(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, ALL);
}

const ERROR_CODE = (v: ExcelValue): string | null => (v instanceof XlError ? v.code : null);

/** 数値を相対誤差で比較する。 */
function near(actual: ExcelValue, expected: number, eps = 1e-9): void {
  assert.equal(typeof actual, 'number', `expected number, got ${String(actual)}`);
  const a = actual as number;
  assert.ok(
    Math.abs(a - expected) <= eps * Math.max(1, Math.abs(expected)),
    `expected ~${expected}, got ${a}`,
  );
}

/** 複素数文字列 "a+bi" を { re, im } に分解する。 */
function parseComplexText(text: string): { re: number; im: number } {
  const body = text.endsWith('i') ? text.slice(0, -1) : null;
  if (body === null) return { re: Number(text), im: 0 };
  const part = (s: string, imag: boolean): number => {
    if (s === '' || s === '+') return imag ? 1 : 0;
    if (s === '-') return imag ? -1 : 0;
    return Number(s);
  };
  let split = -1;
  for (let i = body.length - 1; i > 0; i--) {
    const ch = body[i];
    if ((ch === '+' || ch === '-') && body[i - 1] !== 'e' && body[i - 1] !== 'E') {
      split = i;
      break;
    }
  }
  if (split > 0) {
    return { re: part(body.slice(0, split), false), im: part(body.slice(split), true) };
  }
  return { re: 0, im: part(body, true) };
}

function assertComplex(actual: ExcelValue, re: number, im: number, eps = 1e-9): void {
  assert.equal(typeof actual, 'string', `expected complex string, got ${String(actual)}`);
  const got = parseComplexText(actual as string);
  near(got.re, re, eps);
  near(got.im, im, eps);
}

// ---------------------------------------------------------------------------
// 誤差関数
// ---------------------------------------------------------------------------

test('ERF: 1 引数', () => {
  assert.equal(calc('=ERF(0)'), 0);
  near(calc('=ERF(1)'), 0.8427007929497149, 1e-9);
  near(calc('=ERF(2)'), 0.9953222650189527, 1e-9);
  near(calc('=ERF(-1)'), -0.8427007929497149, 1e-9);
  near(calc('=ERF(0.5)'), 0.5204998778130465, 1e-9);
});

test('ERF: lower, upper の区間積分', () => {
  near(calc('=ERF(1,2)'), 0.9953222650189527 - 0.8427007929497149, 1e-9);
  near(calc('=ERF(0,1)'), 0.8427007929497149, 1e-9);
  near(calc('=ERF(-1,1)'), 2 * 0.8427007929497149, 1e-9);
  assert.equal(calc('=ERF(1,1)'), 0);
});

test('ERF.PRECISE / ERFC / ERFC.PRECISE', () => {
  near(calc('=ERF.PRECISE(1)'), 0.8427007929497149, 1e-9);
  near(calc('=ERF.PRECISE(-1)'), -0.8427007929497149, 1e-9);
  near(calc('=ERFC(0)'), 1);
  near(calc('=ERFC(1)'), 0.15729920705028513, 1e-9);
  near(calc('=ERFC(-1)'), 1.8427007929497149, 1e-9);
  near(calc('=ERFC.PRECISE(1)'), 0.15729920705028513, 1e-9);
  near(calc('=ERFC.PRECISE(5)'), 1.5374597944280351e-12, 1e-9);
});

test('ERF / ERFC: エラー伝播と数値以外', () => {
  assert.equal(ERROR_CODE(calc('=ERF("abc")')), '#VALUE!');
  assert.equal(ERROR_CODE(calc('=ERF(1,"abc")')), '#VALUE!');
  assert.equal(ERROR_CODE(calc('=ERF(1/0)')), '#DIV/0!');
  assert.equal(ERROR_CODE(calc('=ERFC("abc")')), '#VALUE!');
});

// ---------------------------------------------------------------------------
// ベッセル関数
// ---------------------------------------------------------------------------

test('BESSELJ: 級数領域', () => {
  assert.equal(calc('=BESSELJ(0,0)'), 1);
  assert.equal(calc('=BESSELJ(0,3)'), 0);
  near(calc('=BESSELJ(1,0)'), 0.7651976865579666, 1e-9);
  near(calc('=BESSELJ(1,1)'), 0.4400505857449335, 1e-9);
  near(calc('=BESSELJ(1,2)'), 0.1149034849319005, 1e-9);
  near(calc('=BESSELJ(2.5,0)'), -0.04838377646819799, 1e-9);
  near(calc('=BESSELJ(-1,1)'), -0.4400505857449335, 1e-9); // 奇数次は符号反転
});

test('BESSELJ: 漸近領域 (x 大)', () => {
  near(calc('=BESSELJ(20,0)'), 0.167024664340583, 1e-7);
  near(calc('=BESSELJ(20,1)'), 0.06683312417585, 1e-7);
});

test('BESSELY: 級数領域', () => {
  near(calc('=BESSELY(1,0)'), 0.08825696421567697, 1e-8);
  near(calc('=BESSELY(1,1)'), -0.7812128213002887, 1e-8);
  near(calc('=BESSELY(1,2)'), -1.6506826068162546, 1e-8);
});

test('BESSELY: 漸近領域は J と Wronskian の関係を満たす', () => {
  const x = 20;
  const j0 = calc('=BESSELJ(20,0)') as number;
  const j1 = calc('=BESSELJ(20,1)') as number;
  const y0 = calc('=BESSELY(20,0)') as number;
  const y1 = calc('=BESSELY(20,1)') as number;
  // J0 Y1 - J1 Y0 = -2/(πx)
  near(j0 * y1 - j1 * y0, -2 / (Math.PI * x), 1e-6);
});

test('BESSELI: 級数領域と漸近領域', () => {
  near(calc('=BESSELI(1,0)'), 1.2660658777520084, 1e-9);
  near(calc('=BESSELI(1,1)'), 0.565159103992485, 1e-9);
  near(calc('=BESSELI(1,2)'), 0.13574766976703828, 1e-9);
  near(calc('=BESSELI(-1,1)'), -0.565159103992485, 1e-9); // 奇数次は符号反転
  near(calc('=BESSELI(-1,0)'), 1.2660658777520084, 1e-9);
  near(calc('=BESSELI(20,0)'), 4.355828255955354e7, 1e-7);
});

test('BESSELK: 級数領域と漸近領域', () => {
  near(calc('=BESSELK(1,0)'), 0.42102443824070834, 1e-8);
  near(calc('=BESSELK(1,1)'), 0.6019072301972346, 1e-8);
  near(calc('=BESSELK(1,2)'), 1.6248388986351774, 1e-8);
  near(calc('=BESSELK(10,0)'), 1.7780062336298777e-5, 1e-7);
});

test('ベッセル関数: 次数は切り捨て、負の次数は #NUM!', () => {
  near(calc('=BESSELJ(1,1.9)'), 0.4400505857449335, 1e-9); // 1.9 -> 1
  assert.equal(ERROR_CODE(calc('=BESSELJ(1,-1)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BESSELI(1,-1)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BESSELK(1,-1)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BESSELY(1,-1)')), '#NUM!');
});

test('ベッセル関数: Y / K は x <= 0 で #NUM!', () => {
  assert.equal(ERROR_CODE(calc('=BESSELY(0,0)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BESSELY(-1,0)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BESSELK(0,0)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BESSELK(-2,0)')), '#NUM!');
});

test('ベッセル関数: 非数値は #VALUE!', () => {
  assert.equal(ERROR_CODE(calc('=BESSELJ("abc",0)')), '#VALUE!');
  assert.equal(ERROR_CODE(calc('=BESSELJ(1,"abc")')), '#VALUE!');
  assert.equal(ERROR_CODE(calc('=BESSELY(1/0,0)')), '#DIV/0!');
});

// ---------------------------------------------------------------------------
// 複素三角関数
// ---------------------------------------------------------------------------

test('IMTAN / IMCOT', () => {
  assert.equal(calc('=IMTAN("0")'), '0');
  // tan(1+i) = (sin2a + i sinh2b)/(cos2a + cosh2b)
  const den = Math.cos(2) + Math.cosh(2);
  assertComplex(calc('=IMTAN("1+i")'), Math.sin(2) / den, Math.sinh(2) / den);
  // cot(1+i) = (sin2a - i sinh2b)/(cosh2b - cos2a)
  const cotDen = Math.cosh(2) - Math.cos(2);
  assertComplex(calc('=IMCOT("1+i")'), Math.sin(2) / cotDen, -Math.sinh(2) / cotDen);
  assert.equal(ERROR_CODE(calc('=IMCOT("0")')), '#NUM!');
});

test('IMSEC / IMCSC', () => {
  assert.equal(calc('=IMSEC("0")'), '1');
  // sec(1+i) = 1 / cos(1+i)
  const cr = Math.cos(1) * Math.cosh(1);
  const ci = -Math.sin(1) * Math.sinh(1);
  const den = cr * cr + ci * ci;
  assertComplex(calc('=IMSEC("1+i")'), cr / den, -ci / den);
  // csc(1+i) = 1 / sin(1+i)
  const sr = Math.sin(1) * Math.cosh(1);
  const si = Math.cos(1) * Math.sinh(1);
  const sden = sr * sr + si * si;
  assertComplex(calc('=IMCSC("1+i")'), sr / sden, -si / sden);
  assert.equal(ERROR_CODE(calc('=IMCSC("0")')), '#NUM!');
});

test('IMSINH / IMCOSH', () => {
  assert.equal(calc('=IMSINH("0")'), '0');
  assert.equal(calc('=IMCOSH("0")'), '1');
  assertComplex(calc('=IMSINH("i")'), 0, Math.sin(1));
  assertComplex(calc('=IMCOSH("i")'), Math.cos(1), 0);
  assertComplex(calc('=IMSINH("1")'), Math.sinh(1), 0);
  assertComplex(calc('=IMCOSH("1")'), Math.cosh(1), 0);
});

test('IMSECH / IMCSCH', () => {
  assert.equal(calc('=IMSECH("0")'), '1');
  // sech(1+i) = 1 / cosh(1+i)
  const hr = Math.cosh(1) * Math.cos(1);
  const hi = Math.sinh(1) * Math.sin(1);
  const den = hr * hr + hi * hi;
  assertComplex(calc('=IMSECH("1+i")'), hr / den, -hi / den);
  // csch(1+i) = 1 / sinh(1+i)
  const sr = Math.sinh(1) * Math.cos(1);
  const si = Math.cosh(1) * Math.sin(1);
  const sden = sr * sr + si * si;
  assertComplex(calc('=IMCSCH("1+i")'), sr / sden, -si / sden);
  assert.equal(ERROR_CODE(calc('=IMCSCH("0")')), '#NUM!');
});

test('複素数: 入力形式のゆらぎ', () => {
  assert.equal(calc('=IMSINH("i")'), calc('=IMSINH("0+1i")'));
  assert.equal(calc('=IMCOSH("2")'), calc('=IMCOSH("2+0i")'));
  assert.equal(calc('=IMTAN("-i")'), calc('=IMTAN("0-i")'));
  assert.equal(calc('=IMSINH("1+2j")'), calc('=IMSINH("1+2i")'));
  assert.equal(calc('=IMSINH(" 1 + 2i ")'), calc('=IMSINH("1+2i")'));
});

test('複素数: 不正な文字列は #NUM!', () => {
  assert.equal(ERROR_CODE(calc('=IMTAN("abc")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMSEC("1+2x")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMCSC("")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMCOT("1+bi")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=IMSINH(1/0)')), '#DIV/0!'); // エラー伝播
});
