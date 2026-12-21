import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, FUNCTIONS, Sheet } from '../src/index.ts';
import { DIST_FUNCTIONS } from '../src/functions/dist.ts';
import { evaluate } from '../src/evaluator.ts';
import { parseFormula } from '../src/parser.ts';
import { XlError } from '../src/value.ts';
import type { ExcelValue } from '../src/value.ts';

/** 既存の関数表に DIST_FUNCTIONS を合成したもの。 */
const FNS = new Map([...FUNCTIONS, ...Object.entries(DIST_FUNCTIONS)]);

/** スカラー結果は recalc で確認する。 */
function rc(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

/** 配列形状の確認は evaluate で行う (recalc は左上セルに潰すため)。 */
function ev(formula: string, sheet: Sheet = new Sheet()): ExcelValue[][] {
  return evaluate(parseFormula(formula), { sheet, functions: FNS }) as ExcelValue[][];
}

function close(actual: ExcelValue, expected: number, tol = 1e-6): void {
  assert.equal(typeof actual, 'number', `number expected, got ${String(actual)}`);
  assert.ok(
    Math.abs((actual as number) - expected) <= tol,
    `${String(actual)} != ${expected} (tol ${tol})`,
  );
}

function errCode(v: ExcelValue): string {
  assert.ok(v instanceof XlError, `error expected, got ${String(v)}`);
  return (v as XlError).code;
}

function cellError(v: ExcelValue | undefined): string {
  assert.ok(v instanceof XlError, `error cell expected, got ${String(v)}`);
  return (v as XlError).code;
}

/* ------------------------------ 正規分布 ------------------------------ */

test('NORM.S.DIST', () => {
  close(rc('=NORM.S.DIST(0,TRUE)'), 0.5, 1e-12);
  close(rc('=NORM.S.DIST(1.96,TRUE)'), 0.9750021048517795, 1e-6);
  close(rc('=NORM.S.DIST(-1,TRUE)'), 0.15865525393145707, 1e-6);
  close(rc('=NORM.S.DIST(0,FALSE)'), 0.3989422804014327, 1e-12);
  close(rc('=NORM.S.DIST(1,FALSE)'), 0.24197072451914337, 1e-12);
  assert.equal(errCode(rc('=NORM.S.DIST("x",TRUE)')), '#VALUE!');
});

test('NORM.S.INV', () => {
  close(rc('=NORM.S.INV(0.975)'), 1.959963984540054, 1e-8);
  close(rc('=NORM.S.INV(0.5)'), 0, 1e-12);
  close(rc('=NORM.S.INV(0.025)'), -1.959963984540054, 1e-8);
  close(rc('=NORM.S.INV(0.001)'), -3.090232306167813, 1e-7);
  assert.equal(errCode(rc('=NORM.S.INV(0)')), '#NUM!');
  assert.equal(errCode(rc('=NORM.S.INV(1)')), '#NUM!');
});

test('NORM.DIST / NORM.INV', () => {
  close(rc('=NORM.DIST(1,0,1,TRUE)'), 0.8413447460685429, 1e-6);
  close(rc('=NORM.DIST(10,10,2,TRUE)'), 0.5, 1e-12);
  close(rc('=NORM.DIST(10,10,2,FALSE)'), 0.19947114020071635, 1e-12);
  close(rc('=NORM.INV(0.975,0,1)'), 1.959963984540054, 1e-8);
  close(rc('=NORM.INV(0.5,10,2)'), 10, 1e-12);
  close(rc('=NORM.INV(0.8413447460685429,5,3)'), 8, 1e-6);
  assert.equal(errCode(rc('=NORM.DIST(1,0,0,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=NORM.INV(0.5,0,-1)')), '#NUM!');
});

/* --------------------------- 指数・ポアソン --------------------------- */

test('EXPON.DIST', () => {
  close(rc('=EXPON.DIST(1,1,TRUE)'), 1 - Math.exp(-1), 1e-12);
  close(rc('=EXPON.DIST(1,1,FALSE)'), Math.exp(-1), 1e-12);
  close(rc('=EXPON.DIST(2,0.5,TRUE)'), 1 - Math.exp(-1), 1e-12);
  close(rc('=EXPON.DIST(0,3,TRUE)'), 0, 1e-12);
  assert.equal(errCode(rc('=EXPON.DIST(-1,1,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=EXPON.DIST(1,0,TRUE)')), '#NUM!');
});

test('POISSON.DIST', () => {
  close(rc('=POISSON.DIST(2,3,TRUE)'), 0.42319008112684353, 1e-9);
  close(rc('=POISSON.DIST(2,3,FALSE)'), 0.22404180765538775, 1e-9);
  // 非整数の x は切り捨て
  close(rc('=POISSON.DIST(2.9,3,TRUE)'), 0.42319008112684353, 1e-9);
  close(rc('=POISSON.DIST(0,0,TRUE)'), 1, 1e-12);
  close(rc('=POISSON.DIST(0,0,FALSE)'), 1, 1e-12);
  close(rc('=POISSON.DIST(1,0,FALSE)'), 0, 1e-12);
  close(rc('=POISSON.DIST(10,3,TRUE)'), 0.9997076629137216, 1e-9);
  assert.equal(errCode(rc('=POISSON.DIST(-1,3,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=POISSON.DIST(1,-3,TRUE)')), '#NUM!');
});

/* ------------------------------ 二項分布 ------------------------------ */

test('BINOM.DIST', () => {
  close(rc('=BINOM.DIST(2,5,0.5,FALSE)'), 0.3125, 1e-12);
  close(rc('=BINOM.DIST(2,5,0.5,TRUE)'), 0.5, 1e-12);
  close(rc('=BINOM.DIST(3,5,0.5,TRUE)'), 0.8125, 1e-12);
  close(rc('=BINOM.DIST(0,10,0.2,FALSE)'), 0.8 ** 10, 1e-12);
  assert.equal(errCode(rc('=BINOM.DIST(6,5,0.5,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=BINOM.DIST(-1,5,0.5,TRUE)')), '#NUM!');
  assert.equal(errCode(rc('=BINOM.DIST(2,5,1.5,TRUE)')), '#NUM!');
});

test('BINOM.INV', () => {
  assert.equal(rc('=BINOM.INV(5,0.5,0.5)'), 2);
  assert.equal(rc('=BINOM.INV(5,0.5,0.9)'), 4);
  assert.equal(rc('=BINOM.INV(5,0.5,0)'), 0);
  assert.equal(rc('=BINOM.INV(5,0.5,1)'), 5);
  assert.equal(rc('=BINOM.INV(5,0,0.3)'), 0);
  assert.equal(rc('=BINOM.INV(5,1,0.3)'), 5);
  assert.equal(errCode(rc('=BINOM.INV(5,1.5,0.5)')), '#NUM!');
  assert.equal(errCode(rc('=BINOM.INV(5,0.5,-0.1)')), '#NUM!');
});

/* --------------------------- その他の統計 ----------------------------- */

test('FISHER / FISHERINV', () => {
  close(rc('=FISHER(0.5)'), Math.atanh(0.5), 1e-12);
  close(rc('=FISHERINV(0.5493061443340549)'), 0.5, 1e-12);
  close(rc('=FISHER(0)'), 0, 1e-12);
  close(rc('=FISHERINV(FISHER(0.75))'), 0.75, 1e-12);
  assert.equal(errCode(rc('=FISHER(1)')), '#NUM!');
  assert.equal(errCode(rc('=FISHER(-1)')), '#NUM!');
});

test('GAMMALN / GAMMA', () => {
  close(rc('=GAMMALN(5)'), Math.log(24), 1e-12);
  close(rc('=GAMMALN(1)'), 0, 1e-12);
  close(rc('=GAMMALN(0.5)'), Math.log(Math.sqrt(Math.PI)), 1e-12);
  close(rc('=GAMMA(5)'), 24, 1e-9);
  close(rc('=GAMMA(0.5)'), Math.sqrt(Math.PI), 1e-12);
  close(rc('=GAMMA(-0.5)'), -2 * Math.sqrt(Math.PI), 1e-12);
  close(rc('=GAMMA(1)'), 1, 1e-12);
  assert.equal(errCode(rc('=GAMMALN(0)')), '#NUM!');
  assert.equal(errCode(rc('=GAMMALN(-1)')), '#NUM!');
  assert.equal(errCode(rc('=GAMMA(0)')), '#NUM!');
  assert.equal(errCode(rc('=GAMMA(-1)')), '#NUM!');
});

/* ------------------------------ TEXTSPLIT ----------------------------- */

test('TEXTSPLIT: 列分割 (1 区切り)', () => {
  assert.deepEqual(ev('=TEXTSPLIT("a,b,c",",")'), [['a', 'b', 'c']]);
  assert.deepEqual(ev('=TEXTSPLIT("a::b::c","::")'), [['a', 'b', 'c']]);
  assert.deepEqual(ev('=TEXTSPLIT("a,,b",",")'), [['a', '', 'b']]);
});

test('TEXTSPLIT: 行分割 (行区切りのみ)', () => {
  assert.deepEqual(ev('=TEXTSPLIT("a;b",,";")'), [['a'], ['b']]);
});

test('TEXTSPLIT: 行 × 列', () => {
  assert.deepEqual(ev('=TEXTSPLIT("a,b;c,d",",",";")'), [
    ['a', 'b'],
    ['c', 'd'],
  ]);
  assert.deepEqual(ev('=TEXTSPLIT("a1|a2#b1|b2","|","#")'), [
    ['a1', 'a2'],
    ['b1', 'b2'],
  ]);
});

test('TEXTSPLIT: ignore_empty と不足セルの詰め物', () => {
  assert.deepEqual(ev('=TEXTSPLIT("a,,b",",",,TRUE)'), [['a', 'b']]);
  const ragged = ev('=TEXTSPLIT("a,b;c",",",";")');
  assert.equal(ragged.length, 2);
  assert.deepEqual(ragged[0], ['a', 'b']);
  assert.equal(ragged[1]?.[0], 'c');
  assert.equal(cellError(ragged[1]?.[1]), '#N/A');
});

/* --------------------------- WRAPROWS / WRAPCOLS ---------------------- */

test('WRAPROWS', () => {
  const w = ev('=WRAPROWS(SEQUENCE(5),2)');
  assert.deepEqual(w[0], [1, 2]);
  assert.deepEqual(w[1], [3, 4]);
  assert.deepEqual(w[2]?.[0], 5);
  assert.equal(cellError(w[2]?.[1]), '#N/A');
  assert.deepEqual(ev('=WRAPROWS(SEQUENCE(4),2,0)'), [
    [1, 2],
    [3, 4],
  ]);
  assert.deepEqual(ev('=WRAPROWS(SEQUENCE(3),5,"x")'), [[1, 2, 3, 'x', 'x']]);
  assert.equal(errCode(rc('=WRAPROWS(SEQUENCE(3),0)')), '#NUM!');
});

test('WRAPCOLS', () => {
  const c = ev('=WRAPCOLS(SEQUENCE(5),3)');
  assert.equal(c.length, 3);
  assert.deepEqual(c[0], [1, 4]);
  assert.deepEqual(c[1], [2, 5]);
  assert.deepEqual(c[2]?.[0], 3);
  assert.equal(cellError(c[2]?.[1]), '#N/A');
  assert.deepEqual(ev('=WRAPCOLS(SEQUENCE(4),2,0)'), [
    [1, 3],
    [2, 4],
  ]);
  assert.equal(errCode(rc('=WRAPCOLS(SEQUENCE(3),0)')), '#NUM!');
});

/* -------------------------------- EXPAND ----------------------------- */

test('EXPAND', () => {
  assert.deepEqual(ev('=EXPAND(SEQUENCE(2,2),3,3,0)'), [
    [1, 2, 0],
    [3, 4, 0],
    [0, 0, 0],
  ]);
  assert.deepEqual(ev('=EXPAND(SEQUENCE(2,2),2,3,"x")'), [
    [1, 2, 'x'],
    [3, 4, 'x'],
  ]);
  const padded = ev('=EXPAND(SEQUENCE(2,2),4)');
  assert.equal(padded.length, 4);
  assert.deepEqual(padded[0], [1, 2]);
  assert.deepEqual(padded[1], [3, 4]);
  assert.equal(cellError(padded[2]?.[0]), '#N/A');
  assert.equal(cellError(padded[2]?.[1]), '#N/A');
  assert.equal(errCode(rc('=EXPAND(SEQUENCE(2,2),1)')), '#VALUE!');
  assert.equal(errCode(rc('=EXPAND(SEQUENCE(2,2),2,1)')), '#VALUE!');
});

/* --------------------- ARRAYTOTEXT / VALUETOTEXT --------------------- */

test('ARRAYTOTEXT', () => {
  assert.equal(rc('=ARRAYTOTEXT(SEQUENCE(2,2))'), '1, 2, 3, 4');
  assert.equal(rc('=ARRAYTOTEXT(SEQUENCE(2,2),1)'), '{1,2;3,4}');
  assert.equal(rc('=ARRAYTOTEXT(HSTACK("a","b"))'), 'a, b');
  assert.equal(rc('=ARRAYTOTEXT(HSTACK("a","b"),1)'), '{"a","b"}');
  assert.equal(rc('=ARRAYTOTEXT(TRUE)'), 'TRUE');
  assert.equal(errCode(rc('=ARRAYTOTEXT(SEQUENCE(2,2),2)')), '#VALUE!');
});

test('VALUETOTEXT', () => {
  assert.equal(rc('=VALUETOTEXT(123)'), '123');
  assert.equal(rc('=VALUETOTEXT("abc")'), 'abc');
  assert.equal(rc('=VALUETOTEXT("abc",1)'), '"abc"');
  assert.equal(rc('=VALUETOTEXT(TRUE)'), 'TRUE');
  assert.equal(rc('=VALUETOTEXT(1.5,1)'), '1.5');
  assert.equal(errCode(rc('=VALUETOTEXT(1,2)')), '#VALUE!');
});

/* ------------------------------ ISOMITTED ---------------------------- */

test('ISOMITTED', () => {
  assert.equal(rc('=ISOMITTED()'), true);
  assert.equal(rc('=ISOMITTED(1)'), false);
  assert.equal(rc('=ISOMITTED("")'), false);
  assert.equal(rc('=ISOMITTED(,)'), true);
  // 空セルへの参照は「指定された引数」なので FALSE
  assert.equal(rc('=ISOMITTED(A1)', new Sheet()), false);
});
