import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { MATH3_FUNCTIONS } from '../src/functions/math3.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、関数を足したマップをテスト側で作って渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(MATH3_FUNCTIONS),
]);

function evalWith(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

function errCode(v: ExcelValue): string | undefined {
  return v instanceof XlError ? v.code : undefined;
}

function assertApprox(actual: ExcelValue, expected: number, tolerance = 1e-9): void {
  assert.equal(typeof actual, 'number', `expected a number but got ${String(actual)}`);
  assert.ok(
    Math.abs((actual as number) - expected) < tolerance,
    `expected ${expected} but got ${String(actual)}`,
  );
}

// --- SERIESSUM ---------------------------------------------------------------

test('SERIESSUM: 係数を直接指定', () => {
  // 2^1*1 + 2^3*2 + 2^5*3 = 2 + 16 + 96 = 114
  assert.equal(evalWith('=SERIESSUM(2,1,2,1,2,3)'), 114);
});

test('SERIESSUM: 係数に範囲を使う', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('A3', 3);
  assert.equal(evalWith('=SERIESSUM(2,1,2,A1:A3)', sheet), 114);
});

test('SERIESSUM: x=1 は係数の単純和', () => {
  assert.equal(evalWith('=SERIESSUM(1,5,3,4,5,6)'), 15);
});

test('SERIESSUM: 非数値は #VALUE!', () => {
  assert.equal(errCode(evalWith('=SERIESSUM("x",1,2,1)')), '#VALUE!');
});

// --- MULTINOMIAL -------------------------------------------------------------

test('MULTINOMIAL: 多項係数', () => {
  // 9! / (2! 3! 4!) = 362880 / 288 = 1260
  assert.equal(evalWith('=MULTINOMIAL(2,3,4)'), 1260);
  assert.equal(evalWith('=MULTINOMIAL(1,1)'), 2);
  assert.equal(evalWith('=MULTINOMIAL(5)'), 1);
});

test('MULTINOMIAL: 負数は #NUM!', () => {
  assert.equal(errCode(evalWith('=MULTINOMIAL(2,-1)')), '#NUM!');
});

// --- COMBINA / PERMUTATIONA --------------------------------------------------

test('COMBINA: 重複組合せ C(n+k-1,k)', () => {
  assert.equal(evalWith('=COMBINA(4,3)'), 20);
  assert.equal(evalWith('=COMBINA(1,5)'), 1);
  assert.equal(evalWith('=COMBINA(0,0)'), 1);
  assert.equal(evalWith('=COMBINA(10,3)'), 220);
});

test('COMBINA: 負数は #NUM!', () => {
  assert.equal(errCode(evalWith('=COMBINA(-1,2)')), '#NUM!');
  assert.equal(errCode(evalWith('=COMBINA(2,-1)')), '#NUM!');
});

test('PERMUTATIONA: n^k', () => {
  assert.equal(evalWith('=PERMUTATIONA(3,2)'), 9);
  assert.equal(evalWith('=PERMUTATIONA(10,3)'), 1000);
  assert.equal(evalWith('=PERMUTATIONA(0,0)'), 1);
});

test('PERMUTATIONA: 負数は #NUM!', () => {
  assert.equal(errCode(evalWith('=PERMUTATIONA(-2,2)')), '#NUM!');
});

// --- CEILING / FLOOR ---------------------------------------------------------

test('CEILING: 正数・負数・小数の丸め', () => {
  assert.equal(evalWith('=CEILING(2.5,1)'), 3);
  assert.equal(evalWith('=CEILING(-2.5,-2)'), -4); // 同符号の負数は 0 から遠ざかる
  assert.equal(evalWith('=CEILING(-2.5,2)'), -2); // 逆符号は 0 に向かう
  assert.equal(evalWith('=CEILING(1.5,0.1)'), 1.5);
  assert.equal(evalWith('=CEILING(0.234,0.01)'), 0.24);
});

test('CEILING: 正数に負の significance は #NUM!、significance 0 は 0', () => {
  assert.equal(errCode(evalWith('=CEILING(2.5,-2)')), '#NUM!');
  assert.equal(evalWith('=CEILING(2.5,0)'), 0);
});

test('FLOOR: 正数・負数・小数の丸め', () => {
  assert.equal(evalWith('=FLOOR(3.7,2)'), 2);
  assert.equal(evalWith('=FLOOR(-2.5,-2)'), -2);
  assert.equal(evalWith('=FLOOR(-2.5,2)'), -4);
  assert.equal(evalWith('=FLOOR(1.58,0.1)'), 1.5);
  assert.equal(evalWith('=FLOOR(0.234,0.01)'), 0.23);
});

test('FLOOR: 正数に負の significance は #NUM!、significance 0 は #DIV/0!', () => {
  assert.equal(errCode(evalWith('=FLOOR(2.5,-2)')), '#NUM!');
  assert.equal(errCode(evalWith('=FLOOR(2.5,0)')), '#DIV/0!');
});

// --- CEILING.PRECISE / FLOOR.PRECISE / ISO.CEILING ---------------------------

test('CEILING.PRECISE: 常に +∞ 方向、significance の符号は無視', () => {
  assert.equal(evalWith('=CEILING.PRECISE(2.5)'), 3);
  assert.equal(evalWith('=CEILING.PRECISE(-2.5)'), -2);
  assert.equal(evalWith('=CEILING.PRECISE(-2.5,2)'), -2);
  assert.equal(evalWith('=CEILING.PRECISE(2.5,-2)'), 4);
  assert.equal(evalWith('=CEILING.PRECISE(2.5,0)'), 0);
});

test('FLOOR.PRECISE: 常に -∞ 方向、significance の符号は無視', () => {
  assert.equal(evalWith('=FLOOR.PRECISE(2.5)'), 2);
  assert.equal(evalWith('=FLOOR.PRECISE(-2.5,2)'), -4);
  assert.equal(evalWith('=FLOOR.PRECISE(-2.5,-2)'), -4);
  assert.equal(evalWith('=FLOOR.PRECISE(2.5,-2)'), 2);
  assert.equal(evalWith('=FLOOR.PRECISE(2.5,0)'), 0);
});

test('ISO.CEILING: CEILING.PRECISE と同じ', () => {
  assert.equal(evalWith('=ISO.CEILING(2.5)'), 3);
  assert.equal(evalWith('=ISO.CEILING(-2.5)'), -2);
  assert.equal(evalWith('=ISO.CEILING(-2.5,2)'), -2);
});

// --- GAUSS / PHI -------------------------------------------------------------

test('GAUSS: 標準正規累積 - 0.5', () => {
  assert.equal(evalWith('=GAUSS(0)'), 0);
  assertApprox(evalWith('=GAUSS(1)'), 0.3413447460685429, 1e-6);
  assertApprox(evalWith('=GAUSS(-1)'), -0.3413447460685429, 1e-6);
  assertApprox(evalWith('=GAUSS(1.96)'), 0.4750021048517795, 1e-6);
});

test('PHI: 標準正規密度', () => {
  assertApprox(evalWith('=PHI(0)'), 1 / Math.sqrt(2 * Math.PI), 1e-12);
  assertApprox(evalWith('=PHI(1)'), 0.24197072451914337, 1e-12);
  assertApprox(evalWith('=PHI(-1)'), 0.24197072451914337, 1e-12);
});

// --- RAND / RANDBETWEEN -------------------------------------------------------

test('RAND: 0 以上 1 未満', () => {
  for (let i = 0; i < 200; i++) {
    const v = evalWith('=RAND()');
    assert.equal(typeof v, 'number');
    assert.ok((v as number) >= 0 && (v as number) < 1, `out of range: ${String(v)}`);
  }
});

test('RANDBETWEEN: 範囲内の整数', () => {
  for (let i = 0; i < 200; i++) {
    const v = evalWith('=RANDBETWEEN(1,6)');
    assert.equal(typeof v, 'number');
    assert.ok(Number.isInteger(v), `not an integer: ${String(v)}`);
    assert.ok((v as number) >= 1 && (v as number) <= 6, `out of range: ${String(v)}`);
  }
  assert.equal(evalWith('=RANDBETWEEN(5,5)'), 5);
});

test('RANDBETWEEN: bottom > top は #NUM!', () => {
  assert.equal(errCode(evalWith('=RANDBETWEEN(5,1)')), '#NUM!');
});
