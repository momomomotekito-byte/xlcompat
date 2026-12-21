import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { TRIG_FUNCTIONS } from '../src/functions/trig.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、関数を足したマップをテスト側で作って渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(TRIG_FUNCTIONS),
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

// --- 逆双曲線 --------------------------------------------------------------

test('ASINH: 全域で定義、0 は 0', () => {
  assert.equal(evalWith('=ASINH(0)'), 0);
  assertApprox(evalWith('=ASINH(1)'), Math.asinh(1));
  assertApprox(evalWith('=ASINH(-2)'), Math.asinh(-2));
});

test('ACOSH: x<1 は #NUM!、x=1 は 0', () => {
  assert.equal(evalWith('=ACOSH(1)'), 0);
  assertApprox(evalWith('=ACOSH(2)'), Math.acosh(2));
  assert.equal(errCode(evalWith('=ACOSH(0)')), '#NUM!');
  assert.equal(errCode(evalWith('=ACOSH(0.5)')), '#NUM!');
});

test('ATANH: |x|>=1 は #NUM!', () => {
  assert.equal(evalWith('=ATANH(0)'), 0);
  assertApprox(evalWith('=ATANH(0.5)'), Math.atanh(0.5));
  assert.equal(errCode(evalWith('=ATANH(1)')), '#NUM!');
  assert.equal(errCode(evalWith('=ATANH(-1)')), '#NUM!');
  assert.equal(errCode(evalWith('=ATANH(2)')), '#NUM!');
});

// --- 三角 ----------------------------------------------------------------

test('SEC: 1/cos', () => {
  assert.equal(evalWith('=SEC(0)'), 1);
  assertApprox(evalWith('=SEC(PI()/3)'), 2);
  assertApprox(evalWith('=SEC(-PI()/3)'), 2);
});

test('CSC: 1/sin、x=0 は #DIV/0!', () => {
  assertApprox(evalWith('=CSC(PI()/2)'), 1);
  assert.equal(evalWith('=CSC(-PI()/2)'), -1);
  assert.equal(errCode(evalWith('=CSC(0)')), '#DIV/0!');
});

test('COT: 1/tan、x=0 は #DIV/0!', () => {
  assertApprox(evalWith('=COT(PI()/4)'), 1);
  assertApprox(evalWith('=COT(PI()/2)'), 0, 1e-9);
  assert.equal(errCode(evalWith('=COT(0)')), '#DIV/0!');
});

// --- 双曲線 --------------------------------------------------------------

test('SECH: 1/cosh、0 は 1', () => {
  assert.equal(evalWith('=SECH(0)'), 1);
  assertApprox(evalWith('=SECH(1)'), 1 / Math.cosh(1));
});

test('CSCH: 1/sinh、x=0 は #DIV/0!', () => {
  assertApprox(evalWith('=CSCH(1)'), 1 / Math.sinh(1));
  assert.equal(errCode(evalWith('=CSCH(0)')), '#DIV/0!');
});

test('COTH: 1/tanh、x=0 は #DIV/0!', () => {
  assertApprox(evalWith('=COTH(1)'), 1 / Math.tanh(1));
  assert.equal(errCode(evalWith('=COTH(0)')), '#DIV/0!');
});

// --- 引数の扱い ----------------------------------------------------------

test('範囲は左上セルだけを使う', () => {
  const sheet = new Sheet();
  sheet.set('A1', 2);
  sheet.set('A2', 0);
  assertApprox(evalWith('=ACOSH(A1:A2)', sheet), Math.acosh(2));
  sheet.set('A1', 0);
  assert.equal(errCode(evalWith('=ACOSH(A1:A2)', sheet)), '#NUM!');
});

test('数値化できないテキストは #VALUE!、空セルは 0', () => {
  assert.equal(errCode(evalWith('=ASINH("abc")')), '#VALUE!');
  const sheet = new Sheet();
  sheet.set('A1', 'abc');
  assert.equal(errCode(evalWith('=ASINH(A1)', sheet)), '#VALUE!');
  assert.equal(evalWith('=SECH(B1)', sheet), 1); // 空セルは 0 -> SECH(0) = 1
});

test('エラー値は伝播する', () => {
  const sheet = new Sheet();
  sheet.set('A1', new XlError('#DIV/0!'));
  assert.equal(errCode(evalWith('=ASINH(A1)', sheet)), '#DIV/0!');
  assert.equal(errCode(evalWith('=COTH(A1)', sheet)), '#DIV/0!');
  assert.equal(errCode(evalWith('=ACOSH(A1)', sheet)), '#DIV/0!');
});
