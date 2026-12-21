import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { STATS5_FUNCTIONS } from '../src/functions/stats5.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、stats5 の関数を足したマップをテスト側で合成して渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(STATS5_FUNCTIONS),
]);

function rc(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

function close(actual: ExcelValue, expected: number, tol = 1e-9): void {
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

/* ------------------------------ F 分布 ---------------------------------- */

test('F.DIST.RT: 既知の右裾確率', () => {
  // F(0.95; 5, 10) = 3.325834... なので右裾は 0.05
  close(rc('=F.DIST.RT(3.325834,5,10)'), 0.05, 1e-6);
  close(rc('=F.DIST.RT(0,5,10)'), 1, 1e-12);
});

test('F.DIST.RT: 定義域チェック', () => {
  assert.equal(errCode(rc('=F.DIST.RT(-1,5,10)')), '#NUM!');
  assert.equal(errCode(rc('=F.DIST.RT(1,0,10)')), '#NUM!');
  assert.equal(errCode(rc('=F.DIST.RT(1,5,0)')), '#NUM!');
  assert.equal(errCode(rc('=F.DIST.RT("x",5,10)')), '#VALUE!');
});

test('F.INV.RT: 既知の逆関数', () => {
  close(rc('=F.INV.RT(0.05,5,10)'), 3.3258345304, 1e-6);
  close(rc('=F.INV.RT(1,5,10)'), 0, 1e-12);
});

test('F.INV.RT: F.DIST.RT と往復する', () => {
  for (const p of [0.001, 0.05, 0.5, 0.9, 0.999]) {
    const x = rc(`=F.INV.RT(${p},6,4)`);
    close(rc(`=F.DIST.RT(${String(x)},6,4)`), p, 1e-8);
  }
});

test('F.INV.RT: 定義域チェック', () => {
  assert.equal(errCode(rc('=F.INV.RT(0,5,10)')), '#NUM!');
  assert.equal(errCode(rc('=F.INV.RT(1.1,5,10)')), '#NUM!');
  assert.equal(errCode(rc('=F.INV.RT(0.5,0,10)')), '#NUM!');
  assert.equal(errCode(rc('=F.INV.RT(0.5,5,0)')), '#NUM!');
  assert.equal(errCode(rc('=F.INV.RT("x",5,10)')), '#VALUE!');
});

/* ------------------------------ t 分布 ---------------------------------- */

test('T.DIST.RT: 既知の右裾確率', () => {
  close(rc('=T.DIST.RT(2,10)'), 0.0366940174, 1e-8);
  close(rc('=T.DIST.RT(0,10)'), 0.5, 1e-12);
  // 負の x でも右裾 (1 - CDF) を返す
  close(rc('=T.DIST.RT(-2,10)'), 1 - 0.0366940174, 1e-8);
});

test('T.DIST.RT: 定義域チェック', () => {
  assert.equal(errCode(rc('=T.DIST.RT(1,0)')), '#NUM!');
  assert.equal(errCode(rc('=T.DIST.RT("x",10)')), '#VALUE!');
});

/* ------------------------------ カイ二乗 -------------------------------- */

test('CHISQ.INV.RT: 既知の逆関数', () => {
  // CHISQ.INV.RT(0.05, 10) = 18.307038...
  close(rc('=CHISQ.INV.RT(0.05,10)'), 18.3070380533, 1e-8);
  close(rc('=CHISQ.INV.RT(1,10)'), 0, 1e-12);
});

test('CHISQ.INV.RT: CHISQ.DIST.RT と往復する', () => {
  for (const p of [0.01, 0.1, 0.5, 0.95, 0.99]) {
    const x = rc(`=CHISQ.INV.RT(${p},7)`);
    close(rc(`=CHISQ.DIST.RT(${String(x)},7)`), p, 1e-8);
  }
});

test('CHISQ.INV.RT: 定義域チェック', () => {
  assert.equal(errCode(rc('=CHISQ.INV.RT(0,10)')), '#NUM!');
  assert.equal(errCode(rc('=CHISQ.INV.RT(1.1,10)')), '#NUM!');
  assert.equal(errCode(rc('=CHISQ.INV.RT(0.5,0)')), '#NUM!');
  assert.equal(errCode(rc('=CHISQ.INV.RT("x",10)')), '#VALUE!');
});

/* ------------------------------ 対数ガンマ ------------------------------ */

test('GAMMALN.PRECISE: 既知の値', () => {
  close(rc('=GAMMALN.PRECISE(4)'), Math.log(6), 1e-12);
  close(rc('=GAMMALN.PRECISE(1)'), 0, 1e-12);
  close(rc('=GAMMALN.PRECISE(0.5)'), 0.5723649429, 1e-10);
});

test('GAMMALN.PRECISE: 既存 GAMMALN と一致する', () => {
  for (const x of [0.25, 2.5, 12]) {
    close(rc(`=GAMMALN.PRECISE(${x})`), rc(`=GAMMALN(${x})`) as number, 1e-12);
  }
});

test('GAMMALN.PRECISE: 定義域チェック', () => {
  assert.equal(errCode(rc('=GAMMALN.PRECISE(0)')), '#NUM!');
  assert.equal(errCode(rc('=GAMMALN.PRECISE(-1)')), '#NUM!');
  assert.equal(errCode(rc('=GAMMALN.PRECISE("x")')), '#VALUE!');
});

/* ------------------------------ 範囲引数 -------------------------------- */

test('範囲セルを引数に取れる', () => {
  const sheet = new Sheet();
  sheet.set('A1', 3.325834);
  sheet.set('B1', 5);
  sheet.set('C1', 10);
  close(rc('=F.DIST.RT(A1,B1,C1)', sheet), 0.05, 1e-6);
});

/* ------------------------------ 登録内容 -------------------------------- */

test('STATS5_FUNCTIONS の登録名', () => {
  assert.deepEqual(Object.keys(STATS5_FUNCTIONS).sort(), [
    'CHISQ.INV.RT',
    'F.DIST.RT',
    'F.INV.RT',
    'GAMMALN.PRECISE',
    'T.DIST.RT',
  ]);
});
