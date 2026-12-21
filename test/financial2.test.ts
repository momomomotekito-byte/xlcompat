import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { FINANCIAL2_FUNCTIONS } from '../src/functions/financial2.ts';
import { dateToSerial } from '../src/functions/date.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、financial2 の関数表をテスト側で合成して渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(FINANCIAL2_FUNCTIONS),
]);

function evalWith(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

const D = (y: number, m: number, d: number): number => dateToSerial(y, m, d);

function errCode(v: ExcelValue): string | undefined {
  return v instanceof XlError ? v.code : undefined;
}

function assertApprox(actual: ExcelValue, expected: number, tol = 1e-6): void {
  assert.equal(typeof actual, 'number', `expected a number but got ${String(actual)}`);
  assert.ok(
    Math.abs((actual as number) - expected) < tol,
    `expected ${expected} but got ${String(actual)}`,
  );
}

// ---------------------------------------------------------------------------
// 関数表
// ---------------------------------------------------------------------------

test('FINANCIAL2_FUNCTIONS: 実装した関数がすべて登録されている', () => {
  const names = [
    'CUMIPMT', 'CUMPRINC', 'ISPMT', 'FVSCHEDULE', 'PDURATION', 'RRI',
    'DOLLARDE', 'DOLLARFR', 'TBILLPRICE', 'TBILLYIELD', 'TBILLEQ',
    'COUPPCD', 'COUPNCD', 'COUPNUM', 'COUPDAYBS', 'COUPDAYS', 'COUPDAYSNC',
    'PRICE', 'YIELD', 'DURATION', 'MDURATION', 'ACCRINT', 'DISC', 'INTRATE', 'RECEIVED',
  ];
  for (const n of names) assert.equal(typeof FINANCIAL2_FUNCTIONS[n], 'function', n);
});

// ---------------------------------------------------------------------------
// 年金系
// ---------------------------------------------------------------------------

test('FVSCHEDULE: 各期の利率を複利で掛ける', () => {
  const sheet = new Sheet();
  sheet.set('Z1', 0.09);
  sheet.set('Z2', 0.11);
  sheet.set('Z3', 0.1);
  // 1.09 * 1.11 * 1.10
  assertApprox(evalWith('=FVSCHEDULE(1, Z1:Z3)', sheet), 1.33089);
});

test('FVSCHEDULE: 空の schedule は元本そのまま', () => {
  assert.equal(evalWith('=FVSCHEDULE(1000, A1:A3)'), 1000);
});

test('FVSCHEDULE: schedule 内の数値でない値は #VALUE!', () => {
  const sheet = new Sheet();
  sheet.set('A1', 0.1);
  sheet.set('A2', 'x');
  assert.equal(errCode(evalWith('=FVSCHEDULE(1, A1:A2)', sheet)), '#VALUE!');
});

test('PDURATION: 目標額までの期間', () => {
  // ln(2200/2000) / ln(1.025)
  assertApprox(evalWith('=PDURATION(0.025, 2000, 2200)'), 3.859866162622655);
});

test('PDURATION: rate<=0 は #NUM!', () => {
  assert.equal(errCode(evalWith('=PDURATION(0, 2000, 2200)')), '#NUM!');
});

test('PDURATION: pv<=0 は #NUM!', () => {
  assert.equal(errCode(evalWith('=PDURATION(0.025, 0, 2200)')), '#NUM!');
});

test('RRI: 複利成長率', () => {
  // (11000/10000)^(1/96) - 1
  assertApprox(evalWith('=RRI(96, 10000, 11000)'), 0.0009933073762913303);
});

test('RRI: nper<=0 は #NUM!', () => {
  assert.equal(errCode(evalWith('=RRI(0, 10000, 11000)')), '#NUM!');
});

test('RRI: pv<=0 は #NUM!', () => {
  assert.equal(errCode(evalWith('=RRI(10, 0, 11000)')), '#NUM!');
});

test('ISPMT: 元本均等返済の利息', () => {
  assertApprox(evalWith('=ISPMT(0.1/12, 1, 36, 8000000)'), -64814.81481481482);
});

test('ISPMT: nper=0 は #DIV/0!', () => {
  assert.equal(errCode(evalWith('=ISPMT(0.1, 1, 0, 1000)')), '#DIV/0!');
});

test('CUMIPMT: 13〜24 期の利息合計', () => {
  assertApprox(evalWith('=CUMIPMT(0.09/12, 30*12, 125000, 13, 24, 0)'), -11135.232130750845);
});

test('CUMPRINC: 13〜24 期の元本合計', () => {
  assertApprox(evalWith('=CUMPRINC(0.09/12, 30*12, 125000, 13, 24, 0)'), -934.1071234208764);
});

test('CUMIPMT: 期間指定が不正なら #NUM!', () => {
  assert.equal(errCode(evalWith('=CUMIPMT(0.09/12, 360, 125000, 0, 24, 0)')), '#NUM!');
  assert.equal(errCode(evalWith('=CUMIPMT(0.09/12, 360, 125000, 13, 12, 0)')), '#NUM!');
  assert.equal(errCode(evalWith('=CUMIPMT(0.09/12, 360, 125000, 13, 361, 0)')), '#NUM!');
});

test('CUMIPMT: type が 0/1 以外なら #NUM!', () => {
  assert.equal(errCode(evalWith('=CUMIPMT(0.09/12, 360, 125000, 13, 24, 2)')), '#NUM!');
});

test('CUMIPMT: rate<=0 は #NUM!', () => {
  assert.equal(errCode(evalWith('=CUMIPMT(0, 360, 125000, 13, 24, 0)')), '#NUM!');
});

test('CUMIPMT + CUMPRINC = 各期返済額の合計', () => {
  const interest = evalWith('=CUMIPMT(0.09/12, 30*12, 125000, 13, 24, 0)') as number;
  const principal = evalWith('=CUMPRINC(0.09/12, 30*12, 125000, 13, 24, 0)') as number;
  const pmt = evalWith('=PMT(0.09/12, 30*12, 125000)') as number;
  assertApprox(interest + principal, pmt * 12, 1e-9);
});

// ---------------------------------------------------------------------------
// 端数処理
// ---------------------------------------------------------------------------

test('DOLLARDE: 分数表記のドルを小数に', () => {
  assertApprox(evalWith('=DOLLARDE(1.02, 16)'), 1.125);
});

test('DOLLARFR: 小数のドルを分数表記に', () => {
  assertApprox(evalWith('=DOLLARFR(1.125, 16)'), 1.02);
});

test('DOLLARDE/DOLLARFR: 往復で元に戻る', () => {
  // 16 進 (分母 16) の 1.06 → 1.375 → 1.06
  assertApprox(evalWith('=DOLLARFR(DOLLARDE(1.06, 16), 16)'), 1.06);
});

test('DOLLARDE: fraction=0 は #DIV/0!', () => {
  assert.equal(errCode(evalWith('=DOLLARDE(1.02, 0)')), '#DIV/0!');
});

test('DOLLARDE: fraction<0 は #NUM!', () => {
  assert.equal(errCode(evalWith('=DOLLARDE(1.02, -16)')), '#NUM!');
});

// ---------------------------------------------------------------------------
// 短期証券
// ---------------------------------------------------------------------------

test('TBILLPRICE: 割引短期国債の価格', () => {
  // DSM=62 日, 100*(1-0.09*62/360)
  assertApprox(evalWith(`=TBILLPRICE(${D(2008, 3, 31)}, ${D(2008, 6, 1)}, 0.09)`), 98.45);
});

test('TBILLYIELD: 価格から利回り', () => {
  assertApprox(
    evalWith(`=TBILLYIELD(${D(2008, 3, 31)}, ${D(2008, 6, 1)}, 98.45)`),
    0.09141696292534264,
  );
});

test('TBILLEQ: 割引率から債券等価利回り', () => {
  assertApprox(
    evalWith(`=TBILLEQ(${D(2008, 3, 31)}, ${D(2008, 6, 1)}, 0.0914)`),
    0.09415149356594302,
  );
});

test('TBILL: 満期が 1 年を超えると #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=TBILLPRICE(${D(2008, 1, 1)}, ${D(2009, 6, 1)}, 0.09)`)),
    '#NUM!',
  );
});

test('TBILL: settlement>=maturity は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=TBILLYIELD(${D(2008, 6, 1)}, ${D(2008, 6, 1)}, 98.45)`)),
    '#NUM!',
  );
});

test('TBILLYIELD: price<=0 は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=TBILLYIELD(${D(2008, 3, 31)}, ${D(2008, 6, 1)}, 0)`)),
    '#NUM!',
  );
});

// ---------------------------------------------------------------------------
// クーポン日・日数
// ---------------------------------------------------------------------------

const SETTLE = D(2011, 1, 25);
const MATURE = D(2011, 11, 15);

test('COUPPCD: 直前のクーポン日', () => {
  assert.equal(evalWith(`=COUPPCD(${SETTLE}, ${MATURE}, 2, 1)`), D(2010, 11, 15));
});

test('COUPNCD: 次のクーポン日', () => {
  assert.equal(evalWith(`=COUPNCD(${SETTLE}, ${MATURE}, 2, 1)`), D(2011, 5, 15));
});

test('COUPNUM: 残クーポン回数', () => {
  assert.equal(evalWith(`=COUPNUM(${SETTLE}, ${MATURE}, 2, 1)`), 2);
});

test('COUPDAYBS: 前クーポン日から決済日まで', () => {
  assert.equal(evalWith(`=COUPDAYBS(${SETTLE}, ${MATURE}, 2, 1)`), 71);
});

test('COUPDAYS: クーポン期間の日数 (actual/actual)', () => {
  assert.equal(evalWith(`=COUPDAYS(${SETTLE}, ${MATURE}, 2, 1)`), 181);
});

test('COUPDAYSNC: 決済日から次クーポン日まで', () => {
  assert.equal(evalWith(`=COUPDAYSNC(${SETTLE}, ${MATURE}, 2, 1)`), 110);
});

test('COUPDAYS: basis 0 は 360/frequency', () => {
  assert.equal(evalWith(`=COUPDAYS(${SETTLE}, ${MATURE}, 2, 0)`), 180);
});

test('COUPDAYS: basis 3 は 365/frequency', () => {
  assertApprox(evalWith(`=COUPDAYS(${SETTLE}, ${MATURE}, 2, 3)`), 182.5);
});

test('COUPDAYBS: basis 0 は 30/360', () => {
  assert.equal(evalWith(`=COUPDAYBS(${SETTLE}, ${MATURE}, 2, 0)`), 70);
});

test('COUP*: frequency が不正なら #NUM!', () => {
  assert.equal(errCode(evalWith(`=COUPNUM(${SETTLE}, ${MATURE}, 3, 1)`)), '#NUM!');
});

test('COUP*: basis が不正なら #NUM!', () => {
  assert.equal(errCode(evalWith(`=COUPNUM(${SETTLE}, ${MATURE}, 2, 5)`)), '#NUM!');
});

test('COUP*: settlement>=maturity は #NUM!', () => {
  assert.equal(errCode(evalWith(`=COUPNUM(${MATURE}, ${MATURE}, 2, 1)`)), '#NUM!');
});

// ---------------------------------------------------------------------------
// 債券価格・利回り・デュレーション
// ---------------------------------------------------------------------------

test('PRICE: 半年払い債券の価格', () => {
  // Microsoft の例: 94.63436162
  assertApprox(
    evalWith(`=PRICE(${D(2008, 2, 15)}, ${D(2017, 11, 15)}, 0.0575, 0.065, 100, 2, 0)`),
    94.63436162,
    1e-6,
  );
});

test('PRICE: redemption<=0 は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=PRICE(${D(2008, 2, 15)}, ${D(2017, 11, 15)}, 0.0575, 0.065, 0, 2, 0)`)),
    '#NUM!',
  );
});

test('YIELD: 価格から利回り', () => {
  // Microsoft の例: 6.5%
  assertApprox(
    evalWith(`=YIELD(${D(2008, 2, 15)}, ${D(2016, 11, 15)}, 0.0575, 95.04287, 100, 2, 0)`),
    0.065,
    1e-6,
  );
});

test('YIELD: PRICE と往復して元の価格に戻る', () => {
  const y = evalWith(
    `=YIELD(${D(2008, 2, 15)}, ${D(2017, 11, 15)}, 0.0575, 94.63436162, 100, 2, 0)`,
  ) as number;
  const p = evalWith(
    `=PRICE(${D(2008, 2, 15)}, ${D(2017, 11, 15)}, 0.0575, ${y}, 100, 2, 0)`,
  );
  assertApprox(p, 94.63436162, 1e-6);
});

test('YIELD: pr<=0 は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=YIELD(${D(2008, 2, 15)}, ${D(2016, 11, 15)}, 0.0575, 0, 100, 2, 0)`)),
    '#NUM!',
  );
});

test('DURATION: マコーレー・デュレーション', () => {
  // Microsoft の例: 10.9191
  assertApprox(
    evalWith(`=DURATION(${D(2018, 7, 1)}, ${D(2048, 1, 1)}, 0.08, 0.09, 2, 1)`),
    10.9191,
    1e-4,
  );
});

test('MDURATION: 修正デュレーション = DURATION/(1+yld/freq)', () => {
  const d = evalWith(`=DURATION(${D(2018, 7, 1)}, ${D(2048, 1, 1)}, 0.08, 0.09, 2, 1)`) as number;
  const md = evalWith(`=MDURATION(${D(2018, 7, 1)}, ${D(2048, 1, 1)}, 0.08, 0.09, 2, 1)`) as number;
  assertApprox(md, d / (1 + 0.09 / 2), 1e-9);
});

test('DURATION: coupon<0 は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=DURATION(${D(2018, 7, 1)}, ${D(2048, 1, 1)}, -0.08, 0.09, 2, 1)`)),
    '#NUM!',
  );
});

// ---------------------------------------------------------------------------
// その他
// ---------------------------------------------------------------------------

test('DISC: 割引率', () => {
  // Microsoft の例: 0.052420213
  assertApprox(
    evalWith(`=DISC(${D(2007, 1, 25)}, ${D(2007, 6, 15)}, 97.975, 100, 1)`),
    0.052420213,
    1e-6,
  );
});

test('DISC: pr<=0 は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=DISC(${D(2007, 1, 25)}, ${D(2007, 6, 15)}, 0, 100, 1)`)),
    '#NUM!',
  );
});

test('INTRATE: 投資の利率 (actual/360)', () => {
  // Microsoft の例: 0.05768
  assertApprox(
    evalWith(`=INTRATE(${D(2008, 2, 15)}, ${D(2008, 5, 15)}, 1000000, 1014420, 2)`),
    0.05768,
  );
});

test('RECEIVED: 割引証券の受取額', () => {
  // 1,000,000 / (1 - 0.0575*90/360)
  assertApprox(
    evalWith(`=RECEIVED(${D(2008, 2, 15)}, ${D(2008, 5, 15)}, 1000000, 0.0575, 2)`),
    1014584.6544071021,
  );
});

test('RECEIVED: investment<=0 は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=RECEIVED(${D(2008, 2, 15)}, ${D(2008, 5, 15)}, 0, 0.0575, 2)`)),
    '#NUM!',
  );
});

test('ACCRINT: 経過利息', () => {
  // Microsoft の例: 16.6666667
  assertApprox(
    evalWith(`=ACCRINT(${D(2008, 3, 1)}, ${D(2008, 8, 31)}, ${D(2008, 5, 1)}, 0.1, 1000, 2, 0)`),
    16.666666666666664,
  );
});

test('ACCRINT: issue>=settlement は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=ACCRINT(${D(2008, 5, 1)}, ${D(2008, 8, 31)}, ${D(2008, 5, 1)}, 0.1, 1000, 2, 0)`)),
    '#NUM!',
  );
});

test('ACCRINT: rate<=0 は #NUM!', () => {
  assert.equal(
    errCode(evalWith(`=ACCRINT(${D(2008, 3, 1)}, ${D(2008, 8, 31)}, ${D(2008, 5, 1)}, 0, 1000, 2, 0)`)),
    '#NUM!',
  );
});
