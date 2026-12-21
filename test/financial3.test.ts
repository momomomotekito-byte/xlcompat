import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { FINANCIAL3_FUNCTIONS } from '../src/functions/financial3.ts';
import { dateToSerial } from '../src/functions/date.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、financial3 の関数表をテスト側で合成して渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(FINANCIAL3_FUNCTIONS),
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

test('FINANCIAL3_FUNCTIONS: 実装した関数がすべて登録されている', () => {
  const names = [
    'MIRR', 'SYD', 'VDB', 'AMORDEGRC', 'AMORLINC',
    'YIELDDISC', 'YIELDMAT', 'ACCRINTM',
    'ODDFPRICE', 'ODDFYIELD', 'ODDLPRICE', 'ODDLYIELD',
  ];
  for (const n of names) assert.equal(typeof FINANCIAL3_FUNCTIONS[n], 'function', n);
});

// ---------------------------------------------------------------------------
// MIRR
// ---------------------------------------------------------------------------

test('MIRR: 負は finance_rate、正は reinvest_rate で割り引く', () => {
  const sheet = new Sheet();
  const values = [-120000, 39000, 30000, 21000, 37000, 46000];
  values.forEach((v, i) => sheet.set(`A${i + 1}`, v));
  assertApprox(evalWith('=MIRR(A1:A6, 0.1, 0.12)', sheet), 0.1260941303659051, 1e-9);
});

test('MIRR: 範囲内のテキスト・空セルは無視する', () => {
  const sheet = new Sheet();
  sheet.set('A1', -1000);
  sheet.set('A2', 500);
  sheet.set('A3', 'x');
  sheet.set('A5', 800);
  assertApprox(evalWith('=MIRR(A1:A5, 0.1, 0.12)', sheet), 0.1661903789690602, 1e-9);
});

test('MIRR: 正・負の両方が無ければ #DIV/0!', () => {
  assert.equal(errCode(evalWith('=MIRR(A1:A3, 0.1, 0.12)', (() => {
    const s = new Sheet();
    s.set('A1', 1);
    s.set('A2', 2);
    s.set('A3', 3);
    return s;
  })())), '#DIV/0!');
  assert.equal(errCode(evalWith('=MIRR(A1:A2, 0.1, 0.12)', (() => {
    const s = new Sheet();
    s.set('A1', -1);
    s.set('A2', -2);
    return s;
  })())), '#DIV/0!');
});

test('MIRR: 率が -100% 以下なら #NUM!', () => {
  const sheet = new Sheet();
  sheet.set('A1', -100);
  sheet.set('A2', 200);
  assert.equal(errCode(evalWith('=MIRR(A1:A2, -1, 0.1)', sheet)), '#NUM!');
  assert.equal(errCode(evalWith('=MIRR(A1:A2, 0.1, -1)', sheet)), '#NUM!');
});

test('MIRR: 範囲内のエラー値をそのまま返す', () => {
  const sheet = new Sheet();
  sheet.set('A1', new XlError('#DIV/0!'));
  sheet.set('A2', 100);
  assert.equal(errCode(evalWith('=MIRR(A1:A2, 0.1, 0.12)', sheet)), '#DIV/0!');
});

// ---------------------------------------------------------------------------
// SYD
// ---------------------------------------------------------------------------

test('SYD: 最初と最後の期', () => {
  assertApprox(evalWith('=SYD(30000, 7500, 10, 1)'), 4090.909090909091);
  assertApprox(evalWith('=SYD(30000, 7500, 10, 10)'), 409.09090909090907);
});

test('SYD: 途中の期', () => {
  assertApprox(evalWith('=SYD(30000, 7500, 10, 5)'), 2454.5454545454545);
});

test('SYD: 不正な life / per は #NUM!', () => {
  assert.equal(errCode(evalWith('=SYD(30000, 7500, 0, 1)')), '#NUM!');
  assert.equal(errCode(evalWith('=SYD(30000, 7500, 10, 0)')), '#NUM!');
  assert.equal(errCode(evalWith('=SYD(30000, 7500, 10, 11)')), '#NUM!');
});

test('SYD: 数値でない引数は #VALUE!', () => {
  assert.equal(errCode(evalWith('=SYD(30000, "abc", 10, 1)')), '#VALUE!');
});

// ---------------------------------------------------------------------------
// VDB
// ---------------------------------------------------------------------------

test('VDB: 最初の期は DDB と同じ', () => {
  assertApprox(evalWith('=VDB(2400, 300, 10, 0, 1)'), 480);
});

test('VDB: 定額法への切り替え (全体)', () => {
  // 切り替えあり: 残存価額まで償却しきる
  assertApprox(evalWith('=VDB(2400, 300, 10, 0, 9.999)'), 2099.9778774528);
  assertApprox(evalWith('=VDB(2400, 300, 10, 0, 10)'), 2100);
  // 切り替えなしでも残存価額で頭打ち
  assertApprox(evalWith('=VDB(2400, 300, 10, 0, 10, 2, TRUE)'), 2100);
});

test('VDB: factor を変える', () => {
  assertApprox(evalWith('=VDB(2400, 300, 10, 0, 1, 1.5)'), 360);
  assertApprox(evalWith('=VDB(2400, 300, 10, 0, 5)'), 1613.568);
});

test('VDB: 端数の期は按分する', () => {
  assertApprox(evalWith('=VDB(2400, 300, 10, 0, 0.5)'), 240);
});

test('VDB: 途中の期の合計', () => {
  assertApprox(evalWith('=VDB(2400, 300, 10, 2, 3)'), 307.2);
  assertApprox(evalWith('=VDB(2400, 300, 10, 6, 9.999)'), 329.1234774528);
});

test('VDB: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith('=VDB(2400, 300, 0, 0, 1)')), '#NUM!');
  assert.equal(errCode(evalWith('=VDB(2400, 300, 10, 2, 1)')), '#NUM!');
  assert.equal(errCode(evalWith('=VDB(2400, 300, 10, 0, 11)')), '#NUM!');
  assert.equal(errCode(evalWith('=VDB(2400, 300, 10, 0, 1, 0)')), '#NUM!');
});

// ---------------------------------------------------------------------------
// AMORLINC / AMORDEGRC
// ---------------------------------------------------------------------------

test('AMORLINC: 初回按分・通常期・最終期', () => {
  // 購入 2008-08-19, 初回期末 2008-12-31, cost 2400, salvage 300, rate 15%, basis 1
  assertApprox(evalWith(`=AMORLINC(2400, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, 0, 0.15, 1)`), 131.80327868852459);
  assertApprox(evalWith(`=AMORLINC(2400, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, 1, 0.15, 1)`), 360);
  assertApprox(evalWith(`=AMORLINC(2400, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, 6, 0.15, 1)`), 168.19672131147536);
  assert.equal(evalWith(`=AMORLINC(2400, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, 7, 0.15, 1)`), 0);
});

test('AMORLINC: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith(`=AMORLINC(0, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, 1, 0.15)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=AMORLINC(2400, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, 1, 0)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=AMORLINC(2400, ${D(2008, 12, 31)}, ${D(2008, 8, 19)}, 300, 1, 0.15)`)), '#NUM!');
});

test('AMORDEGRC: 逓減償却', () => {
  const f = (p: number): string => `=AMORDEGRC(2400, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, ${p}, 0.15, 1)`;
  assert.equal(evalWith(f(0)), 330);
  assert.equal(evalWith(f(1)), 776);
  assert.equal(evalWith(f(2)), 485);
  assert.equal(evalWith(f(3)), 303);
  assert.equal(evalWith(f(7)), 0);
});

test('AMORDEGRC: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith(`=AMORDEGRC(300, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, 1, 0.15)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=AMORDEGRC(2400, ${D(2008, 8, 19)}, ${D(2008, 12, 31)}, 300, 1, 0)`)), '#NUM!');
});

// ---------------------------------------------------------------------------
// YIELDDISC / YIELDMAT / ACCRINTM
// ---------------------------------------------------------------------------

test('YIELDDISC: 割引証券の利回り (basis 2)', () => {
  assertApprox(
    evalWith(`=YIELDDISC(${D(2008, 2, 15)}, ${D(2008, 3, 15)}, 99.795, 100, 2)`),
    0.025500551993656594,
    1e-9,
  );
});

test('YIELDDISC: basis 0', () => {
  assertApprox(
    evalWith(`=YIELDDISC(${D(2008, 2, 15)}, ${D(2008, 3, 15)}, 99.795, 100, 0)`),
    0.02465053359386804,
    1e-9,
  );
});

test('YIELDDISC: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith(`=YIELDDISC(${D(2008, 3, 15)}, ${D(2008, 2, 15)}, 99.795, 100)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=YIELDDISC(${D(2008, 2, 15)}, ${D(2008, 3, 15)}, 0, 100)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=YIELDDISC(${D(2008, 2, 15)}, ${D(2008, 3, 15)}, 99.795, 0)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=YIELDDISC(${D(2008, 2, 15)}, ${D(2008, 3, 15)}, 99.795, 100, 5)`)), '#NUM!');
});

test('YIELDMAT: 満期利息付き証券の利回り (basis 2)', () => {
  assertApprox(
    evalWith(`=YIELDMAT(${D(2008, 3, 15)}, ${D(2008, 11, 3)}, ${D(2007, 10, 15)}, 0.0625, 100.0123, 2)`),
    0.06070066772338168,
    1e-9,
  );
});

test('YIELDMAT: basis 0', () => {
  assertApprox(
    evalWith(`=YIELDMAT(${D(2008, 3, 15)}, ${D(2008, 11, 3)}, ${D(2007, 10, 15)}, 0.0625, 100.0123, 0)`),
    0.060717145598157114,
    1e-9,
  );
});

test('YIELDMAT: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith(`=YIELDMAT(${D(2008, 11, 3)}, ${D(2008, 3, 15)}, ${D(2007, 10, 15)}, 0.0625, 100)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=YIELDMAT(${D(2008, 3, 15)}, ${D(2008, 11, 3)}, ${D(2007, 10, 15)}, -0.1, 100)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=YIELDMAT(${D(2008, 3, 15)}, ${D(2008, 11, 3)}, ${D(2007, 10, 15)}, 0.0625, 0)`)), '#NUM!');
});

test('ACCRINTM: 経過利息 (basis 3)', () => {
  assertApprox(
    evalWith(`=ACCRINTM(${D(2008, 4, 1)}, ${D(2008, 6, 15)}, 0.1, 1000, 3)`),
    20.54794520547945,
    1e-9,
  );
});

test('ACCRINTM: basis 0 と basis 1', () => {
  assertApprox(
    evalWith(`=ACCRINTM(${D(2008, 4, 1)}, ${D(2008, 6, 15)}, 0.1, 1000, 0)`),
    20.555555555555557,
    1e-9,
  );
  assertApprox(
    evalWith(`=ACCRINTM(${D(2008, 4, 1)}, ${D(2008, 6, 15)}, 0.1, 1000, 1)`),
    20.491803278688526,
    1e-9,
  );
});

test('ACCRINTM: 6 引数 (issue, first_interest, settlement, rate, par, basis) も受け付ける', () => {
  assertApprox(
    evalWith(`=ACCRINTM(${D(2008, 4, 1)}, ${D(2008, 5, 1)}, ${D(2008, 6, 15)}, 0.1, 1000, 3)`),
    20.54794520547945,
    1e-9,
  );
});

test('ACCRINTM: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith(`=ACCRINTM(${D(2008, 6, 15)}, ${D(2008, 4, 1)}, 0.1, 1000)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=ACCRINTM(${D(2008, 4, 1)}, ${D(2008, 6, 15)}, 0, 1000)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=ACCRINTM(${D(2008, 4, 1)}, ${D(2008, 6, 15)}, 0.1, 0)`)), '#NUM!');
});

// ---------------------------------------------------------------------------
// ODDFPRICE / ODDFYIELD / ODDLPRICE / ODDLYIELD
// ---------------------------------------------------------------------------

test('ODDFPRICE: 初回クーポンが短い場合', () => {
  assertApprox(
    evalWith(`=ODDFPRICE(${D(2008, 11, 11)}, ${D(2021, 3, 1)}, ${D(2008, 10, 15)}, ${D(2009, 3, 1)}, 0.0785, 0.0625, 100, 2, 1)`),
    113.59771747407883,
  );
  assertApprox(
    evalWith(`=ODDFPRICE(${D(2008, 11, 11)}, ${D(2021, 3, 1)}, ${D(2008, 10, 15)}, ${D(2009, 3, 1)}, 0.0785, 0.0625, 100, 2, 0)`),
    113.59920582823823,
  );
});

test('ODDFPRICE: 初回クーポンが長い場合', () => {
  assertApprox(
    evalWith(`=ODDFPRICE(${D(2008, 11, 11)}, ${D(2021, 3, 1)}, ${D(2008, 6, 1)}, ${D(2009, 3, 1)}, 0.0785, 0.0625, 100, 2, 1)`),
    113.54368014890734,
  );
  assertApprox(
    evalWith(`=ODDFPRICE(${D(2008, 11, 11)}, ${D(2021, 3, 1)}, ${D(2008, 6, 1)}, ${D(2009, 3, 1)}, 0.0785, 0.0625, 100, 2, 0)`),
    113.54477235990258,
  );
});

test('ODDFYIELD: 価格から利回りを逆算する', () => {
  assertApprox(
    evalWith(`=ODDFYIELD(${D(2008, 11, 11)}, ${D(2021, 3, 1)}, ${D(2008, 10, 15)}, ${D(2009, 3, 1)}, 0.0785, 113.59771747407883, 100, 2, 1)`),
    0.0625,
    1e-6,
  );
});

test('ODDFPRICE / ODDFYIELD: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith(`=ODDFPRICE(${D(2008, 11, 11)}, ${D(2008, 10, 1)}, ${D(2008, 10, 15)}, ${D(2009, 3, 1)}, 0.0785, 0.0625, 100, 2)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=ODDFPRICE(${D(2008, 11, 11)}, ${D(2021, 3, 1)}, ${D(2008, 10, 15)}, ${D(2009, 3, 1)}, 0.0785, 0, 100, 2)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=ODDFYIELD(${D(2008, 11, 11)}, ${D(2021, 3, 1)}, ${D(2008, 10, 15)}, ${D(2009, 3, 1)}, 0.0785, 0, 100, 2)`)), '#NUM!');
});

test('ODDLPRICE: 最終クーポンが不規則な場合', () => {
  assertApprox(
    evalWith(`=ODDLPRICE(${D(2008, 2, 7)}, ${D(2008, 6, 15)}, ${D(2007, 10, 15)}, 0.0375, 0.0405, 100, 2, 0)`),
    99.87828601472134,
  );
  assertApprox(
    evalWith(`=ODDLPRICE(${D(2008, 2, 7)}, ${D(2008, 6, 15)}, ${D(2007, 10, 15)}, 0.0375, 0.0405, 100, 2, 1)`),
    99.88092765017015,
  );
});

test('ODDLYIELD: 価格から利回りを逆算する', () => {
  assertApprox(
    evalWith(`=ODDLYIELD(${D(2008, 2, 7)}, ${D(2008, 6, 15)}, ${D(2007, 10, 15)}, 0.0375, 99.88092765017015, 100, 2, 1)`),
    0.0405,
    1e-6,
  );
});

test('ODDLPRICE / ODDLYIELD: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith(`=ODDLPRICE(${D(2008, 2, 7)}, ${D(2008, 6, 15)}, ${D(2008, 3, 15)}, 0.0375, 0.0405, 100, 2)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=ODDLPRICE(${D(2008, 2, 7)}, ${D(2008, 6, 15)}, ${D(2007, 10, 15)}, 0.0375, 0, 100, 2)`)), '#NUM!');
  assert.equal(errCode(evalWith(`=ODDLYIELD(${D(2008, 2, 7)}, ${D(2008, 6, 15)}, ${D(2007, 10, 15)}, 0.0375, 0, 100, 2)`)), '#NUM!');
});
