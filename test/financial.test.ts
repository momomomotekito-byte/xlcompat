import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { FINANCIAL_FUNCTIONS } from '../src/functions/financial.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、財務・情報関数を足したマップをテスト側で作って渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(FINANCIAL_FUNCTIONS),
]);

function evalWith(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

/** A1, A2, ... に数値を並べたシートを作る */
function sheetWith(values: number[]): Sheet {
  const sheet = new Sheet();
  values.forEach((v, i) => sheet.set(`A${i + 1}`, v));
  return sheet;
}

/** A列に値、B列に日付を並べたシートを作る */
function pairSheet(values: number[], dates: number[]): Sheet {
  const sheet = new Sheet();
  values.forEach((v, i) => sheet.set(`A${i + 1}`, v));
  dates.forEach((d, i) => sheet.set(`B${i + 1}`, d));
  return sheet;
}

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

// --- NPV -------------------------------------------------------------------

test('NPV: 1 期目から割り引く', () => {
  // 100/1.1 + 200/1.21
  assertApprox(evalWith('=NPV(0.1, 100, 200)'), 100 / 1.1 + 200 / 1.21);
});

test('NPV: 範囲内のテキスト・空セルは無視', () => {
  const sheet = new Sheet();
  sheet.set('A1', 100);
  sheet.set('A2', 'x');
  sheet.set('A3', 200);
  assertApprox(evalWith('=NPV(0.1, A1:A3)', sheet), 100 / 1.1 + 200 / 1.21);
});

test('NPV: rate = -1 は #DIV/0!', () => {
  assert.equal(errCode(evalWith('=NPV(-1, 100)')), '#DIV/0!');
});

test('NPV: 引数なしは 0', () => {
  assert.equal(evalWith('=NPV(0.1)'), 0);
});

// --- IRR -------------------------------------------------------------------

test('IRR: 求めた利率で正味現在価値が 0 になる', () => {
  const vals = [-1000, 300, 300, 300, 300];
  const r = evalWith('=IRR(A1:A5)', sheetWith(vals));
  assert.equal(typeof r, 'number');
  const rr = r as number;
  assert.ok(rr > 0 && rr < 1, `rate out of range: ${rr}`);
  let npv = 0;
  for (let i = 0; i < vals.length; i++) npv += vals[i]! / Math.pow(1 + rr, i);
  assert.ok(Math.abs(npv) < 1e-6, `npv=${npv}`);
});

test('IRR: guess を指定しても収束する', () => {
  const r = evalWith('=IRR(A1:A5, -0.1)', sheetWith([-1000, 300, 300, 300, 300]));
  assert.equal(typeof r, 'number');
});

test('IRR: 全て同符号は #NUM!', () => {
  assert.equal(errCode(evalWith('=IRR(A1:A3)', sheetWith([100, 200, 300]))), '#NUM!');
});

test('IRR: 値が 1 個だけなら #NUM!', () => {
  assert.equal(errCode(evalWith('=IRR(A1:A1)', sheetWith([-100]))), '#NUM!');
});

test('IRR: 範囲内のエラーを伝播する', () => {
  const sheet = new Sheet();
  sheet.set('A1', -1000);
  sheet.set('A2', new XlError('#VALUE!'));
  sheet.set('A3', 500);
  assert.equal(errCode(evalWith('=IRR(A1:A3)', sheet)), '#VALUE!');
});

// --- PMT / FV / PV ---------------------------------------------------------

test('PMT: 毎月の返済額', () => {
  assertApprox(evalWith('=PMT(0.1, 10, 1000)'), -162.7453948802);
});

test('PMT: 期首払い (type=1)', () => {
  assertApprox(evalWith('=PMT(0.1, 10, 1000, 0, 1)'), -162.7453948802 / 1.1, 1e-5);
});

test('PMT: nper = 0 は #NUM!', () => {
  assert.equal(errCode(evalWith('=PMT(0.1, 0, 1000)')), '#NUM!');
});

test('FV: 将来価値', () => {
  assertApprox(evalWith('=FV(0.1, 10, -100, -1000)'), 4187.4849202);
});

test('FV: rate = 0 は単純合計', () => {
  assert.equal(evalWith('=FV(0, 10, -100, -1000)'), 2000);
});

test('PV: 現在価値', () => {
  assertApprox(evalWith('=PV(0.1, 10, -100)'), 614.4567106);
});

test('PV: rate = 0 は単純合計', () => {
  assert.equal(evalWith('=PV(0, 10, -100, 200)'), 800);
});

test('FV/PV: 往復で元に戻る', () => {
  const fv = evalWith('=FV(0.05, 7, -120, -500)');
  const sheet = new Sheet();
  sheet.set('A1', fv as number);
  // PV は FV の逆算なので、元の pv (-500) に戻る
  assertApprox(evalWith('=PV(0.05, 7, -120, A1)', sheet), -500);
});

// --- RATE / NPER -----------------------------------------------------------

test('RATE: 既知の利率を解ける (2^(1/10)-1)', () => {
  assertApprox(evalWith('=RATE(10, 0, -1000, 2000)'), Math.pow(2, 0.1) - 1);
});

test('RATE: PMT と往復で一致する', () => {
  const r = evalWith('=RATE(10, PMT(0.1, 10, 1000), 1000)');
  assertApprox(r, 0.1, 1e-7);
});

test('RATE: nper <= 0 は #NUM!', () => {
  assert.equal(errCode(evalWith('=RATE(0, -100, 1000)')), '#NUM!');
});

test('NPER: rate = 0 は割り算', () => {
  assertApprox(evalWith('=NPER(0, -100, 1000)'), 10);
});

test('NPER: PMT と往復で一致する', () => {
  assertApprox(evalWith('=NPER(0.1, PMT(0.1, 10, 1000), 1000)'), 10);
});

test('NPER: rate = 0 かつ pmt = 0 は #DIV/0!', () => {
  assert.equal(errCode(evalWith('=NPER(0, 0, 1000)')), '#DIV/0!');
});

test('NPER: 符号が合わないと #NUM!', () => {
  assert.equal(errCode(evalWith('=NPER(0.1, 100, 1000)')), '#NUM!');
});

// --- XNPV / XIRR -----------------------------------------------------------

test('XNPV: 1 年後は 1 回割り引く', () => {
  const sheet = pairSheet([100, 100], [0, 365]);
  assertApprox(evalWith('=XNPV(0.1, A1:A2, B1:B2)', sheet), 100 + 100 / 1.1);
});

test('XNPV: 値と日付の個数が違うと #NUM!', () => {
  const sheet = pairSheet([100, 100], [0]);
  assert.equal(errCode(evalWith('=XNPV(0.1, A1:A2, B1:B1)', sheet)), '#NUM!');
});

test('XNPV: 日付が昇順でないと #NUM!', () => {
  const sheet = pairSheet([100, 100], [365, 0]);
  assert.equal(errCode(evalWith('=XNPV(0.1, A1:A2, B1:B2)', sheet)), '#NUM!');
});

test('XNPV: 数値でない日付は #VALUE!', () => {
  const sheet = new Sheet();
  sheet.set('A1', 100);
  sheet.set('B1', 'x');
  assert.equal(errCode(evalWith('=XNPV(0.1, A1, B1)', sheet)), '#VALUE!');
});

test('XIRR: 求めた利率で XNPV が 0 になる', () => {
  const values = [-1000, 500, 700];
  const dates = [0, 365, 730];
  const sheet = pairSheet(values, dates);
  const r = evalWith('=XIRR(A1:A3, B1:B3)', sheet);
  assert.equal(typeof r, 'number');
  const rr = r as number;
  let npv = 0;
  for (let i = 0; i < values.length; i++) {
    npv += values[i]! / Math.pow(1 + rr, (dates[i]! - dates[0]!) / 365);
  }
  assert.ok(Math.abs(npv) < 1e-6, `npv=${npv}`);
});

test('XIRR: 全て同符号は #NUM!', () => {
  const sheet = pairSheet([100, 200], [0, 365]);
  assert.equal(errCode(evalWith('=XIRR(A1:A2, B1:B2)', sheet)), '#NUM!');
});

// --- IPMT / PPMT -----------------------------------------------------------

test('IPMT: 1 期目の利息は -pv*rate', () => {
  assertApprox(evalWith('=IPMT(0.1, 1, 3, 1000)'), -100);
});

test('IPMT: 期首払いの 1 期目は 0', () => {
  assert.equal(evalWith('=IPMT(0.1, 1, 3, 1000, 0, 1)'), 0);
});

test('IPMT: per が範囲外なら #NUM!', () => {
  assert.equal(errCode(evalWith('=IPMT(0.1, 4, 3, 1000)')), '#NUM!');
});

test('PPMT: 元金部分 = PMT - IPMT', () => {
  const sheet = new Sheet();
  sheet.set('A1', evalWith('=PMT(0.1, 3, 1000)') as number);
  sheet.set('A2', evalWith('=IPMT(0.1, 2, 3, 1000)') as number);
  assertApprox(evalWith('=PPMT(0.1, 2, 3, 1000)'), (sheet.get('A1') as number) - (sheet.get('A2') as number));
});

test('PPMT: 全期間の元金合計は -pv になる', () => {
  let total = 0;
  for (let per = 1; per <= 3; per++) {
    const sheet = new Sheet();
    sheet.set('A1', per);
    total += evalWith('=PPMT(0.1, A1, 3, 1000)', sheet) as number;
  }
  assertApprox(total, -1000);
});

// --- SLN / EFFECT / NOMINAL ------------------------------------------------

test('SLN: 定額法', () => {
  assert.equal(evalWith('=SLN(10000, 1000, 5)'), 1800);
});

test('SLN: 耐用年数 0 は #DIV/0!', () => {
  assert.equal(errCode(evalWith('=SLN(10000, 1000, 0)')), '#DIV/0!');
});

test('EFFECT: 実効利率', () => {
  assertApprox(evalWith('=EFFECT(0.1, 4)'), Math.pow(1.025, 4) - 1);
});

test('EFFECT: npery は切り捨て', () => {
  assertApprox(evalWith('=EFFECT(0.1, 4.9)'), Math.pow(1.025, 4) - 1);
});

test('EFFECT: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith('=EFFECT(0, 4)')), '#NUM!');
  assert.equal(errCode(evalWith('=EFFECT(0.1, 0)')), '#NUM!');
});

test('NOMINAL: EFFECT の逆算', () => {
  assertApprox(evalWith('=NOMINAL(EFFECT(0.1, 12), 12)'), 0.1);
});

test('NOMINAL: 不正な引数は #NUM!', () => {
  assert.equal(errCode(evalWith('=NOMINAL(-0.1, 4)')), '#NUM!');
  assert.equal(errCode(evalWith('=NOMINAL(0.1, 0.5)')), '#NUM!');
});

// --- 情報関数 --------------------------------------------------------------

test('ISERROR / ISERR / ISNA', () => {
  assert.equal(evalWith('=ISERROR(1/0)'), true);
  assert.equal(evalWith('=ISERROR(1)'), false);
  assert.equal(evalWith('=ISERR(1/0)'), true);
  assert.equal(evalWith('=ISERR(NA())'), false);
  assert.equal(evalWith('=ISNA(NA())'), true);
  assert.equal(evalWith('=ISNA(1/0)'), false);
});

test('ISNUMBER / ISTEXT / ISNONTEXT', () => {
  assert.equal(evalWith('=ISNUMBER(5)'), true);
  assert.equal(evalWith('=ISNUMBER("5")'), false);
  assert.equal(evalWith('=ISTEXT("x")'), true);
  assert.equal(evalWith('=ISTEXT(5)'), false);
  assert.equal(evalWith('=ISNONTEXT(5)'), true);
  assert.equal(evalWith('=ISNONTEXT("x")'), false);
  assert.equal(evalWith('=ISNONTEXT(TRUE)'), true);
});

test('ISBLANK: 空セルだけ TRUE、空文字列は FALSE', () => {
  const sheet = new Sheet();
  assert.equal(evalWith('=ISBLANK(A1)', sheet), true);
  sheet.set('A1', '');
  assert.equal(evalWith('=ISBLANK(A1)', sheet), false);
  sheet.set('A1', 0);
  assert.equal(evalWith('=ISBLANK(A1)', sheet), false);
});

test('ISLOGICAL', () => {
  assert.equal(evalWith('=ISLOGICAL(TRUE)'), true);
  assert.equal(evalWith('=ISLOGICAL(1)'), false);
});

test('ISEVEN / ISODD', () => {
  assert.equal(evalWith('=ISEVEN(2)'), true);
  assert.equal(evalWith('=ISEVEN(3)'), false);
  assert.equal(evalWith('=ISEVEN(2.9)'), true);
  assert.equal(evalWith('=ISODD(3)'), true);
  assert.equal(evalWith('=ISODD(-3)'), true);
  assert.equal(evalWith('=ISODD(4)'), false);
});

test('ISEVEN: 数値でない引数は #VALUE!', () => {
  assert.equal(errCode(evalWith('=ISEVEN("x")')), '#VALUE!');
});

test('NA: #N/A を返す', () => {
  assert.equal(errCode(evalWith('=NA()')), '#N/A');
});

test('TYPE: 数値=1, テキスト=2, 論理値=4, エラー=16, 配列=64', () => {
  assert.equal(evalWith('=TYPE(1)'), 1);
  assert.equal(evalWith('=TYPE("x")'), 2);
  assert.equal(evalWith('=TYPE(TRUE)'), 4);
  assert.equal(evalWith('=TYPE(1/0)'), 16);
  const sheet = sheetWith([1, 2, 3]);
  assert.equal(evalWith('=TYPE(A1:A3)', sheet), 64);
});

test('ERROR.TYPE: エラーコードごとの番号', () => {
  assert.equal(evalWith('=ERROR.TYPE(1/0)'), 2);
  assert.equal(evalWith('=ERROR.TYPE(NA())'), 7);
  assert.equal(evalWith('=ERROR.TYPE("x"+1)'), 3);
  assert.equal(evalWith('=ERROR.TYPE(NOMATCH())'), 5);
  assert.equal(evalWith('=ERROR.TYPE(SQRT(-1))'), 6);
  assert.equal(evalWith('=ERROR.TYPE(#REF!)'), 4);
  assert.equal(errCode(evalWith('=ERROR.TYPE(1)')), '#N/A');
});

test('N: 数値・論理値・テキスト・空セル', () => {
  assert.equal(evalWith('=N(5)'), 5);
  assert.equal(evalWith('=N(TRUE)'), 1);
  assert.equal(evalWith('=N(FALSE)'), 0);
  assert.equal(evalWith('=N("x")'), 0);
  const sheet = new Sheet();
  assert.equal(evalWith('=N(A1)', sheet), 0);
  assert.equal(errCode(evalWith('=N(1/0)')), '#DIV/0!');
});
