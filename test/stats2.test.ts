import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { STATS2_FUNCTIONS } from '../src/functions/stats2.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、stats2 の関数を足したマップをテスト側で合成して渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(STATS2_FUNCTIONS),
]);

function evalWith(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

function sheetWith(values: number[]): Sheet {
  const sheet = new Sheet();
  values.forEach((v, i) => sheet.set(`A${i + 1}`, v));
  return sheet;
}

function errCode(v: ExcelValue): string | undefined {
  return v instanceof XlError ? v.code : undefined;
}

function assertApprox(actual: ExcelValue, expected: number, tol = 1e-9): void {
  assert.equal(typeof actual, 'number', `expected a number but got ${String(actual)}`);
  assert.ok(
    Math.abs((actual as number) - expected) < tol,
    `expected ${expected} but got ${String(actual)}`,
  );
}

// --- TRIMMEAN -------------------------------------------------------------

test('TRIMMEAN: 上下から同数ずつ除外した平均', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
  // 10 * 0.2 = 2 -> 上下 1 個ずつ除く -> 2..9 の平均 5.5
  assert.equal(evalWith('=TRIMMEAN(A1:A10,0.2)', sheet), 5.5);
});

test('TRIMMEAN: 除外数は偶数に切り下げ、p=0 は全体の平均', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  // 5 * 0.3 = 1.5 -> floor 1 -> 偶数へ 0 -> 全体平均 3
  assert.equal(evalWith('=TRIMMEAN(A1:A5,0.3)', sheet), 3);
  assert.equal(evalWith('=TRIMMEAN(A1:A5,0)', sheet), 3);
});

test('TRIMMEAN: p が範囲外・データなしは #NUM!', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assert.equal(errCode(evalWith('=TRIMMEAN(A1:A4,1)', sheet)), '#NUM!');
  assert.equal(errCode(evalWith('=TRIMMEAN(A1:A4,-0.1)', sheet)), '#NUM!');
  assert.equal(errCode(STATS2_FUNCTIONS.TRIMMEAN!([[], 0.2])), '#NUM!');
});

// --- HARMEAN --------------------------------------------------------------

test('HARMEAN: 調和平均', () => {
  assertApprox(evalWith('=HARMEAN(1,2,4)'), 3 / 1.75);
  assertApprox(evalWith('=HARMEAN(2,8)'), 3.2); // 2/(0.5+0.125)
});

test('HARMEAN: 0 以下・データなしは #NUM!', () => {
  assert.equal(errCode(evalWith('=HARMEAN(1,0,4)')), '#NUM!');
  assert.equal(errCode(evalWith('=HARMEAN(1,-2)')), '#NUM!');
  assert.equal(errCode(STATS2_FUNCTIONS.HARMEAN!([])), '#NUM!');
});

// --- MODE.MULT ------------------------------------------------------------

test('MODE.MULT: 複数の最頻値を縦ベクトルで返す', () => {
  assert.deepEqual(STATS2_FUNCTIONS['MODE.MULT']!([[[1, 2, 2, 3, 3]]]), [[2], [3]]);
  // 最頻値が 1 つなら 1 行
  assert.deepEqual(STATS2_FUNCTIONS['MODE.MULT']!([[[1, 5, 5, 2]]]), [[5]]);
});

test('MODE.MULT: 重複なしは #N/A、範囲は数値のみ採用', () => {
  assert.equal(errCode(evalWith('=MODE.MULT(1,2,3)')), '#N/A');
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 'x');
  sheet.set('A3', 1);
  sheet.set('A4', true);
  // 数値は [1,1] -> 最頻値 1 (先頭セル)
  assert.equal(evalWith('=MODE.MULT(A1:A4)', sheet), 1);
});

// --- FREQUENCY ------------------------------------------------------------

test('FREQUENCY: ビンごとの度数分布 (ビン数+1 行)', () => {
  const data = [[1], [2], [3], [4], [5], [6]];
  const bins = [[2], [4]];
  assert.deepEqual(STATS2_FUNCTIONS.FREQUENCY!([data, bins]), [[2], [2], [2]]);
});

test('FREQUENCY: ビンが空なら全件を 1 行で返す', () => {
  assert.deepEqual(STATS2_FUNCTIONS.FREQUENCY!([[[1], [2], [3]], []]), [[3]]);
});

test('FREQUENCY: 境界値は「以下」で小さいビンに入る', () => {
  const data = [[1], [2], [3]];
  const bins = [[2], [3]];
  // 2 以下: {1,2} = 2 件、2 超 3 以下: {3} = 1 件、3 超: 0 件
  assert.deepEqual(STATS2_FUNCTIONS.FREQUENCY!([data, bins]), [[2], [1], [0]]);
});

// --- PEARSON / RSQ / STEYX ------------------------------------------------

function twoColumnSheet(xs: number[], ys: number[]): Sheet {
  const sheet = new Sheet();
  xs.forEach((v, i) => sheet.set(`A${i + 1}`, v));
  ys.forEach((v, i) => sheet.set(`B${i + 1}`, v));
  return sheet;
}

test('PEARSON / RSQ: 完全な線形関係は 1', () => {
  const sheet = twoColumnSheet([1, 2, 3, 4], [3, 5, 7, 9]);
  assert.equal(evalWith('=PEARSON(A1:A4,B1:B4)', sheet), 1);
  assert.equal(evalWith('=RSQ(A1:A4,B1:B4)', sheet), 1);
});

test('PEARSON / RSQ: 既知の値', () => {
  const sheet = twoColumnSheet([1, 2, 3, 4], [2, 4, 5, 4]);
  assertApprox(evalWith('=PEARSON(A1:A4,B1:B4)', sheet), 3.5 / Math.sqrt(23.75));
  assertApprox(evalWith('=RSQ(A1:A4,B1:B4)', sheet), 12.25 / 23.75);
});

test('PEARSON: 長さ違いは #N/A、範囲内のエラーは伝播', () => {
  const sheet = twoColumnSheet([1, 2, 3], [1, 2]);
  assert.equal(errCode(evalWith('=PEARSON(A1:A3,B1:B2)', sheet)), '#N/A');

  const sheet2 = twoColumnSheet([1, 2], [1, 2]);
  sheet2.set('B1', new XlError('#VALUE!'));
  assert.equal(errCode(evalWith('=PEARSON(A1:A2,B1:B2)', sheet2)), '#VALUE!');
});

test('STEYX: 回帰の標準誤差', () => {
  const sheet = twoColumnSheet([1, 2, 3, 4], [2, 4, 5, 4]);
  assertApprox(evalWith('=STEYX(B1:B4,A1:A4)', sheet), Math.sqrt(1.15));
});

test('STEYX: データ 2 対以下は #DIV/0!', () => {
  const sheet = twoColumnSheet([1, 2], [1, 2]);
  assert.equal(errCode(evalWith('=STEYX(A1:A2,B1:B2)', sheet)), '#DIV/0!');
});

// --- STANDARDIZE ----------------------------------------------------------

test('STANDARDIZE: (x-平均)/標準偏差', () => {
  assert.equal(evalWith('=STANDARDIZE(5,3,2)'), 1);
  assert.equal(evalWith('=STANDARDIZE(1,3,2)'), -1);
});

test('STANDARDIZE: 標準偏差 0 以下は #NUM!', () => {
  assert.equal(errCode(evalWith('=STANDARDIZE(5,3,0)')), '#NUM!');
  assert.equal(errCode(evalWith('=STANDARDIZE(5,3,-1)')), '#NUM!');
});

// --- Z.TEST ---------------------------------------------------------------

test('Z.TEST: x が平均と等しいとき 0.5', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  assertApprox(evalWith('=Z.TEST(A1:A5,3,2)', sheet), 0.5);
});

test('Z.TEST: 既知の sigma で z=1.96 -> 上側確率 0.0249979', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  const x = 3 - 1.96 / Math.sqrt(5);
  assertApprox(evalWith(`=Z.TEST(A1:A5,${x},1)`, sheet), 0.0249978951482, 1e-9);
});

test('Z.TEST: sigma 省略時は標本標準偏差', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  assertApprox(evalWith('=Z.TEST(A1:A5,2)', sheet), 0.0786496, 1e-6);
});

test('Z.TEST: 空配列は #N/A、sigma<=0 は #NUM!', () => {
  assert.equal(errCode(STATS2_FUNCTIONS['Z.TEST']!([[], 1])), '#N/A');
  const sheet = sheetWith([1, 2, 3]);
  assert.equal(errCode(evalWith('=Z.TEST(A1:A3,2,0)', sheet)), '#NUM!');
});

// --- RANK.AVG -------------------------------------------------------------

test('RANK.AVG: 同値は順位の平均', () => {
  const sheet = sheetWith([1, 2, 2, 3]);
  assert.equal(evalWith('=RANK.AVG(2,A1:A4)', sheet), 2.5); // 降順: 3=1, 2 は 2 と 3 の平均
  assert.equal(evalWith('=RANK.AVG(2,A1:A4,1)', sheet), 2.5); // 昇順: 1=1, 2 は 2 と 3 の平均
});

test('RANK.AVG: 値がなければ #N/A', () => {
  const sheet = sheetWith([1, 2, 3]);
  assert.equal(errCode(evalWith('=RANK.AVG(5,A1:A3)', sheet)), '#N/A');
});

// --- PERCENTILE.EXC / QUARTILE.EXC ----------------------------------------

test('PERCENTILE.EXC: rank=k*(n+1) で補間', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assertApprox(evalWith('=PERCENTILE.EXC(A1:A4,0.25)', sheet), 1.25);
  assertApprox(evalWith('=PERCENTILE.EXC(A1:A4,0.5)', sheet), 2.5);
  assert.equal(evalWith('=PERCENTILE.EXC(A1:A4,0.6)', sheet), 3); // rank=3.0
});

test('PERCENTILE.EXC: k が範囲外は #NUM!', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assert.equal(errCode(evalWith('=PERCENTILE.EXC(A1:A4,0)', sheet)), '#NUM!');
  assert.equal(errCode(evalWith('=PERCENTILE.EXC(A1:A4,1)', sheet)), '#NUM!');
  assert.equal(errCode(evalWith('=PERCENTILE.EXC(A1:A4,0.1)', sheet)), '#NUM!'); // rank<1
});

test('QUARTILE.EXC: 0 と 4 は #NUM!', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assertApprox(evalWith('=QUARTILE.EXC(A1:A4,1)', sheet), 1.25);
  assertApprox(evalWith('=QUARTILE.EXC(A1:A4,2)', sheet), 2.5);
  assert.equal(errCode(evalWith('=QUARTILE.EXC(A1:A4,0)', sheet)), '#NUM!');
  assert.equal(errCode(evalWith('=QUARTILE.EXC(A1:A4,4)', sheet)), '#NUM!');
});

// --- PERCENTRANK.INC ------------------------------------------------------

test('PERCENTRANK.INC: 位置を 0..1 で返す', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assert.equal(evalWith('=PERCENTRANK.INC(A1:A4,1)', sheet), 0);
  assert.equal(evalWith('=PERCENTRANK.INC(A1:A4,4)', sheet), 1);
  assert.equal(evalWith('=PERCENTRANK.INC(A1:A4,2)', sheet), 0.333);
  assert.equal(evalWith('=PERCENTRANK.INC(A1:A4,2.5)', sheet), 0.5);
});

test('PERCENTRANK.INC: 有効桁数で切り捨て、範囲外は #N/A', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assert.equal(evalWith('=PERCENTRANK.INC(A1:A4,2,5)', sheet), 0.33333);
  assert.equal(errCode(evalWith('=PERCENTRANK.INC(A1:A4,0)', sheet)), '#N/A');
  assert.equal(errCode(evalWith('=PERCENTRANK.INC(A1:A4,5)', sheet)), '#N/A');
});

// --- SUBTOTAL -------------------------------------------------------------

test('SUBTOTAL: 集計種別 1-11', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assert.equal(evalWith('=SUBTOTAL(9,A1:A4)', sheet), 10); // SUM
  assert.equal(evalWith('=SUBTOTAL(1,A1:A4)', sheet), 2.5); // AVERAGE
  assert.equal(evalWith('=SUBTOTAL(2,A1:A4)', sheet), 4); // COUNT
  assert.equal(evalWith('=SUBTOTAL(4,A1:A4)', sheet), 4); // MAX
  assert.equal(evalWith('=SUBTOTAL(5,A1:A4)', sheet), 1); // MIN
  assert.equal(evalWith('=SUBTOTAL(6,A1:A4)', sheet), 24); // PRODUCT
  assertApprox(evalWith('=SUBTOTAL(7,A1:A4)', sheet), Math.sqrt(5 / 3)); // STDEV.S
  assertApprox(evalWith('=SUBTOTAL(8,A1:A4)', sheet), Math.sqrt(1.25)); // STDEV.P
  assertApprox(evalWith('=SUBTOTAL(10,A1:A4)', sheet), 5 / 3); // VAR.S
  assertApprox(evalWith('=SUBTOTAL(11,A1:A4)', sheet), 1.25); // VAR.P
});

test('SUBTOTAL: 101-111 は 1-11 と同じ結果', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assert.equal(evalWith('=SUBTOTAL(109,A1:A4)', sheet), 10);
  assert.equal(evalWith('=SUBTOTAL(101,A1:A4)', sheet), 2.5);
});

test('SUBTOTAL: 範囲のテキストは COUNTA だけ数える', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 'x');
  sheet.set('A3', true);
  assert.equal(evalWith('=SUBTOTAL(2,A1:A3)', sheet), 1);
  assert.equal(evalWith('=SUBTOTAL(3,A1:A3)', sheet), 3);
});

test('SUBTOTAL: 範囲内のエラーは伝播する', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', new XlError('#DIV/0!'));
  assert.equal(errCode(evalWith('=SUBTOTAL(9,A1:A2)', sheet)), '#DIV/0!');
});

test('SUBTOTAL: function_num が範囲外は #VALUE!', () => {
  assert.equal(errCode(evalWith('=SUBTOTAL(12,1,2)')), '#VALUE!');
  assert.equal(errCode(evalWith('=SUBTOTAL(0,1,2)')), '#VALUE!');
  assert.equal(errCode(evalWith('=SUBTOTAL(112,1,2)')), '#VALUE!');
});

// --- AGGREGATE ------------------------------------------------------------

function sheetWithError(): Sheet {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', new XlError('#DIV/0!'));
  sheet.set('A3', 3);
  return sheet;
}

test('AGGREGATE: オプション 6 はエラーを無視', () => {
  const sheet = sheetWithError();
  assert.equal(evalWith('=AGGREGATE(9,6,A1:A3)', sheet), 4); // SUM
  assert.equal(evalWith('=AGGREGATE(1,6,A1:A3)', sheet), 2); // AVERAGE
  assert.equal(evalWith('=AGGREGATE(2,6,A1:A3)', sheet), 2); // COUNT
  assert.equal(evalWith('=AGGREGATE(3,6,A1:A3)', sheet), 2); // COUNTA (エラー除外)
  assert.equal(evalWith('=AGGREGATE(4,6,A1:A3)', sheet), 3); // MAX
});

test('AGGREGATE: オプション 4 はエラーを伝播', () => {
  const sheet = sheetWithError();
  assert.equal(errCode(evalWith('=AGGREGATE(9,4,A1:A3)', sheet)), '#DIV/0!');
  assert.equal(evalWith('=AGGREGATE(3,4,A1:A3)', sheet), 3); // COUNTA はエラーも数える
});

test('AGGREGATE: 12-13 (MEDIAN, MODE.SNGL)', () => {
  const sheet = sheetWith([1, 2, 2, 5]);
  assert.equal(evalWith('=AGGREGATE(12,4,A1:A4)', sheet), 2); // MEDIAN
  assert.equal(evalWith('=AGGREGATE(13,4,A1:A4)', sheet), 2); // MODE.SNGL
});

test('AGGREGATE: 14-19 は最後の引数 k を使う', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  assert.equal(evalWith('=AGGREGATE(14,4,A1:A5,2)', sheet), 4); // LARGE
  assert.equal(evalWith('=AGGREGATE(15,4,A1:A5,2)', sheet), 2); // SMALL
  assertApprox(evalWith('=AGGREGATE(16,4,A1:A5,0.25)', sheet), 2); // PERCENTILE.INC
  assert.equal(evalWith('=AGGREGATE(17,4,A1:A5,2)', sheet), 3); // QUARTILE.INC
  assertApprox(evalWith('=AGGREGATE(18,4,A1:A5,0.5)', sheet), 3); // PERCENTILE.EXC
});

test('AGGREGATE: 14-19 でエラーを無視', () => {
  const sheet = sheetWithError();
  assert.equal(evalWith('=AGGREGATE(14,6,A1:A3,1)', sheet), 3);
  assert.equal(errCode(evalWith('=AGGREGATE(14,4,A1:A3,1)', sheet)), '#DIV/0!');
});

test('AGGREGATE: function_num / options が範囲外は #VALUE!', () => {
  assert.equal(errCode(evalWith('=AGGREGATE(20,4,1,2)')), '#VALUE!');
  assert.equal(errCode(evalWith('=AGGREGATE(0,4,1,2)')), '#VALUE!');
  assert.equal(errCode(evalWith('=AGGREGATE(9,8,1,2)')), '#VALUE!');
  assert.equal(errCode(evalWith('=AGGREGATE(14,4,1)')), '#VALUE!'); // k がない
});
