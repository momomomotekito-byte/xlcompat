import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { STATS_FUNCTIONS } from '../src/functions/stats.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、統計関数を足したマップをテスト側で作って渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(STATS_FUNCTIONS),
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

function errCode(v: ExcelValue): string | undefined {
  return v instanceof XlError ? v.code : undefined;
}

function assertApprox(actual: ExcelValue, expected: number): void {
  assert.equal(typeof actual, 'number', `expected a number but got ${String(actual)}`);
  assert.ok(
    Math.abs((actual as number) - expected) < 1e-9,
    `expected ${expected} but got ${String(actual)}`,
  );
}

// --- MEDIAN ---------------------------------------------------------------

test('MEDIAN: 範囲は数値のみ採用、空セル・論理値・テキストは無視', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 'x');
  sheet.set('A3', true);
  // A4 は空のまま
  sheet.set('A5', 5);
  // 数値は 1 と 5 だけ -> 中央値 3
  assert.equal(evalWith('=MEDIAN(A1:A5)', sheet), 3);
});

test('MEDIAN: 直接引数は数値化される', () => {
  assert.equal(evalWith('=MEDIAN(1,"3",5)'), 3); // "3" は 3、TRUE は 1
  assert.equal(evalWith('=MEDIAN(1,2,3,4)'), 2.5); // 偶数個は中央 2 つの平均
  assert.equal(evalWith('=MEDIAN(1,TRUE)'), 1); // [1,1] -> 1
});

test('MEDIAN: データなしは #NUM!、変換不能テキストは #VALUE!', () => {
  assert.equal(errCode(STATS_FUNCTIONS.MEDIAN!([])), '#NUM!');
  assert.equal(errCode(evalWith('=MEDIAN("abc")')), '#VALUE!');
});

test('MEDIAN: 範囲内のエラーは伝播する', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', new XlError('#DIV/0!'));
  sheet.set('A3', 3);
  assert.equal(errCode(evalWith('=MEDIAN(A1:A3)', sheet)), '#DIV/0!');
});

// --- MODE.SNGL ------------------------------------------------------------

test('MODE.SNGL: 最頻値、同数なら最初に現れた値、重複なしは #N/A', () => {
  assert.equal(evalWith('=MODE.SNGL(1,2,2,3,3)'), 2);
  assert.equal(evalWith('=MODE.SNGL(3,3,1,1)'), 3); // 同数 -> 最初に現れた 3
  assert.equal(errCode(evalWith('=MODE.SNGL(1,2,3)')), '#N/A');
  assert.equal(errCode(STATS_FUNCTIONS['MODE.SNGL']!([])), '#N/A');
});

// --- 分散・標準偏差 --------------------------------------------------------

const DATA = [2, 4, 4, 4, 5, 5, 7, 9]; // 平均 5, 偏差平方和 32

test('VAR.P / STDEV.P: 母集団 (n で割る)', () => {
  assert.equal(evalWith(`=VAR.P(${DATA.join(',')})`), 4); // 32/8
  assert.equal(evalWith(`=STDEV.P(${DATA.join(',')})`), 2);
});

test('VAR.S / STDEV.S: 標本 (n-1 で割る)', () => {
  assertApprox(evalWith(`=VAR.S(${DATA.join(',')})`), 32 / 7);
  assertApprox(evalWith(`=STDEV.S(${DATA.join(',')})`), Math.sqrt(32 / 7));
});

test('STDEV.S / VAR.S: データ 1 件以下は #DIV/0!', () => {
  assert.equal(errCode(evalWith('=STDEV.S(5)')), '#DIV/0!');
  assert.equal(errCode(evalWith('=VAR.S(5)')), '#DIV/0!');
  assert.equal(errCode(STATS_FUNCTIONS['STDEV.S']!([])), '#DIV/0!');
});

test('STDEV.P / VAR.P: データなしは #DIV/0!', () => {
  assert.equal(errCode(STATS_FUNCTIONS['STDEV.P']!([])), '#DIV/0!');
  assert.equal(errCode(STATS_FUNCTIONS['VAR.P']!([])), '#DIV/0!');
});

test('STDEV.S: 範囲内のテキスト・空セルは無視', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 'x');
  sheet.set('A3', 3);
  // 数値は [1,3] -> 標本分散 (1+1)/1 = 2, 標準偏差 sqrt(2)
  assertApprox(evalWith('=VAR.S(A1:A3)', sheet), 2);
  assertApprox(evalWith('=STDEV.S(A1:A3)', sheet), Math.sqrt(2));
});

// --- LARGE / SMALL --------------------------------------------------------

test('LARGE / SMALL: k 番目に大きい/小さい値', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  assert.equal(evalWith('=LARGE(A1:A5,2)', sheet), 4);
  assert.equal(evalWith('=SMALL(A1:A5,2)', sheet), 2);
  assert.equal(evalWith('=LARGE(A1:A5,1)', sheet), 5);
});

test('LARGE / SMALL: k が範囲外なら #NUM!', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  assert.equal(errCode(evalWith('=LARGE(A1:A5,6)', sheet)), '#NUM!');
  assert.equal(errCode(evalWith('=LARGE(A1:A5,0)', sheet)), '#NUM!');
  assert.equal(errCode(evalWith('=SMALL(A1:A5,6)', sheet)), '#NUM!');
  assert.equal(errCode(STATS_FUNCTIONS.LARGE!([[], 1])), '#NUM!');
});

// --- RANK.EQ --------------------------------------------------------------

test('RANK.EQ: 降順 (省略時) と昇順', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  assert.equal(evalWith('=RANK.EQ(4,A1:A5)', sheet), 2); // 降順: 5=1, 4=2
  assert.equal(evalWith('=RANK.EQ(4,A1:A5,1)', sheet), 4); // 昇順: 1,2,3,4 -> 4
});

test('RANK.EQ: 同値は同じ順位、見つからなければ #N/A', () => {
  const sheet = sheetWith([1, 4, 4, 5]);
  assert.equal(evalWith('=RANK.EQ(4,A1:A4)', sheet), 2);
  const sheet2 = sheetWith([1, 2, 3]);
  assert.equal(errCode(evalWith('=RANK.EQ(10,A1:A3)', sheet2)), '#N/A');
});

// --- PERCENTILE.INC / QUARTILE.INC ----------------------------------------

test('PERCENTILE.INC: 0..1 を線形補間', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assert.equal(evalWith('=PERCENTILE.INC(A1:A4,0)', sheet), 1);
  assertApprox(evalWith('=PERCENTILE.INC(A1:A4,0.25)', sheet), 1.75);
  assert.equal(evalWith('=PERCENTILE.INC(A1:A4,0.5)', sheet), 2.5);
  assert.equal(evalWith('=PERCENTILE.INC(A1:A4,1)', sheet), 4);
});

test('PERCENTILE.INC: p が範囲外なら #NUM!', () => {
  const sheet = sheetWith([1, 2, 3, 4]);
  assert.equal(errCode(evalWith('=PERCENTILE.INC(A1:A4,1.1)', sheet)), '#NUM!');
  assert.equal(errCode(evalWith('=PERCENTILE.INC(A1:A4,-0.1)', sheet)), '#NUM!');
});

test('QUARTILE.INC: 0..4 の四分位', () => {
  const sheet = sheetWith([1, 2, 3, 4, 5]);
  assert.equal(evalWith('=QUARTILE.INC(A1:A5,0)', sheet), 1);
  assert.equal(evalWith('=QUARTILE.INC(A1:A5,1)', sheet), 2);
  assert.equal(evalWith('=QUARTILE.INC(A1:A5,2)', sheet), 3);
  assert.equal(evalWith('=QUARTILE.INC(A1:A5,3)', sheet), 4);
  assert.equal(evalWith('=QUARTILE.INC(A1:A5,4)', sheet), 5);
  assert.equal(errCode(evalWith('=QUARTILE.INC(A1:A5,5)', sheet)), '#NUM!');
});

// --- GEOMEAN --------------------------------------------------------------

test('GEOMEAN: 相乗平均', () => {
  assert.equal(evalWith('=GEOMEAN(1,4,16)'), 4); // (64)^(1/3)
  assert.equal(evalWith('=GEOMEAN(2,8)'), 4);
});

test('GEOMEAN: 負数・0・空は #NUM!', () => {
  assert.equal(errCode(evalWith('=GEOMEAN(1,-4,16)')), '#NUM!');
  assert.equal(errCode(evalWith('=GEOMEAN(1,0,16)')), '#NUM!');
  assert.equal(errCode(STATS_FUNCTIONS.GEOMEAN!([])), '#NUM!');
});
