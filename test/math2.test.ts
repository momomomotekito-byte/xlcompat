import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { MATH2_FUNCTIONS } from '../src/functions/math2.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、関数を足したマップをテスト側で作って渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(MATH2_FUNCTIONS),
]);

function evalWith(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

function sheetWith(values: number[]): Sheet {
  const sheet = new Sheet();
  values.forEach((v, i) => sheet.set(`A${i + 1}`, v));
  return sheet;
}

/** A 列に xs、B 列に ys を入れたシート */
function sheetPairs(xs: ExcelValue[], ys: ExcelValue[]): Sheet {
  const sheet = new Sheet();
  xs.forEach((v, i) => sheet.set(`A${i + 1}`, v));
  ys.forEach((v, i) => sheet.set(`B${i + 1}`, v));
  return sheet;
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

// --- 配列系 -----------------------------------------------------------------

test('SUMPRODUCT: 要素積の合計、単一範囲は単純合計', () => {
  const sheet = sheetPairs([1, 2, 3], [4, 5, 6]);
  assert.equal(evalWith('=SUMPRODUCT(A1:A3,B1:B3)', sheet), 32);
  assert.equal(evalWith('=SUMPRODUCT(A1:A3)', sheet), 6);
  assert.equal(evalWith('=SUMPRODUCT(2,3)'), 6);
});

test('SUMPRODUCT: 範囲内テキストは 0、サイズ不一致は #VALUE!', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 'x');
  sheet.set('A3', 3);
  sheet.set('B1', 2);
  sheet.set('B2', 2);
  sheet.set('B3', 2);
  sheet.set('B4', 2);
  assert.equal(evalWith('=SUMPRODUCT(A1:A3,B1:B3)', sheet), 8); // (1+0+3)*2
  assert.equal(errCode(evalWith('=SUMPRODUCT(A1:A3,B1:B2)', sheet)), '#VALUE!');
});

test('SUMSQ: 平方和、範囲は数値のみ', () => {
  assert.equal(evalWith('=SUMSQ(3,4)'), 25);
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('A3', 'x');
  sheet.set('A4', 3);
  assert.equal(evalWith('=SUMSQ(A1:A4)', sheet), 14);
  assert.equal(errCode(evalWith('=SUMSQ("abc")')), '#VALUE!');
});

test('SUMX2MY2 / SUMX2PY2 / SUMXMY2: 位置対応の集計', () => {
  const sheet = sheetPairs([2, 3], [1, 1]);
  assert.equal(evalWith('=SUMX2MY2(A1:A2,B1:B2)', sheet), 11); // (4-1)+(9-1)
  assert.equal(evalWith('=SUMX2PY2(A1:A2,B1:B2)', sheet), 15); // (4+1)+(9+1)
  assert.equal(evalWith('=SUMXMY2(A1:A2,B1:B2)', sheet), 5); // 1^2+2^2
  assert.equal(evalWith('=SUMX2MY2(2,1)'), 3);
});

test('SUMX2MY2: 範囲のサイズ不一致は #N/A', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('B1', 1);
  assert.equal(errCode(evalWith('=SUMX2MY2(A1:A2,B1)', sheet)), '#N/A');
});

// --- 統計系 (2 変数) --------------------------------------------------------

test('CORREL: 完全な正/負の相関', () => {
  const pos = sheetPairs([1, 2, 3], [2, 4, 6]);
  assertApprox(evalWith('=CORREL(A1:A3,B1:B3)', pos), 1);
  const neg = sheetPairs([1, 2, 3], [6, 4, 2]);
  assertApprox(evalWith('=CORREL(A1:A3,B1:B3)', neg), -1);
});

test('CORREL: 分散ゼロ・データなしは #DIV/0!', () => {
  const flat = sheetPairs([1, 2, 3], [5, 5, 5]);
  assert.equal(errCode(evalWith('=CORREL(A1:A3,B1:B3)', flat)), '#DIV/0!');
  assert.equal(errCode(evalWith('=CORREL(A1:A3,B1:B2)', sheetPairs([1, 2, 3], [1, 2]))), '#N/A');
});

test('COVARIANCE.P / COVARIANCE.S: 母集団と標本', () => {
  const sheet = sheetPairs([1, 2, 3], [2, 4, 6]);
  assertApprox(evalWith('=COVARIANCE.P(A1:A3,B1:B3)', sheet), 4 / 3);
  assertApprox(evalWith('=COVARIANCE.S(A1:A3,B1:B3)', sheet), 2);
});

test('SLOPE / INTERCEPT: 回帰直線 y = 2x', () => {
  const sheet = sheetPairs([1, 2, 3], [2, 4, 6]);
  assertApprox(evalWith('=SLOPE(B1:B3,A1:A3)', sheet), 2);
  assertApprox(evalWith('=INTERCEPT(B1:B3,A1:A3)', sheet), 0);
});

test('FORECAST.LINEAR: 回帰直線上の予測', () => {
  const sheet = sheetPairs([1, 2, 3], [2, 4, 6]);
  assertApprox(evalWith('=FORECAST.LINEAR(4,B1:B3,A1:A3)', sheet), 8);
});

test('2 変数統計: 数値ペアのみ使う (テキストは位置ごとに捨てる)', () => {
  const sheet = sheetPairs([1, 'x', 3], [2, 100, 6]);
  // 残るペアは (1,2), (3,6) -> 傾き 2
  assertApprox(evalWith('=SLOPE(B1:B3,A1:A3)', sheet), 2);
  assertApprox(evalWith('=CORREL(A1:A3,B1:B3)', sheet), 1);
});

// --- 統計系 (1 変数) --------------------------------------------------------

test('DEVSQ / AVEDEV: 平均からの偏差', () => {
  assert.equal(evalWith('=DEVSQ(1,2,3)'), 2);
  assertApprox(evalWith('=AVEDEV(1,2,3)'), 2 / 3);
  assert.equal(evalWith('=DEVSQ(5)'), 0);
});

test('SKEW: 対称データは 0、右裾は正、件数不足は #DIV/0!', () => {
  assertApprox(evalWith('=SKEW(1,2,3)'), 0);
  assertApprox(evalWith('=SKEW(2,4,6,8,10)'), 0);
  const right = evalWith('=SKEW(1,2,10)');
  assert.equal(typeof right, 'number');
  assert.ok((right as number) > 0);
  assert.equal(errCode(evalWith('=SKEW(1,2)')), '#DIV/0!');
});

test('KURT: 4 件の均等データは -1.2', () => {
  assertApprox(evalWith('=KURT(1,2,3,4)'), -1.2);
  assert.equal(errCode(evalWith('=KURT(1,2,3)')), '#DIV/0!');
});

test('MAXA / MINA: 範囲内のテキストは 0、論理値は 1/0', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 'x');
  sheet.set('A3', true);
  assert.equal(evalWith('=MAXA(A1:A3)', sheet), 1);
  assert.equal(evalWith('=MINA(A1:A3)', sheet), 0);
  assert.equal(evalWith('=MAXA(A1:A10)', sheet), 1); // 空セルは無視
});

test('MAXA / MINA: 値がなければ 0', () => {
  assert.equal(evalWith('=MAXA(A1:A3)', new Sheet()), 0);
  assert.equal(evalWith('=MINA(A1:A3)', new Sheet()), 0);
});

test('COUNTBLANK: 空セルと空文字列を数える', () => {
  const sheet = new Sheet();
  sheet.set('A2', '');
  sheet.set('A3', 5);
  sheet.set('A4', 'x');
  // A1 は空のまま
  assert.equal(evalWith('=COUNTBLANK(A1:A4)', sheet), 2);
});

// --- 数学系: 整数論 --------------------------------------------------------

test('GCD: 最大公約数、負数は #NUM!', () => {
  assert.equal(evalWith('=GCD(24,36,60)'), 12);
  assert.equal(evalWith('=GCD(0,5)'), 5);
  assert.equal(evalWith('=GCD(7)'), 7);
  assert.equal(errCode(evalWith('=GCD(24,-36)')), '#NUM!');
});

test('LCM: 最小公倍数、0 は 0、負数は #NUM!', () => {
  assert.equal(evalWith('=LCM(4,6)'), 12);
  assert.equal(evalWith('=LCM(3,4,5)'), 60);
  assert.equal(evalWith('=LCM(0,5)'), 0);
  assert.equal(errCode(evalWith('=LCM(4,-6)')), '#NUM!');
});

test('FACT: 階乗、切り捨て、負数・大きすぎは #NUM!', () => {
  assert.equal(evalWith('=FACT(5)'), 120);
  assert.equal(evalWith('=FACT(0)'), 1);
  assert.equal(evalWith('=FACT(5.9)'), 120);
  assert.equal(errCode(evalWith('=FACT(-1)')), '#NUM!');
  assert.equal(errCode(evalWith('=FACT(171)')), '#NUM!');
});

test('COMBIN / PERMUT: 組み合わせ・順列', () => {
  assert.equal(evalWith('=COMBIN(5,2)'), 10);
  assert.equal(evalWith('=COMBIN(5,0)'), 1);
  assert.equal(evalWith('=PERMUT(5,2)'), 20);
  assert.equal(evalWith('=PERMUT(5,0)'), 1);
  assert.equal(errCode(evalWith('=COMBIN(2,5)')), '#NUM!');
  assert.equal(errCode(evalWith('=PERMUT(2,5)')), '#NUM!');
});

// --- 数学系: 丸め ----------------------------------------------------------

test('MROUND: 指定倍数への丸め (0.5 は 0 から遠ざかる)', () => {
  assert.equal(evalWith('=MROUND(10,3)'), 9);
  assert.equal(evalWith('=MROUND(-10,-3)'), -9);
  assertApprox(evalWith('=MROUND(1.3,0.2)'), 1.4, 1e-9);
  assert.equal(evalWith('=MROUND(5,0)'), 0);
  assert.equal(errCode(evalWith('=MROUND(5,-2)')), '#NUM!');
});

test('CEILING.MATH: 切り上げ、負数の mode', () => {
  assert.equal(evalWith('=CEILING.MATH(4.3)'), 5);
  assert.equal(evalWith('=CEILING.MATH(5.4,2)'), 6);
  assert.equal(evalWith('=CEILING.MATH(-4.3)'), -4);
  assert.equal(evalWith('=CEILING.MATH(-4.3,1,-1)'), -5);
  assert.equal(evalWith('=CEILING.MATH(5,0)'), 0);
});

test('FLOOR.MATH: 切り捨て、負数の mode', () => {
  assert.equal(evalWith('=FLOOR.MATH(4.7)'), 4);
  assert.equal(evalWith('=FLOOR.MATH(5.4,2)'), 4);
  assert.equal(evalWith('=FLOOR.MATH(-4.3)'), -5);
  assert.equal(evalWith('=FLOOR.MATH(-4.3,1,-1)'), -4);
  assert.equal(evalWith('=FLOOR.MATH(5,0)'), 0);
});

// --- 数学系: 進数・ローマ数字 -------------------------------------------------

test('ROMAN: 1..3999 のローマ数字', () => {
  assert.equal(evalWith('=ROMAN(4)'), 'IV');
  assert.equal(evalWith('=ROMAN(1999)'), 'MCMXCIX');
  assert.equal(evalWith('=ROMAN(3999)'), 'MMMCMXCIX');
  assert.equal(evalWith('=ROMAN(0)'), '');
  assert.equal(errCode(evalWith('=ROMAN(4000)')), '#VALUE!');
  assert.equal(errCode(evalWith('=ROMAN(-1)')), '#VALUE!');
});

test('ARABIC: ローマ数字の解析', () => {
  assert.equal(evalWith('=ARABIC("MCMXCIX")'), 1999);
  assert.equal(evalWith('=ARABIC("IV")'), 4);
  assert.equal(evalWith('=ARABIC("")'), 0);
  assert.equal(errCode(evalWith('=ARABIC("ABC")')), '#VALUE!');
});

test('BASE / DECIMAL: 基数変換', () => {
  assert.equal(evalWith('=BASE(255,16)'), 'FF');
  assert.equal(evalWith('=BASE(7,2,4)'), '0111');
  assert.equal(evalWith('=BASE(0,10)'), '0');
  assert.equal(errCode(evalWith('=BASE(-1,10)')), '#NUM!');
  assert.equal(errCode(evalWith('=BASE(10,1)')), '#NUM!');

  assert.equal(evalWith('=DECIMAL("FF",16)'), 255);
  assert.equal(evalWith('=DECIMAL("111",2)'), 7);
  assert.equal(evalWith('=DECIMAL("Z",36)'), 35);
  assert.equal(errCode(evalWith('=DECIMAL("2",2)')), '#NUM!');
});

// --- 数学系: ビット・商 ----------------------------------------------------

test('BITAND / BITOR / BITXOR: 48bit までの非負整数', () => {
  assert.equal(evalWith('=BITAND(13,25)'), 9);
  assert.equal(evalWith('=BITOR(13,25)'), 29);
  assert.equal(evalWith('=BITXOR(13,25)'), 20);
  assert.equal(errCode(evalWith('=BITAND(-1,1)')), '#NUM!');
  assert.equal(errCode(evalWith('=BITAND(281474976710656,1)')), '#NUM!');
});

test('QUOTIENT: 商の整数部 (0 方向へ切り捨て)', () => {
  assert.equal(evalWith('=QUOTIENT(10,3)'), 3);
  assert.equal(evalWith('=QUOTIENT(-10,3)'), -3);
  assert.equal(evalWith('=QUOTIENT(10,-3)'), -3);
  assert.equal(errCode(evalWith('=QUOTIENT(10,0)')), '#DIV/0!');
});

// --- 数学系: 指数・対数 ----------------------------------------------------

test('SQRTPI / EXP / LN / LOG / LOG10', () => {
  assertApprox(evalWith('=SQRTPI(4)'), Math.sqrt(4 * Math.PI));
  assert.equal(evalWith('=EXP(0)'), 1);
  assert.equal(errCode(evalWith('=EXP(1000)')), '#NUM!');
  assertApprox(evalWith('=LN(EXP(1))'), 1);
  assert.equal(errCode(evalWith('=LN(0)')), '#NUM!');
  assert.equal(evalWith('=LOG(8,2)'), 3);
  assert.equal(evalWith('=LOG(100)'), 2);
  // トークナイザが LOG10 を LOG + 10 に分割するため、数式経由ではなく直接呼ぶ
  assert.equal(MATH2_FUNCTIONS.LOG10!([1000]), 3);
  assert.equal(errCode(evalWith('=LOG(8,1)')), '#DIV/0!');
  assert.equal(errCode(evalWith('=LOG(0)')), '#NUM!');
  assert.equal(errCode(MATH2_FUNCTIONS.LOG10!([0])), '#NUM!');
});

// --- 数学系: 三角関数 ------------------------------------------------------

test('三角関数: SIN / COS / TAN / ASIN / ACOS / ATAN / ATAN2', () => {
  assert.equal(evalWith('=SIN(0)'), 0);
  assert.equal(evalWith('=COS(0)'), 1);
  assert.equal(evalWith('=TAN(0)'), 0);
  assert.equal(evalWith('=ASIN(0)'), 0);
  assert.equal(evalWith('=ACOS(1)'), 0);
  assertApprox(evalWith('=ATAN(1)'), Math.PI / 4);
  assertApprox(evalWith('=ATAN2(1,1)'), Math.PI / 4);
  assert.equal(errCode(evalWith('=ATAN2(0,0)')), '#DIV/0!');
  assert.equal(errCode(evalWith('=ASIN(2)')), '#NUM!');
  assert.equal(errCode(evalWith('=ACOS(-2)')), '#NUM!');
});

test('双曲線関数: SINH / COSH / TANH', () => {
  assert.equal(evalWith('=SINH(0)'), 0);
  assert.equal(evalWith('=COSH(0)'), 1);
  assert.equal(evalWith('=TANH(0)'), 0);
  assert.equal(errCode(evalWith('=SINH(1000)')), '#NUM!');
});

test('RADIANS / DEGREES: 角度とラジアンの変換', () => {
  assertApprox(evalWith('=RADIANS(180)'), Math.PI);
  assertApprox(evalWith('=DEGREES(PI())'), 180);
});

// --- エラー伝播 -----------------------------------------------------------

test('範囲内のエラーは各関数で伝播する', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', new XlError('#DIV/0!'));
  sheet.set('A3', 3);
  assert.equal(errCode(evalWith('=SUMSQ(A1:A3)', sheet)), '#DIV/0!');
  assert.equal(errCode(evalWith('=DEVSQ(A1:A3)', sheet)), '#DIV/0!');
  assert.equal(errCode(evalWith('=MAXA(A1:A3)', sheet)), '#DIV/0!');
  assert.equal(errCode(evalWith('=COUNTBLANK(A1:A3)', sheet)), '#DIV/0!');
});
