import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { STATS3_FUNCTIONS } from '../src/functions/stats3.ts';
import type { ArgValue, FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、stats3 の関数を足したマップをテスト側で合成して渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(STATS3_FUNCTIONS),
]);

function evalWith(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

/** 関数を直接呼び、エラーならコードを返す。 */
function call(name: string, args: ArgValue[]): ExcelValue {
  const fn = STATS3_FUNCTIONS[name];
  assert.ok(fn, `${name} is not registered`);
  return fn(args);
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

/** 配列結果を数値行列として比較する。 */
function assertMatrix(actual: ExcelValue, expected: number[][], tol = 1e-9): void {
  const m = actual as unknown as ExcelValue[][];
  assert.ok(Array.isArray(m), `expected a matrix but got ${String(actual)}`);
  assert.equal(m.length, expected.length, 'row count');
  for (let r = 0; r < expected.length; r++) {
    const row = m[r]!;
    const exp = expected[r]!;
    assert.equal(row.length, exp.length, `column count at row ${r}`);
    for (let c = 0; c < exp.length; c++) {
      const v = row[c];
      assert.equal(typeof v, 'number', `expected a number at [${r}][${c}]`);
      assert.ok(Math.abs((v as number) - exp[c]!) < tol, `at [${r}][${c}] expected ${exp[c]!} but got ${String(v)}`);
    }
  }
}

function sheetFrom(columns: Record<string, ExcelValue[]>): Sheet {
  const sheet = new Sheet();
  for (const [col, values] of Object.entries(columns)) {
    values.forEach((v, i) => sheet.set(`${col}${i + 1}`, v));
  }
  return sheet;
}

// --- MAXIFS / MINIFS ------------------------------------------------------

test('MAXIFS: 条件を満たす行の最大値', () => {
  const sheet = sheetFrom({
    A: [10, 20, 30, 40, 50],
    B: [1, 2, 3, 4, 5],
  });
  assert.equal(evalWith('=MAXIFS(A1:A5,B1:B5,">2")', sheet), 50);
  assert.equal(evalWith('=MAXIFS(A1:A5,B1:B5,"<=2")', sheet), 20);
});

test('MAXIFS: 複数条件 (AND)', () => {
  const sheet = sheetFrom({
    A: [10, 20, 30, 40, 50],
    B: [1, 2, 3, 4, 5],
    C: ['x', 'y', 'x', 'y', 'x'],
  });
  assert.equal(evalWith('=MAXIFS(A1:A5,B1:B5,">1",C1:C5,"x")', sheet), 50);
  assert.equal(evalWith('=MAXIFS(A1:A5,B1:B5,">1",C1:C5,"y")', sheet), 40);
});

test('MAXIFS: ワイルドカード・<>・完全一致', () => {
  assert.equal(call('MAXIFS', [[[10, 20, 30]], [['x1', 'y2', 'x3']], 'x*']), 30);
  assert.equal(call('MAXIFS', [[[10, 20, 30]], [['x1', 'y2', 'x3']], '<>x*']), 20);
  assert.equal(call('MAXIFS', [[[10, 20, 30]], [['x1', 'y2', 'x3']], 'y2']), 20);
  assert.equal(call('MAXIFS', [[[10, 20, 30]], [[1, 2, 3]], 2]), 20);
});

test('MAXIFS: 一致なしは 0、範囲サイズ違いは #VALUE!', () => {
  assert.equal(call('MAXIFS', [[[5, 6]], [[1, 2]], 'x*']), 0);
  assert.equal(errCode(call('MAXIFS', [[[5, 6], [7, 8]], [[1, 2]], '>1'])), '#VALUE!');
  assert.equal(errCode(call('MAXIFS', [[[5, 6]], [[1, 2]]])), '#VALUE!');
});

test('MINIFS: 条件を満たす行の最小値', () => {
  const sheet = sheetFrom({
    A: [10, 20, 30, 40, 50],
    B: [1, 2, 3, 4, 5],
  });
  assert.equal(evalWith('=MINIFS(A1:A5,B1:B5,">2")', sheet), 30);
  assert.equal(evalWith('=MINIFS(A1:A5,B1:B5,"<>3")', sheet), 10);
  assert.equal(call('MINIFS', [[[5, 6]], [[1, 2]], 'x*']), 0);
});

// --- PROB -----------------------------------------------------------------

test('PROB: upper_limit 省略は lower_limit と等しい値の確率', () => {
  assertApprox(call('PROB', [[[0, 1, 2, 3]], [[0.2, 0.3, 0.1, 0.4]], 2]), 0.1);
});

test('PROB: 区間 [lower, upper] の確率', () => {
  assertApprox(call('PROB', [[[0, 1, 2, 3]], [[0.2, 0.3, 0.1, 0.4]], 1, 3]), 0.8);
  assertApprox(call('PROB', [[[0, 1, 2, 3]], [[0.2, 0.3, 0.1, 0.4]], -1, 1]), 0.5);
});

test('PROB: 確率の合計が 1 でない・範囲長が違う', () => {
  assert.equal(errCode(call('PROB', [[[0, 1]], [[0.2, 0.3]]])), '#NUM!');
  assert.equal(errCode(call('PROB', [[[0, 1]], [[0.5, 0.5]], 0, 1])), undefined);
  assert.equal(errCode(call('PROB', [[[0, 1]], [[0.5]]])), '#N/A');
  assert.equal(errCode(call('PROB', [[[0, 1]], [[0, 1]]])), '#NUM!');
  assert.equal(errCode(call('PROB', [[[0, 1]], [[1.5, -0.5]]])), '#NUM!');
});

// --- TREND / GROWTH -------------------------------------------------------

test('TREND: 単回帰の予測値を new_x の形状で返す', () => {
  assertMatrix(call('TREND', [[[1], [2], [3]], [[2], [4], [6]], [[4], [5]]]), [[2], [2.5]]);
  // 傾き 2、切片 0
  assertMatrix(call('TREND', [[[2], [4], [6]], [[1], [2], [3]], [[10]]]), [[20]]);
});

test('TREND: known_x / new_x 省略時は 1..n で当てはめる', () => {
  assertMatrix(call('TREND', [[[2], [4], [6]]]), [[2], [4], [6]]);
});

test('TREND: const=FALSE は原点を通す', () => {
  // y = 3x に y = 3x + 1 を合わせる → 切片なしの傾き = Σxy/Σx² = 18/5 = 3.6
  assertMatrix(call('TREND', [[[4], [7]], [[1], [2]], [[2]], 0]), [[7.2]]);
});

test('TREND: サイズ違いは #REF!、x が一定なら #DIV/0!', () => {
  assert.equal(errCode(call('TREND', [[[1], [2]], [[1]]])), '#REF!');
  assert.equal(errCode(call('TREND', [[[1], [2]], [[3], [3]]])), '#DIV/0!');
});

test('GROWTH: 指数回帰 y = b*m^x の予測値', () => {
  assertMatrix(
    call('GROWTH', [[[2], [8], [32]], [[1], [2], [3]], [[4], [5]]]),
    [[128], [512]],
    1e-9,
  );
});

test('GROWTH: y に 0 以下があれば #NUM!', () => {
  assert.equal(errCode(call('GROWTH', [[[2], [0], [8]], [[1], [2], [3]]])), '#NUM!');
});

// --- LINEST / LOGEST ------------------------------------------------------

test('LINEST: 単回帰の傾きと切片を [m, b] で返す', () => {
  assertMatrix(call('LINEST', [[[2], [4], [6]], [[1], [2], [3]]]), [[2, 0]]);
  assertMatrix(call('LINEST', [[[3], [5], [7]], [[1], [2], [3]]]), [[2, 1]]);
});

test('LINEST: const=FALSE は切片 0', () => {
  assertMatrix(call('LINEST', [[[2], [4], [6]], [[1], [2], [3]], 0]), [[2, 0]]);
});

test('LINEST: stats=TRUE は 5 行 x 2 列 (1 行目に傾き・切片)', () => {
  const m = call('LINEST', [[[3], [5], [7]], [[1], [2], [3]], 1, 1]) as unknown as ExcelValue[][];
  assert.equal(m.length, 5);
  assert.equal(m[0]!.length, 2);
  assert.ok(Math.abs((m[0]![0] as number) - 2) < 1e-12);
  assert.ok(Math.abs((m[0]![1] as number) - 1) < 1e-12);
  assert.ok(Math.abs((m[2]![0] as number) - 1) < 1e-12); // R²
});

test('LOGEST: 指数回帰の係数 [m, b]', () => {
  assertMatrix(call('LOGEST', [[[2], [8], [32]], [[1], [2], [3]]]), [[4, 0.5]]);
});

// --- F.TEST ---------------------------------------------------------------

test('F.TEST: 2 標本の分散比の両側確率', () => {
  assertApprox(call('F.TEST', [[[6, 7, 9, 15, 21]], [[20, 28, 31, 38, 40]]]), 0.6483178467861748, 1e-10);
});

test('F.TEST: データ不足・分散 0 は #DIV/0!', () => {
  assert.equal(errCode(call('F.TEST', [[[1]], [[1, 2, 3]]])), '#DIV/0!');
  assert.equal(errCode(call('F.TEST', [[[1, 1, 1]], [[1, 2, 3]]])), '#DIV/0!');
});

// --- T.TEST ---------------------------------------------------------------

const T1: ArgValue = [[3, 4, 5, 8, 9, 1, 2, 4, 5]];
const T2: ArgValue = [[6, 19, 3, 2, 14, 4, 5, 17, 1]];

test('T.TEST: 対応あり (type=1) は Excel の例と一致 (0.196016)', () => {
  assertApprox(call('T.TEST', [T1, T2, 2, 1]), 0.196016, 1e-6);
  assertApprox(call('T.TEST', [T1, T2, 1, 1]), 0.098008, 1e-6);
});

test('T.TEST: 等分散 (type=2)・Welch (type=3)', () => {
  assertApprox(call('T.TEST', [T1, T2, 2, 2]), 0.19199588676039692, 1e-10);
  assertApprox(call('T.TEST', [T1, T2, 2, 3]), 0.20229392336867513, 1e-10);
});

test('T.TEST: 同じ配列なら p=1、不正な tails/type は #NUM!', () => {
  assertApprox(call('T.TEST', [T1, T1, 2, 2]), 1);
  assert.equal(errCode(call('T.TEST', [T1, T2, 3, 1])), '#NUM!');
  assert.equal(errCode(call('T.TEST', [T1, T2, 2, 4])), '#NUM!');
});

test('T.TEST: 対応ありで長さが違うと #N/A', () => {
  assert.equal(errCode(call('T.TEST', [[[1, 2, 3]], [[1, 2]], 2, 1])), '#N/A');
});

// --- CHISQ.TEST -----------------------------------------------------------

test('CHISQ.TEST: 実測値と期待値のカイ二乗検定', () => {
  assertApprox(call('CHISQ.TEST', [[[58, 35]], [[45.35, 47.65]]]), 0.008682970191150052, 1e-10);
  // chi2 = 2, df = 1 → P(X > 2) = 0.157299...
  assertApprox(call('CHISQ.TEST', [[[30, 20]], [[25, 25]]]), 0.15729920705028455, 1e-9);
});

test('CHISQ.TEST: 形状違いは #N/A、期待値 0 は #DIV/0!', () => {
  assert.equal(errCode(call('CHISQ.TEST', [[[1, 2]], [[1], [2]]])), '#N/A');
  assert.equal(errCode(call('CHISQ.TEST', [[[1, 2]], [[1, 0]]])), '#DIV/0!');
});

// --- SKEW.P ---------------------------------------------------------------

test('SKEW.P: 母集団の歪度', () => {
  assertApprox(call('SKEW.P', [3, 4, 5, 2, 3, 4, 5, 6, 4, 7]), 0.303193339354144, 1e-12);
  // 左右対称なら 0
  assertApprox(call('SKEW.P', [1, 2, 3, 4, 5]), 0);
});

test('SKEW.P: 3 個未満・全同値は #DIV/0!', () => {
  assert.equal(errCode(call('SKEW.P', [1, 2])), '#DIV/0!');
  assert.equal(errCode(call('SKEW.P', [2, 2, 2])), '#DIV/0!');
});

// --- 登録 ---------------------------------------------------------------

test('STATS3_FUNCTIONS: 全関数が登録されている', () => {
  const names = ['MAXIFS', 'MINIFS', 'PROB', 'TREND', 'GROWTH', 'LINEST', 'LOGEST', 'F.TEST', 'T.TEST', 'CHISQ.TEST', 'SKEW.P'];
  for (const name of names) assert.equal(typeof STATS3_FUNCTIONS[name], 'function', name);
});
