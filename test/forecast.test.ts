import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { FORECAST_FUNCTIONS } from '../src/functions/forecast.ts';
import type { ArgValue, FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、forecast の関数を足したマップをテスト側で合成して渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(FORECAST_FUNCTIONS),
]);

function evalWith(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

/** 関数を直接呼び、エラーならコードを返す。 */
function call(name: string, args: ArgValue[]): ExcelValue {
  const fn = FORECAST_FUNCTIONS[name];
  assert.ok(fn, `${name} is not registered`);
  return fn(args);
}

function errCode(v: ExcelValue): string | undefined {
  return v instanceof XlError ? v.code : undefined;
}

function assertApprox(actual: ExcelValue, expected: number, tol: number): void {
  assert.equal(typeof actual, 'number', `expected a number but got ${String(actual)}`);
  assert.ok(
    Math.abs((actual as number) - expected) < tol,
    `expected ${expected} ± ${tol} but got ${String(actual)}`,
  );
}

function sheetFrom(columns: Record<string, ExcelValue[]>): Sheet {
  const sheet = new Sheet();
  for (const [col, values] of Object.entries(columns)) {
    values.forEach((v, i) => sheet.set(`${col}${i + 1}`, v));
  }
  return sheet;
}

const LINEAR = [10, 20, 30, 40, 50, 60];
const SEASONAL = [10, 20, 30, 40, 11, 21, 31, 41, 12, 22, 32, 42];
const TIMELINE = Array.from({ length: 12 }, (_, i) => i + 1);

// --- FORECAST.ETS ---------------------------------------------------------

test('FORECAST.ETS: 線形トレンドの外挿', () => {
  const v = call('FORECAST.ETS', [7, [LINEAR], [TIMELINE.slice(0, 6)], 0]);
  assertApprox(v, 70, 5);
});

test('FORECAST.ETS: 周期指定 (4) で季節変動を捉える', () => {
  const v = call('FORECAST.ETS', [13, [SEASONAL], [TIMELINE], 4]);
  // 次の周期は 13,23,33,43 あたり
  assertApprox(v, 13, 8);
});

test('FORECAST.ETS: 自動周期 (seasonality=1)', () => {
  const auto = call('FORECAST.ETS', [13, [SEASONAL], [TIMELINE], 1]);
  const manual = call('FORECAST.ETS', [13, [SEASONAL], [TIMELINE], 4]);
  assert.equal(typeof auto, 'number');
  assert.equal(typeof manual, 'number');
  // 自動検出が 4 なら同じ結果になる
  assertApprox(auto, manual as number, 1e-9);
});

test('FORECAST.ETS: timeline は不等間隔でも動く (位置を補間)', () => {
  const ys = [[10], [20], [40], [50]];
  const ts = [[1], [2], [4], [5]];
  const at2 = call('FORECAST.ETS', [2, ys, ts, 0]) as number;
  const at3 = call('FORECAST.ETS', [3, ys, ts, 0]) as number;
  const at4 = call('FORECAST.ETS', [4, ys, ts, 0]) as number;
  assert.ok(at2 <= at3 && at3 <= at4, `${at2} <= ${at3} <= ${at4}`);
});

test('FORECAST.ETS: 未ソートの timeline はソートして同じ結果', () => {
  const sortedY = [10, 20, 30, 40, 50, 60];
  const sortedT = [1, 2, 3, 4, 5, 6];
  const order = [3, 0, 5, 2, 1, 4];
  const shuffledY = order.map((i) => sortedY[i]!);
  const shuffledT = order.map((i) => sortedT[i]!);
  const a = call('FORECAST.ETS', [7, [sortedY], [sortedT], 0]);
  const b = call('FORECAST.ETS', [7, [shuffledY], [shuffledT], 0]);
  assert.equal(a, b);
});

test('FORECAST.ETS: 範囲内のテキスト・空セルは無視 (数値のみ)', () => {
  const a = call('FORECAST.ETS', [7, [LINEAR], [TIMELINE.slice(0, 6)], 0]);
  const b = call('FORECAST.ETS', [7, [[10, 'x', 20, null, 30, 40, 50, 60]], [[1, 99, 2, 99, 3, 4, 5, 6]], 0]);
  assertApprox(b, a as number, 1e-9);
});

test('FORECAST.ETS: 長さ不一致は #N/A', () => {
  assert.equal(errCode(call('FORECAST.ETS', [7, [[1, 2, 3]], [[1, 2]], 0])), '#N/A');
});

test('FORECAST.ETS: データ不足は #NUM!', () => {
  assert.equal(errCode(call('FORECAST.ETS', [3, [[1]], [[1]], 0])), '#NUM!');
  assert.equal(errCode(call('FORECAST.ETS', [3, [[1, 2]], [[1, 1]], 0])), '#NUM!');
});

test('FORECAST.ETS: エラーは伝播', () => {
  assert.equal(errCode(call('FORECAST.ETS', [7, [[1, 2, 3]], [[1, 2, new XlError('#VALUE!')]], 0])), '#VALUE!');
  assert.equal(errCode(call('FORECAST.ETS', [new XlError('#N/A'), [[1, 2, 3]], [[1, 2, 3]], 0])), '#N/A');
});

test('FORECAST.ETS: 不正なオプションは #NUM!', () => {
  assert.equal(errCode(call('FORECAST.ETS', [7, [LINEAR], [TIMELINE.slice(0, 6)], -1])), '#NUM!');
  assert.equal(errCode(call('FORECAST.ETS', [7, [LINEAR], [TIMELINE.slice(0, 6)], 0, 2])), '#NUM!');
  assert.equal(errCode(call('FORECAST.ETS', [7, [LINEAR], [TIMELINE.slice(0, 6)], 0, 1, 8])), '#NUM!');
  // 周期がデータ数の半分を超える
  assert.equal(errCode(call('FORECAST.ETS', [7, [LINEAR], [TIMELINE.slice(0, 6)], 4])), '#NUM!');
});

test('FORECAST.ETS: 数式から呼べる (ドット入り関数名)', () => {
  const sheet = sheetFrom({ A: SEASONAL, B: TIMELINE.slice(0, 12) });
  const v = evalWith('=FORECAST.ETS(13,A1:A12,B1:B12,4)', sheet);
  assertApprox(v, 13, 8);
});

// --- FORECAST.ETS.SEASONALITY ---------------------------------------------

test('FORECAST.ETS.SEASONALITY: 周期 4 を検出', () => {
  assert.equal(call('FORECAST.ETS.SEASONALITY', [[SEASONAL], [TIMELINE]]), 4);
});

test('FORECAST.ETS.SEASONALITY: 線形データは 0 (周期性なし) — Excel の実測値', () => {
  assert.equal(call('FORECAST.ETS.SEASONALITY', [[LINEAR], [TIMELINE.slice(0, 6)]]), 0);
});

test('FORECAST.ETS.SEASONALITY: 長さ不一致は #N/A、データ不足は #NUM!', () => {
  assert.equal(errCode(call('FORECAST.ETS.SEASONALITY', [[[1, 2, 3]], [[1, 2]]])), '#N/A');
  assert.equal(errCode(call('FORECAST.ETS.SEASONALITY', [[[1, 2]], [[1, 2]]])), '#NUM!');
});

test('FORECAST.ETS.SEASONALITY: 数式から呼べる', () => {
  const sheet = sheetFrom({ A: SEASONAL, B: TIMELINE.slice(0, 12) });
  assert.equal(evalWith('=FORECAST.ETS.SEASONALITY(A1:A12,B1:B12)', sheet), 4);
});

// --- FORECAST.ETS.CONFINT -------------------------------------------------

test('FORECAST.ETS.CONFINT: 残差に応じた正の半幅', () => {
  const half = call('FORECAST.ETS.CONFINT', [13, [[12, 21, 29, 41, 13, 19, 32, 39, 11, 23, 30, 44]], [TIMELINE], 0.95, 4]);
  assert.equal(typeof half, 'number');
  assert.ok((half as number) > 0);
});

test('FORECAST.ETS.CONFINT: 信頼水準が高いほど半幅が大きい', () => {
  const values = [[12, 21, 29, 41, 13, 19, 32, 39, 11, 23, 30, 44]];
  const ts = [TIMELINE];
  const h95 = call('FORECAST.ETS.CONFINT', [13, values, ts, 0.95, 4]) as number;
  const h99 = call('FORECAST.ETS.CONFINT', [13, values, ts, 0.99, 4]) as number;
  assert.ok(h99 > h95, `${h99} > ${h95}`);
});

test('FORECAST.ETS.CONFINT: 信頼水準の範囲外は #NUM!', () => {
  const values = [[1, 2, 3, 4]];
  const ts = [[1, 2, 3, 4]];
  assert.equal(errCode(call('FORECAST.ETS.CONFINT', [5, values, ts, 0])), '#NUM!');
  assert.equal(errCode(call('FORECAST.ETS.CONFINT', [5, values, ts, 1])), '#NUM!');
});

test('FORECAST.ETS.CONFINT: 数式から呼べる', () => {
  const sheet = sheetFrom({ A: SEASONAL, B: TIMELINE.slice(0, 12) });
  const v = evalWith('=FORECAST.ETS.CONFINT(13,A1:A12,B1:B12,0.95,4)', sheet);
  assert.equal(typeof v, 'number');
});

// --- FORECAST.ETS.STAT ----------------------------------------------------

test('FORECAST.ETS.STAT: 平滑化パラメータは 0..1', () => {
  for (const t of [1, 2, 3]) {
    const v = call('FORECAST.ETS.STAT', [[SEASONAL], [TIMELINE], t, 4]) as number;
    assert.equal(typeof v, 'number');
    assert.ok(v >= 0 && v <= 1, `stat ${t} = ${v}`);
  }
});

test('FORECAST.ETS.STAT: 誤差指標は有限で非負', () => {
  for (const t of [4, 5, 6, 7]) {
    const v = call('FORECAST.ETS.STAT', [[SEASONAL], [TIMELINE], t, 4]) as number;
    assert.equal(typeof v, 'number');
    assert.ok(Number.isFinite(v) && v >= 0, `stat ${t} = ${v}`);
  }
});

test('FORECAST.ETS.STAT: stat_type 8 は timeline のステップ', () => {
  assert.equal(call('FORECAST.ETS.STAT', [[SEASONAL], [TIMELINE], 8, 4]), 1);
  assert.equal(call('FORECAST.ETS.STAT', [[SEASONAL], [[1, 3, 5, 7, 9, 11, 13, 15, 17, 19, 21, 23]], 8, 4]), 2);
});

test('FORECAST.ETS.STAT: stat_type が範囲外なら #NUM!', () => {
  assert.equal(errCode(call('FORECAST.ETS.STAT', [[SEASONAL], [TIMELINE], 0])), '#NUM!');
  assert.equal(errCode(call('FORECAST.ETS.STAT', [[SEASONAL], [TIMELINE], 9])), '#NUM!');
  assert.equal(errCode(call('FORECAST.ETS.STAT', [[SEASONAL], [TIMELINE], 1.5])), '#NUM!');
});

test('FORECAST.ETS.STAT: 数式から呼べる', () => {
  const sheet = sheetFrom({ A: SEASONAL, B: TIMELINE.slice(0, 12) });
  const v = evalWith('=FORECAST.ETS.STAT(A1:A12,B1:B12,8,4)', sheet);
  assert.equal(v, 1);
});

// --- 登録 ----------------------------------------------------------------

test('FORECAST_FUNCTIONS: 4 関数が登録されている', () => {
  const names = Object.keys(FORECAST_FUNCTIONS).sort();
  assert.deepEqual(names, [
    'FORECAST.ETS',
    'FORECAST.ETS.CONFINT',
    'FORECAST.ETS.SEASONALITY',
    'FORECAST.ETS.STAT',
  ]);
});
