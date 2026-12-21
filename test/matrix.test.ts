import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseFormula } from '../src/parser.ts';
import { evaluate } from '../src/evaluator.ts';
import type { FunctionImpl } from '../src/evaluator.ts';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { MATRIX_FUNCTIONS } from '../src/functions/matrix.ts';

// index.ts は編集しないので、行列関数を合成したマップをテスト側で作る
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(MATRIX_FUNCTIONS),
]);

/** 配列を保持したまま評価する (recalc は左上だけ返すため)。 */
function ev(formula: string, sheet: Sheet = new Sheet()): unknown {
  return evaluate(parseFormula(formula), { sheet, functions: FNS });
}

function sheetWith(cells: Record<string, ExcelValue>): Sheet {
  const s = new Sheet();
  for (const [ref, v] of Object.entries(cells)) s.set(ref, v);
  return s;
}

function errCode(v: unknown): string | undefined {
  return v instanceof XlError ? v.code : undefined;
}

/** 数値行列を許容誤差で比較する。 */
function assertMatrix(actual: unknown, expected: number[][], tol = 1e-9): void {
  assert.ok(Array.isArray(actual), `expected a matrix but got ${String(actual)}`);
  const m = actual as ExcelValue[][];
  assert.equal(m.length, expected.length, 'row count');
  for (let r = 0; r < expected.length; r++) {
    assert.equal(m[r]!.length, expected[r]!.length, `col count in row ${r}`);
    for (let c = 0; c < expected[r]!.length; c++) {
      const got = m[r]![c];
      assert.equal(typeof got, 'number', `expected number at [${r}][${c}] but got ${String(got)}`);
      assert.ok(
        Math.abs((got as number) - expected[r]![c]!) < tol,
        `at [${r}][${c}]: expected ${expected[r]![c]} but got ${String(got)}`,
      );
    }
  }
}

// --- MDETERM ---------------------------------------------------------------

test('MDETERM: 2x2 と 3x3 の行列式', () => {
  const s2 = sheetWith({ A1: 1, B1: 2, A2: 3, B2: 4 });
  assert.equal(ev('=MDETERM(A1:B2)', s2), -2);
  const s3 = sheetWith({
    A1: 6, B1: 1, C1: 1,
    A2: 4, B2: -2, C2: 5,
    A3: 2, B3: 8, C3: 7,
  });
  assert.equal(ev('=MDETERM(A1:C3)', s3), -306);
});

test('MDETERM: スカラーは 1x1 行列、1x1 の行列式はその値', () => {
  assert.equal(ev('=MDETERM(5)'), 5);
});

test('MDETERM: 非正方行列は #VALUE!', () => {
  const s = sheetWith({ A1: 1, B1: 2 });
  assert.equal(errCode(ev('=MDETERM(A1:B1)', s)), '#VALUE!');
});

test('MDETERM: 非数値セルは #VALUE!、エラーは伝播', () => {
  const sText = sheetWith({ A1: 1, B1: 'x', A2: 3, B2: 4 });
  assert.equal(errCode(ev('=MDETERM(A1:B2)', sText)), '#VALUE!');
  const sErr = sheetWith({ A1: 1, B1: 2, A2: 3, B2: new XlError('#DIV/0!') });
  assert.equal(errCode(ev('=MDETERM(A1:B2)', sErr)), '#DIV/0!');
});

test('MDETERM: 特異行列は 0', () => {
  const s = sheetWith({ A1: 1, B1: 2, A2: 2, B2: 4 });
  assert.equal(ev('=MDETERM(A1:B2)', s), 0);
});

// --- MINVERSE --------------------------------------------------------------

test('MINVERSE: 2x2 の逆行列', () => {
  const s = sheetWith({ A1: 4, B1: 7, A2: 2, B2: 6 });
  assertMatrix(ev('=MINVERSE(A1:B2)', s), [[0.6, -0.7], [-0.2, 0.4]]);
});

test('MINVERSE: A * A^-1 = 単位行列', () => {
  const s = sheetWith({ A1: 1, B1: 2, C1: 3, A2: 0, B2: 1, C2: 4, A3: 5, B3: 6, C3: 0 });
  assertMatrix(ev('=MMULT(MINVERSE(A1:C3),A1:C3)', s), [[1, 0, 0], [0, 1, 0], [0, 0, 1]]);
});

test('MINVERSE: 特異行列は #NUM!', () => {
  const s = sheetWith({ A1: 1, B1: 2, A2: 2, B2: 4 });
  assert.equal(errCode(ev('=MINVERSE(A1:B2)', s)), '#NUM!');
});

test('MINVERSE: 非正方行列は #VALUE!', () => {
  const s = sheetWith({ A1: 1, B1: 2 });
  assert.equal(errCode(ev('=MINVERSE(A1:B1)', s)), '#VALUE!');
});

test('MINVERSE: 1x1 は逆数', () => {
  assertMatrix(ev('=MINVERSE(4)'), [[0.25]]);
  assert.equal(errCode(ev('=MINVERSE(0)')), '#NUM!');
});

// --- MMULT -----------------------------------------------------------------

test('MMULT: 2x2 同士の積', () => {
  const s = sheetWith({ A1: 1, B1: 2, A2: 3, B2: 4, D1: 5, E1: 6, D2: 7, E2: 8 });
  assertMatrix(ev('=MMULT(A1:B2,D1:E2)', s), [[19, 22], [43, 50]]);
});

test('MMULT: 2x3 と 3x1 の積', () => {
  const s = sheetWith({
    A1: 1, B1: 2, C1: 3,
    A2: 4, B2: 5, C2: 6,
    E1: 1, E2: 0, E3: 2,
  });
  assertMatrix(ev('=MMULT(A1:C2,E1:E3)', s), [[7], [16]]);
});

test('MMULT: 次元不一致は #VALUE!', () => {
  const s = sheetWith({ A1: 1, B1: 2, A2: 3, B2: 4, D1: 5, E1: 6, F1: 7 });
  assert.equal(errCode(ev('=MMULT(A1:B2,D1:F1)', s)), '#VALUE!');
});

test('MMULT: スカラー同士は 1x1 の積', () => {
  assertMatrix(ev('=MMULT(2,3)'), [[6]]);
});

test('MMULT: 非数値セルは #VALUE!', () => {
  const s = sheetWith({ A1: 1, B1: 'x', A2: 3, B2: 4, D1: 1, D2: 1 });
  assert.equal(errCode(ev('=MMULT(A1:B2,D1:D2)', s)), '#VALUE!');
});

// --- MUNIT -----------------------------------------------------------------

test('MUNIT: 単位行列', () => {
  assertMatrix(ev('=MUNIT(3)'), [[1, 0, 0], [0, 1, 0], [0, 0, 1]]);
  assertMatrix(ev('=MUNIT(1)'), [[1]]);
});

test('MUNIT: 0 以下や非数値は #VALUE!', () => {
  assert.equal(errCode(ev('=MUNIT(0)')), '#VALUE!');
  assert.equal(errCode(ev('=MUNIT(-2)')), '#VALUE!');
  assert.equal(errCode(ev('=MUNIT("x")')), '#VALUE!');
});

// --- recalc 経由 -----------------------------------------------------------

test('recalc 経由でも行列関数が動く', () => {
  // recalc は配列の左上だけ返す
  assert.equal(recalc('=MDETERM(A1:B2)', sheetWith({ A1: 1, B1: 2, A2: 3, B2: 4 }), FNS), -2);
  assert.equal(recalc('=MMULT(2,3)', new Sheet(), FNS), 6);
});
