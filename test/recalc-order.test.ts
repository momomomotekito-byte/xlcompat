import { test } from 'node:test';
import assert from 'node:assert/strict';
import { planRecalc, dirtyCells } from '../src/recalc-order.ts';

test('planRecalc: 依存チェーン A1->B1->C1 の順序', () => {
  const plan = planRecalc([
    { sheet: 'Sheet1', ref: 'C1', formula: '=B1+1' },
    { sheet: 'Sheet1', ref: 'A1', formula: '=1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=A1+1' },
  ]);
  assert.deepEqual(plan.order, ['Sheet1!A1', 'Sheet1!B1', 'Sheet1!C1']);
  assert.deepEqual(plan.circular, []);
  assert.deepEqual(plan.volatile, []);
});

test('planRecalc: 循環 A1<->B1 は circular に入り order から除外', () => {
  const plan = planRecalc([
    { sheet: 'Sheet1', ref: 'A1', formula: '=B1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=A1' },
    { sheet: 'Sheet1', ref: 'C1', formula: '=1' },
  ]);
  assert.deepEqual(plan.circular, [['Sheet1!A1', 'Sheet1!B1']]);
  assert.deepEqual(plan.order, ['Sheet1!C1']);
});

test('planRecalc: 自己参照も circular', () => {
  const plan = planRecalc([{ sheet: 'S', ref: 'A1', formula: '=A1+1' }]);
  assert.deepEqual(plan.circular, [['S!A1']]);
  assert.deepEqual(plan.order, []);
});

test('planRecalc: volatile の検出 (=NOW(), =RAND(), =OFFSET(...))', () => {
  const plan = planRecalc([
    { sheet: 'S', ref: 'A1', formula: '=NOW()' },
    { sheet: 'S', ref: 'B1', formula: '=RAND()' },
    { sheet: 'S', ref: 'C1', formula: '=OFFSET(A1,0,0)' },
    { sheet: 'S', ref: 'D1', formula: '=1' },
  ]);
  assert.deepEqual(plan.volatile, ['S!A1', 'S!B1', 'S!C1']);
  // 揮発性セルは order の末尾にまとまる (依存が無い場合)
  assert.equal(plan.order[0], 'S!D1');
  assert.deepEqual(plan.order.slice(1), ['S!A1', 'S!B1', 'S!C1']);
});

test('planRecalc: volatile でも依存先が先に来る', () => {
  const plan = planRecalc([
    { sheet: 'S', ref: 'A1', formula: '=NOW()' },
    { sheet: 'S', ref: 'B1', formula: '=A1+1' },
  ]);
  assert.deepEqual(plan.volatile, ['S!A1']);
  assert.deepEqual(plan.order, ['S!A1', 'S!B1']);
});

test('dirtyCells: 推移的依存', () => {
  const plan = planRecalc([
    { sheet: 'Sheet1', ref: 'A1', formula: '=1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=A1+1' },
    { sheet: 'Sheet1', ref: 'C1', formula: '=B1+1' },
  ]);
  assert.deepEqual(dirtyCells(plan, ['Sheet1!A1']), ['Sheet1!B1', 'Sheet1!C1']);
  assert.deepEqual(dirtyCells(plan, ['Sheet1!B1']), ['Sheet1!C1']);
  assert.deepEqual(dirtyCells(plan, ['Sheet1!C1']), []);
});

test('dirtyCells: 範囲依存も展開して反映', () => {
  const plan = planRecalc([
    { sheet: 'S', ref: 'B1', formula: '=1' },
    { sheet: 'S', ref: 'B2', formula: '=1' },
    { sheet: 'S', ref: 'A1', formula: '=SUM(B1:B2)' },
  ]);
  assert.deepEqual(dirtyCells(plan, ['S!B2']), ['S!A1']);
});

test('planRecalc: シートをまたぐ依存 (=Sheet2!A1)', () => {
  const plan = planRecalc([
    { sheet: 'Sheet1', ref: 'A1', formula: '=Sheet2!A1+1' },
    { sheet: 'Sheet2', ref: 'A1', formula: '=1' },
  ]);
  assert.deepEqual(plan.order, ['Sheet2!A1', 'Sheet1!A1']);
  assert.deepEqual(dirtyCells(plan, ['Sheet2!A1']), ['Sheet1!A1']);
});

test('planRecalc: 決定論的な順序 (同じ入力で同じ結果)', () => {
  const cells = [
    { sheet: 'S', ref: 'A1', formula: '=1' },
    { sheet: 'S', ref: 'B1', formula: '=1' },
    { sheet: 'S', ref: 'C1', formula: '=A1+B1' },
    { sheet: 'S', ref: 'D1', formula: '=C1' },
  ];
  const first = planRecalc(cells);
  const second = planRecalc(cells);
  assert.deepEqual(first, second);
  // 独立セルは入力順を保つ
  assert.deepEqual(first.order, ['S!A1', 'S!B1', 'S!C1', 'S!D1']);
});
