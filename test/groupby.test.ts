import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, Sheet, parseFormula, evaluate, XlError } from '../src/index.ts';
import { GROUPBY, PIVOTBY } from '../src/functions/groupby.ts';

const FNS = new Map(FUNCTIONS);
FNS.set('GROUPBY', GROUPBY);
FNS.set('PIVOTBY', PIVOTBY);

function ev(formula: string, sheet: Sheet = new Sheet()): unknown {
  return evaluate(parseFormula(formula), { sheet, functions: FNS });
}

function setRows(s: Sheet, col: string, values: Array<string | number | boolean | null>): void {
  values.forEach((v, i) => {
    if (v !== null) s.set(`${col}${i + 1}`, v);
  });
}

/** 地域・売上 (5 行) */
function salesSheet(): Sheet {
  const s = new Sheet();
  setRows(s, 'A', ['East', 'West', 'East', 'North', 'West']);
  setRows(s, 'B', [100, 200, 150, 50, 300]);
  return s;
}

/** 地域・商品・売上 (5 行) */
function pivotSheet(): Sheet {
  const s = new Sheet();
  setRows(s, 'A', ['East', 'West', 'East', 'West', 'East']);
  setRows(s, 'B', ['Apple', 'Apple', 'Banana', 'Banana', 'Apple']);
  setRows(s, 'C', [10, 20, 30, 40, 5]);
  return s;
}

// ---------------------------------------------------------------------------
// GROUPBY
// ---------------------------------------------------------------------------

test('GROUPBY: SUM (地域・売上の 2 列)', () => {
  assert.deepEqual(ev('=GROUPBY(A1:A5,B1:B5,"SUM")', salesSheet()), [
    ['East', 250],
    ['West', 500],
    ['North', 50],
  ]);
});

test('GROUPBY: 複数キー (地域 × 商品)', () => {
  assert.deepEqual(ev('=GROUPBY(A1:B5,C1:C5,"SUM")', pivotSheet()), [
    ['East', 'Apple', 15],
    ['West', 'Apple', 20],
    ['East', 'Banana', 30],
    ['West', 'Banana', 40],
  ]);
});

test('GROUPBY: AVERAGE', () => {
  assert.deepEqual(ev('=GROUPBY(A1:A5,B1:B5,"AVERAGE")', salesSheet()), [
    ['East', 125],
    ['West', 250],
    ['North', 50],
  ]);
});

test('GROUPBY: COUNT (非空セル)', () => {
  const s = new Sheet();
  setRows(s, 'A', ['a', 'b', 'c', 'd']);
  s.set('B1', 10);
  s.set('B2', 'text');
  // B3 は空
  s.set('B4', 30);
  assert.deepEqual(ev('=GROUPBY(A1:A4,B1:B4,"COUNT")', s), [
    ['a', 1],
    ['b', 1],
    ['c', 0],
    ['d', 1],
  ]);
});

test('GROUPBY: MAX', () => {
  assert.deepEqual(ev('=GROUPBY(A1:A5,B1:B5,"MAX")', salesSheet()), [
    ['East', 150],
    ['West', 300],
    ['North', 50],
  ]);
});

test('GROUPBY: MIN / PRODUCT / MEDIAN', () => {
  assert.deepEqual(ev('=GROUPBY(A1:A5,B1:B5,"MIN")', salesSheet()), [
    ['East', 100],
    ['West', 200],
    ['North', 50],
  ]);
  assert.deepEqual(ev('=GROUPBY(A1:A5,B1:B5,"PRODUCT")', salesSheet()), [
    ['East', 15000],
    ['West', 60000],
    ['North', 50],
  ]);
  assert.deepEqual(ev('=GROUPBY(A1:A5,B1:B5,"MEDIAN")', salesSheet()), [
    ['East', 125],
    ['West', 250],
    ['North', 50],
  ]);
});

test('GROUPBY: 数値 1 と文字列 "1" は別キー', () => {
  const s = new Sheet();
  s.set('A1', 1);
  s.set('A2', '1');
  s.set('B1', 10);
  s.set('B2', 20);
  assert.deepEqual(ev('=GROUPBY(A1:A2,B1:B2,"SUM")', s), [
    [1, 10],
    ['1', 20],
  ]);
});

test('GROUPBY: エラー伝播', () => {
  const s = new Sheet();
  setRows(s, 'A', ['x', 'y', 'z']);
  s.set('B1', 1);
  s.set('B2', new XlError('#DIV/0!'));
  s.set('B3', 2);
  const res = ev('=GROUPBY(A1:A3,B1:B3,"SUM")', s);
  assert.ok(res instanceof XlError);
  assert.equal(res.code, '#DIV/0!');
});

test('GROUPBY: ヘッダー出力 (field_headers=1)', () => {
  const s = new Sheet();
  s.set('A1', 'Region');
  s.set('B1', 'Sales');
  s.set('A2', 'East');
  s.set('B2', 10);
  s.set('A3', 'West');
  s.set('B3', 20);
  assert.deepEqual(ev('=GROUPBY(A1:A3,B1:B3,"SUM",1)', s), [
    ['Region', 'Sales'],
    ['East', 10],
    ['West', 20],
  ]);
});

test('GROUPBY: ヘッダー出力 (field_headers=3, 入力ヘッダーなし)', () => {
  const s = new Sheet();
  setRows(s, 'A', ['East', 'West']);
  setRows(s, 'B', [10, 20]);
  assert.deepEqual(ev('=GROUPBY(A1:A2,B1:B2,"SUM",3)', s), [
    ['Row Field 1', 'Value 1'],
    ['East', 10],
    ['West', 20],
  ]);
});

test('GROUPBY: 総計行 (total_depth=1)', () => {
  const res = ev('=GROUPBY(A1:A5,B1:B5,"SUM",0,1)', salesSheet());
  assert.deepEqual((res as unknown[]).at(-1), ['Total', 800]);
});

test('GROUPBY: 並べ替え (sort_order=-2 は集計値の降順)', () => {
  assert.deepEqual(ev('=GROUPBY(A1:A5,B1:B5,"SUM",0,0,-2)', salesSheet()), [
    ['West', 500],
    ['East', 250],
    ['North', 50],
  ]);
});

test('GROUPBY: filter_array', () => {
  const s = salesSheet();
  setRows(s, 'C', [true, false, true, false, true]);
  assert.deepEqual(ev('=GROUPBY(A1:A5,B1:B5,"SUM",0,0,0,C1:C5)', s), [
    ['East', 250],
    ['West', 300],
  ]);
});

test('GROUPBY: 未知の集計関数は #VALUE!', () => {
  const res = ev('=GROUPBY(A1:A2,B1:B2,"FOO")', salesSheet());
  assert.ok(res instanceof XlError);
  assert.equal(res.code, '#VALUE!');
});

// ---------------------------------------------------------------------------
// PIVOTBY
// ---------------------------------------------------------------------------

test('PIVOTBY: クロス集計 (行=地域, 列=商品)', () => {
  assert.deepEqual(ev('=PIVOTBY(A1:A5,B1:B5,C1:C5,"SUM")', pivotSheet()), [
    [null, 'Apple', 'Banana'],
    ['East', 15, 30],
    ['West', 20, 40],
  ]);
});

test('PIVOTBY: 合計行・合計列', () => {
  assert.deepEqual(ev('=PIVOTBY(A1:A5,B1:B5,C1:C5,"SUM",0,1,1)', pivotSheet()), [
    [null, 'Apple', 'Banana', 'Total'],
    ['East', 15, 30, 45],
    ['West', 20, 40, 60],
    ['Total', 35, 70, 105],
  ]);
});

test('PIVOTBY: COUNT と空セル', () => {
  const s = new Sheet();
  setRows(s, 'A', ['X', 'X', 'Y']);
  setRows(s, 'B', ['P', 'Q', 'P']);
  setRows(s, 'C', [1, 2, 3]);
  assert.deepEqual(ev('=PIVOTBY(A1:A3,B1:B3,C1:C3,"COUNT")', s), [
    [null, 'P', 'Q'],
    ['X', 1, 1],
    ['Y', 1, null],
  ]);
});

test('PIVOTBY: エラー伝播', () => {
  const s = new Sheet();
  setRows(s, 'A', ['X', 'Y']);
  setRows(s, 'B', ['P', 'P']);
  s.set('C1', 1);
  s.set('C2', new XlError('#N/A'));
  const res = ev('=PIVOTBY(A1:A2,B1:B2,C1:C2,"SUM")', s);
  assert.ok(res instanceof XlError);
  assert.equal(res.code, '#N/A');
});
