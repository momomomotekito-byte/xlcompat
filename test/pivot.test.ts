import { test } from 'node:test';
import assert from 'node:assert/strict';

import { computePivot, parsePivotTable } from '../src/pivot.ts';
import type { PivotDefinition } from '../src/pivot.ts';
import type { ExcelValue } from '../src/value.ts';

// 売上データ: 1 行目がフィールド名、2 行目以降がデータ
const SALES: ExcelValue[][] = [
  ['地域', '商品', '売上'],
  ['東', 'A', 100],
  ['東', 'B', 200],
  ['西', 'A', 150],
  ['西', 'B', 50],
  ['東', 'A', 20],
];

function salesDef(fn: 'sum' | 'count' | 'average' | 'min' | 'max'): PivotDefinition {
  return {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row' },
      { sourceIndex: 1, name: '商品', area: 'column' },
      { sourceIndex: 2, name: '売上', area: 'data', function: fn },
    ],
  };
}

test('行=地域, 列=商品, 値=売上の合計', () => {
  const result = computePivot(SALES, salesDef('sum'));
  assert.deepEqual(result.header, ['地域', 'A', 'B']);
  assert.deepEqual(result.rows, [
    ['東', 120, 200],
    ['西', 150, 50],
  ]);
});

test('average / count / min / max の集計', () => {
  const average = computePivot(SALES, salesDef('average'));
  assert.deepEqual(average.rows, [
    ['東', 60, 200],
    ['西', 150, 50],
  ]);

  const count = computePivot(SALES, salesDef('count'));
  assert.deepEqual(count.rows, [
    ['東', 2, 1],
    ['西', 1, 1],
  ]);

  const min = computePivot(SALES, salesDef('min'));
  assert.deepEqual(min.rows, [
    ['東', 20, 200],
    ['西', 150, 50],
  ]);

  const max = computePivot(SALES, salesDef('max'));
  assert.deepEqual(max.rows, [
    ['東', 100, 200],
    ['西', 150, 50],
  ]);
});

test('複数の行フィールドで階層を作る', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row' },
      { sourceIndex: 1, name: '商品', area: 'row' },
      { sourceIndex: 2, name: '売上', area: 'data', function: 'sum' },
    ],
  };
  const result = computePivot(SALES, def);
  assert.deepEqual(result.header, ['地域', '商品', '売上']);
  assert.deepEqual(result.rows, [
    ['東', 'A', 120],
    ['東', 'B', 200],
    ['西', 'A', 150],
    ['西', 'B', 50],
  ]);
});

test('複数の値フィールドは列見出しに値名を足す', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row' },
      { sourceIndex: 2, name: '売上合計', area: 'data', function: 'sum' },
      { sourceIndex: 2, name: '売上平均', area: 'data', function: 'average' },
    ],
  };
  const result = computePivot(SALES, def);
  assert.deepEqual(result.header, ['地域', '売上合計', '売上平均']);
  assert.deepEqual(result.rows, [
    ['東', 320, 320 / 3],
    ['西', 200, 100],
  ]);
});

test('grandTotals オプションで合計行・合計列を付ける', () => {
  const result = computePivot(SALES, salesDef('sum'), { grandTotals: true });
  assert.deepEqual(result.header, ['地域', 'A', 'B', 'Total']);
  assert.deepEqual(result.rows, [
    ['東', 120, 200, 320],
    ['西', 150, 50, 200],
    ['Total', 270, 250, 520],
  ]);
});

test('page / hidden フィールドは出力に影響しない', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row' },
      { sourceIndex: 2, name: '売上', area: 'data', function: 'sum' },
      { sourceIndex: 1, name: '商品', area: 'page' },
      { sourceIndex: 1, name: '商品', area: 'hidden' },
    ],
  };
  const result = computePivot(SALES, def);
  assert.deepEqual(result.header, ['地域', '売上']);
  assert.deepEqual(result.rows, [
    ['東', 320],
    ['西', 200],
  ]);
});

test('parsePivotTable: 最小のピボット XML を読む', () => {
  const xml = `<?xml version="1.0" encoding="UTF-8"?>
<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" cacheId="1">
  <pivotFields count="3">
    <pivotField axis="axisRow" name="地域"/>
    <pivotField axis="axisCol" name="商品"/>
    <pivotField dataField="1"/>
  </pivotFields>
  <rowFields count="1"><field x="0"/></rowFields>
  <colFields count="1"><field x="1"/></colFields>
  <dataFields count="1">
    <dataField name="売上合計" fld="2" subtotal="sum" baseField="0" baseItem="0"/>
  </dataFields>
</pivotTableDefinition>`;

  const def = parsePivotTable(xml);
  assert.ok(def);
  assert.deepEqual(def.fields, [
    { sourceIndex: 0, name: '地域', area: 'row' },
    { sourceIndex: 1, name: '商品', area: 'column' },
    { sourceIndex: 2, name: '売上合計', area: 'data', function: 'sum' },
  ]);
});

test('parsePivotTable: rowFields の順序と subtotal の関数を反映する', () => {
  const xml = `<pivotTableDefinition>
  <pivotFields count="3">
    <pivotField axis="axisRow" name="地域"/>
    <pivotField axis="axisRow" name="商品"/>
    <pivotField dataField="1"/>
  </pivotFields>
  <rowFields count="2"><field x="1"/><field x="0"/></rowFields>
  <dataFields count="1">
    <dataField name="平均売上" fld="2" subtotal="average"/>
  </dataFields>
</pivotTableDefinition>`;

  const def = parsePivotTable(xml);
  assert.ok(def);
  assert.deepEqual(def.fields, [
    { sourceIndex: 1, name: '商品', area: 'row' },
    { sourceIndex: 0, name: '地域', area: 'row' },
    { sourceIndex: 2, name: '平均売上', area: 'data', function: 'average' },
  ]);
});

test('parsePivotTable: pivotTableDefinition が無ければ undefined', () => {
  assert.equal(parsePivotTable('<worksheet><sheetData/></worksheet>'), undefined);
});

test('parsePivotTable: 壊れた XML は undefined', () => {
  assert.equal(parsePivotTable('<pivotTableDefinition><pivotFields>'), undefined);
});
