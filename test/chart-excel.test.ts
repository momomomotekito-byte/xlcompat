import { test } from 'node:test';
import assert from 'node:assert/strict';

import { parseChart, renderChart } from '../src/chart.ts';
import type { ChartDefinition, ChartType } from '../src/chart.ts';

const ALL_TYPES: ChartType[] = ['bar', 'column', 'line', 'pie', 'scatter', 'area', 'unknown'];

/** 全種類共通のラウンドトリップ用定義。 */
function sampleDefinition(type: ChartType): ChartDefinition {
  return {
    type,
    title: `${type} グラフ`,
    series: [
      { nameRef: 'S!$B$1', categoryRef: 'S!$A$2:$A$4', valueRef: 'S!$B$2:$B$4' },
      { nameRef: null, categoryRef: null, valueRef: 'S!$C$2:$C$4' },
    ],
  };
}

function count(haystack: string, needle: string): number {
  return haystack.split(needle).length - 1;
}

test('renderChart → parseChart: 全 7 種類で type/title/series を復元する', () => {
  for (const type of ALL_TYPES) {
    const def = sampleDefinition(type);
    assert.deepEqual(parseChart(renderChart(def)), def, type);
  }
});

test('renderChart → parseChart: タイトルなし・参照なし・空系列も復元する', () => {
  for (const type of ALL_TYPES) {
    const def: ChartDefinition = {
      type,
      title: null,
      series: [{ nameRef: null, categoryRef: null, valueRef: null }],
    };
    assert.deepEqual(parseChart(renderChart(def)), def, type);
  }
});

test('renderChart: 系列が空でもグラフ要素を壊さず、軸付き種類は axId を残す', () => {
  for (const type of ALL_TYPES) {
    const def: ChartDefinition = { type, title: '空', series: [] };
    const xml = renderChart(def);

    assert.deepEqual(parseChart(xml), def, type);
    assert.equal(count(xml, '<c:ser>'), 0, `${type}: ser は出力しない`);

    if (type === 'pie') {
      assert.match(xml, /<c:pieChart>/);
      assert.equal(count(xml, '<c:axId'), 0, '円グラフに軸は不要');
    } else if (type === 'unknown') {
      assert.equal(count(xml, '<c:axId'), 0);
    } else {
      assert.ok(count(xml, '<c:axId') >= 2, `${type}: axId が必要`);
    }
  }
});

test('renderChart: 棒・縦棒は barChart + barDir + catAx/valAx を出す', () => {
  for (const type of ['bar', 'column'] as const) {
    const xml = renderChart({ type, title: null, series: [] });
    assert.match(xml, /<c:barChart>/);
    assert.ok(xml.includes(`<c:barDir val="${type === 'bar' ? 'bar' : 'col'}"/>`));
    assert.match(xml, /<c:catAx>/);
    assert.match(xml, /<c:valAx>/);
    assert.equal(count(xml, '<c:axId'), 4); // chart 内 2 + 軸 2
  }
});

test('renderChart: 折れ線は lineChart/grouping=standard + catAx/valAx を出す', () => {
  const xml = renderChart({ type: 'line', title: null, series: [] });
  assert.match(xml, /<c:lineChart>/);
  assert.match(xml, /<c:grouping val="standard"\/>/);
  assert.match(xml, /<c:catAx>/);
  assert.match(xml, /<c:valAx>/);
  assert.equal(count(xml, '<c:axId'), 4);
});

test('renderChart: 面グラフは areaChart/grouping=standard + catAx/valAx を出す', () => {
  const xml = renderChart({ type: 'area', title: null, series: [] });
  assert.match(xml, /<c:areaChart>/);
  assert.match(xml, /<c:grouping val="standard"\/>/);
  assert.match(xml, /<c:catAx>/);
  assert.match(xml, /<c:valAx>/);
  assert.equal(count(xml, '<c:axId'), 4);
});

test('renderChart: 円グラフは pieChart + varyColors=1 で軸を出さない', () => {
  const xml = renderChart({ type: 'pie', title: null, series: [] });
  assert.match(xml, /<c:pieChart>/);
  assert.match(xml, /<c:varyColors val="1"\/>/);
  assert.doesNotMatch(xml, /<c:catAx>/);
  assert.doesNotMatch(xml, /<c:valAx>/);
  assert.equal(count(xml, '<c:axId'), 0);
});

test('renderChart: 散布図は scatterChart + scatterStyle + valAx 2 本を出す', () => {
  const xml = renderChart({ type: 'scatter', title: null, series: [] });
  assert.match(xml, /<c:scatterChart>/);
  assert.match(xml, /<c:scatterStyle val="lineMarker"\/>/);
  assert.doesNotMatch(xml, /<c:catAx>/);
  assert.equal(count(xml, '<c:valAx>'), 2);
  assert.equal(count(xml, '<c:axId'), 4);
});

test('renderChart: 各系列に idx と order が 0 始まりで付く', () => {
  for (const type of ALL_TYPES) {
    const def = sampleDefinition(type);
    const xml = renderChart(def);
    assert.equal(count(xml, '<c:ser>'), 2, type);
    assert.equal(count(xml, '<c:idx val='), 2, type);
    assert.equal(count(xml, '<c:order val='), 2, type);
    assert.ok(xml.includes('<c:idx val="0"/><c:order val="0"/>'), type);
    assert.ok(xml.includes('<c:idx val="1"/><c:order val="1"/>'), type);
  }
});

test('renderChart: 散布図は xVal/yVal、その他は cat/val を使う', () => {
  const scatter = renderChart(sampleDefinition('scatter'));
  assert.match(scatter, /<c:xVal>/);
  assert.match(scatter, /<c:yVal>/);
  assert.doesNotMatch(scatter, /<c:cat>/);
  assert.doesNotMatch(scatter, /<c:val>/);

  for (const type of ['bar', 'column', 'line', 'pie', 'area'] as const) {
    const xml = renderChart(sampleDefinition(type));
    assert.match(xml, /<c:cat>/, type);
    assert.match(xml, /<c:val>/, type);
    assert.doesNotMatch(xml, /<c:xVal>/, type);
    assert.doesNotMatch(xml, /<c:yVal>/, type);
  }
});

test('renderChart: タイトルの XML 特殊文字をエスケープして復元できる', () => {
  const def: ChartDefinition = { type: 'pie', title: 'A & B <比較> "x"', series: [] };
  assert.deepEqual(parseChart(renderChart(def)), def);
});
