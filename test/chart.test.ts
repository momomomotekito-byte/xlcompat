import { test } from 'node:test';
import assert from 'node:assert/strict';

import { parseChart, renderChart, seriesFromRange } from '../src/chart.ts';
import type { ChartDefinition } from '../src/chart.ts';

const NS =
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
  + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';

/** chartSpace > chart で包んだ最小の chart XML。 */
function xml(inner: string): string {
  return `<?xml version="1.0" encoding="UTF-8"?><c:chartSpace ${NS}><c:chart>${inner}</c:chart></c:chartSpace>`;
}

/** 最小の <c:ser>。null の参照は要素自体を省略する。 */
function serXml(name: string | null, cat: string | null, val: string | null): string {
  let s = '<c:ser><c:idx val="0"/><c:order val="0"/>';
  if (name !== null) s += `<c:tx><c:strRef><c:f>${name}</c:f></c:strRef></c:tx>`;
  if (cat !== null) s += `<c:cat><c:strRef><c:f>${cat}</c:f></c:strRef></c:cat>`;
  if (val !== null) s += `<c:val><c:numRef><c:f>${val}</c:f></c:numRef></c:val>`;
  s += '</c:ser>';
  return s;
}

test('parseChart: 縦棒グラフのタイトルと系列を読む', () => {
  const text = xml(
    '<c:title><c:tx><c:rich><a:p><a:r><a:t>売上高</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    + '<c:plotArea><c:barChart><c:barDir val="col"/>'
    + serXml('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4')
    + '</c:barChart></c:plotArea>',
  );

  assert.deepEqual(parseChart(text), {
    type: 'column',
    title: '売上高',
    series: [
      {
        nameRef: 'Sheet1!$B$1',
        categoryRef: 'Sheet1!$A$2:$A$4',
        valueRef: 'Sheet1!$B$2:$B$4',
      },
    ],
  });
});

test('parseChart: barDir により bar と column を区別する', () => {
  const bar = (dir: string | null): string =>
    xml(`<c:plotArea><c:barChart>${dir === null ? '' : `<c:barDir val="${dir}"/>`}</c:barChart></c:plotArea>`);

  assert.equal(parseChart(bar('bar')).type, 'bar');
  assert.equal(parseChart(bar('col')).type, 'column');
  // barDir がない場合は縦棒 (column) とみなす
  assert.equal(parseChart(bar(null)).type, 'column');
});

test('parseChart: 各グラフ要素を種類に変換する', () => {
  const cases: Array<[string, string]> = [
    ['lineChart', 'line'],
    ['pieChart', 'pie'],
    ['scatterChart', 'scatter'],
    ['areaChart', 'area'],
    // 未対応の種類は unknown
    ['bubbleChart', 'unknown'],
    ['radarChart', 'unknown'],
  ];
  for (const [tag, expected] of cases) {
    const text = xml(`<c:plotArea><c:${tag}></c:${tag}></c:plotArea>`);
    assert.equal(parseChart(text).type, expected, tag);
  }
  // グラフ要素そのものがない場合も unknown
  assert.equal(parseChart(xml('<c:plotArea></c:plotArea>')).type, 'unknown');
});

test('parseChart: 複数系列と参照の欠損を読む', () => {
  const text = xml(
    '<c:plotArea><c:lineChart>'
    + serXml('S1!$B$1', 'S1!$A$2:$A$5', 'S1!$B$2:$B$5')
    + serXml(null, null, 'S1!$C$2:$C$5')
    + '</c:lineChart></c:plotArea>',
  );

  const def = parseChart(text);
  assert.equal(def.type, 'line');
  assert.equal(def.title, null);
  assert.equal(def.series.length, 2);
  assert.deepEqual(def.series[0], {
    nameRef: 'S1!$B$1',
    categoryRef: 'S1!$A$2:$A$5',
    valueRef: 'S1!$B$2:$B$5',
  });
  assert.deepEqual(def.series[1], {
    nameRef: null,
    categoryRef: null,
    valueRef: 'S1!$C$2:$C$5',
  });
});

test('parseChart: タイトルが複数のテキストランでも連結する', () => {
  const text = xml(
    '<c:title><c:tx><c:rich><a:p>'
    + '<a:r><a:t>売上</a:t></a:r><a:r><a:t>高 (2026)</a:t></a:r>'
    + '</a:p></c:rich></c:tx></c:title><c:plotArea><c:pieChart/></c:plotArea>',
  );
  assert.equal(parseChart(text).title, '売上高 (2026)');
});

test('parseChart: 散布図は xVal/yVal も読み取る', () => {
  const text = xml(
    '<c:plotArea><c:scatterChart><c:ser>'
    + '<c:tx><c:strRef><c:f>S!$B$1</c:f></c:strRef></c:tx>'
    + '<c:xVal><c:numRef><c:f>S!$A$2:$A$6</c:f></c:numRef></c:xVal>'
    + '<c:yVal><c:numRef><c:f>S!$B$2:$B$6</c:f></c:numRef></c:yVal>'
    + '</c:ser></c:scatterChart></c:plotArea>',
  );

  assert.deepEqual(parseChart(text).series, [
    { nameRef: 'S!$B$1', categoryRef: 'S!$A$2:$A$6', valueRef: 'S!$B$2:$B$6' },
  ]);
});

const DEFINITIONS: ChartDefinition[] = [
  {
    type: 'column',
    title: '売上',
    series: [
      { nameRef: 'S!$B$1', categoryRef: 'S!$A$2:$A$4', valueRef: 'S!$B$2:$B$4' },
      { nameRef: 'S!$C$1', categoryRef: 'S!$A$2:$A$4', valueRef: 'S!$C$2:$C$4' },
    ],
  },
  { type: 'bar', title: null, series: [{ nameRef: null, categoryRef: null, valueRef: 'S!$B$2' }] },
  {
    type: 'line',
    title: '推移',
    series: [{ nameRef: null, categoryRef: 'S!$A$1:$A$3', valueRef: 'S!$B$1:$B$3' }],
  },
  { type: 'pie', title: '構成比', series: [{ nameRef: 'S!$B$1', categoryRef: 'S!$A$2:$A$5', valueRef: 'S!$B$2:$B$5' }] },
  {
    type: 'scatter',
    title: '相関',
    series: [{ nameRef: 'S!$B$1', categoryRef: 'S!$A$2:$A$6', valueRef: 'S!$B$2:$B$6' }],
  },
  { type: 'area', title: null, series: [] },
  { type: 'unknown', title: 'その他', series: [{ nameRef: 'S!$B$1', categoryRef: null, valueRef: 'S!$B$2' }] },
];

test('renderChart: 全種類で parseChart が元の定義を復元する', () => {
  for (const def of DEFINITIONS) {
    assert.deepEqual(parseChart(renderChart(def)), def, def.type);
  }
});

test('renderChart: タイトルなし・複数系列・参照なしを保持する', () => {
  const def: ChartDefinition = {
    type: 'column',
    title: null,
    series: [
      { nameRef: null, categoryRef: null, valueRef: 'S!$B$2' },
      { nameRef: 'S!$B$1', categoryRef: 'S!$A$2:$A$4', valueRef: null },
    ],
  };
  assert.deepEqual(parseChart(renderChart(def)), def);
});

test('renderChart: タイトルの XML 特殊文字をエスケープする', () => {
  const def: ChartDefinition = { type: 'line', title: 'A & B <比較> "x"', series: [] };
  assert.deepEqual(parseChart(renderChart(def)), def);
});

test('seriesFromRange: シート名と絶対参照を結合する', () => {
  assert.deepEqual(seriesFromRange('Sheet1', '$B$1', '$A$2:$A$10', '$B$2:$B$10'), {
    nameRef: 'Sheet1!$B$1',
    categoryRef: 'Sheet1!$A$2:$A$10',
    valueRef: 'Sheet1!$B$2:$B$10',
  });
});

test('seriesFromRange: 特殊文字を含むシート名はクォートする', () => {
  assert.equal(seriesFromRange('My Sheet', '$B$1', '$A$2', '$B$2').nameRef, "'My Sheet'!$B$1");
  assert.equal(seriesFromRange("Bob's", '$B$1', '$A$2', '$B$2').nameRef, "'Bob''s'!$B$1");
  assert.equal(seriesFromRange('売上', '$B$1', '$A$2', '$B$2').nameRef, '売上!$B$1');
});

test('seriesFromRange: 空の参照は null になる', () => {
  assert.deepEqual(seriesFromRange('Sheet1', '', '', ''), {
    nameRef: null,
    categoryRef: null,
    valueRef: null,
  });
});
