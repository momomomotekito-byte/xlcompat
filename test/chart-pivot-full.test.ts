import { test } from 'node:test';
import assert from 'node:assert/strict';

import { parseChart, renderChart } from '../src/chart.ts';
import type { ChartDefinition, ChartLegendPosition } from '../src/chart.ts';
import { computePivot, parsePivotTable } from '../src/pivot.ts';
import type { PivotAggregate, PivotDefinition } from '../src/pivot.ts';
import { XlError } from '../src/value.ts';
import type { ExcelValue } from '../src/value.ts';

// ---------------------------------------------------------------------------
// グラフ: legend / axisTitles / dataLabels / style
// ---------------------------------------------------------------------------

function chartDef(overrides: Partial<ChartDefinition> = {}): ChartDefinition {
  return {
    type: 'column',
    title: 'サンプル',
    series: [
      { nameRef: 'S!$B$1', categoryRef: 'S!$A$2:$A$4', valueRef: 'S!$B$2:$B$4' },
      { nameRef: null, categoryRef: null, valueRef: 'S!$C$2:$C$4' },
    ],
    ...overrides,
  };
}

test('chart: legend の各位置をラウンドトリップする', () => {
  const positions: ChartLegendPosition[] = ['right', 'bottom', 'top', 'left'];
  for (const type of ['column', 'line', 'pie', 'scatter', 'area'] as const) {
    for (const legend of positions) {
      const def = chartDef({ type, legend });
      assert.deepEqual(parseChart(renderChart(def)), def, `${type}/${legend}`);
    }
  }
});

test('chart: legend="none" は凡例要素を出さず、解析結果にも legend を持たない', () => {
  const def = chartDef({ legend: 'none' });
  const xml = renderChart(def);
  assert.doesNotMatch(xml, /<c:legend>/);
  const parsed = parseChart(xml);
  assert.equal(parsed.legend, undefined);
  assert.deepEqual(parsed, chartDef());
});

test('chart: axisTitles をラウンドトリップする (棒・折れ線)', () => {
  for (const type of ['column', 'bar', 'line', 'area'] as const) {
    const def = chartDef({
      type,
      axisTitles: { category: '月', value: '売上高' },
    });
    assert.deepEqual(parseChart(renderChart(def)), def, type);
  }
});

test('chart: axisTitles は片方だけでもラウンドトリップする', () => {
  const categoryOnly = chartDef({ axisTitles: { category: '項目' } });
  assert.deepEqual(parseChart(renderChart(categoryOnly)), categoryOnly);

  const valueOnly = chartDef({ type: 'line', axisTitles: { value: '金額' } });
  assert.deepEqual(parseChart(renderChart(valueOnly)), valueOnly);
});

test('chart: 散布図は 2 本の valAx タイトルを項目軸・値軸としてラウンドトリップする', () => {
  const def = chartDef({
    type: 'scatter',
    axisTitles: { category: 'X 値', value: 'Y 値' },
  });
  assert.deepEqual(parseChart(renderChart(def)), def);
});

test('chart: dataLabels=true を各グラフ種類でラウンドトリップする', () => {
  for (const type of ['bar', 'column', 'line', 'pie', 'scatter', 'area'] as const) {
    const def = chartDef({ type, dataLabels: true });
    const xml = renderChart(def);
    assert.match(xml, /<c:dLbls\/>/, type);
    assert.deepEqual(parseChart(renderChart(def)), def, type);
  }
});

test('chart: style をラウンドトリップする (0 も含む)', () => {
  for (const style of [0, 7, 42]) {
    const def = chartDef({ style });
    const xml = renderChart(def);
    assert.ok(xml.includes(`<c:style val="${style}"/>`), String(style));
    assert.deepEqual(parseChart(xml), def, String(style));
  }
});

test('chart: legend/axisTitles/dataLabels/style を同時に保持する', () => {
  const def = chartDef({
    type: 'column',
    legend: 'left',
    axisTitles: { category: '月', value: '金額' },
    dataLabels: true,
    style: 7,
  });
  assert.deepEqual(parseChart(renderChart(def)), def);
});

test('chart: 外部 XML の legendPos / 軸タイトル / dLbls / style を読む', () => {
  const xml =
    '<?xml version="1.0" encoding="UTF-8"?>'
    + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    + '<c:style val="42"/><c:chart>'
    + '<c:title><c:tx><c:rich><a:p><a:r><a:t>メイン</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    + '<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
    + '<c:ser><c:tx><c:strRef><c:f>S!$B$1</c:f></c:strRef></c:tx>'
    + '<c:cat><c:strRef><c:f>S!$A$2:$A$4</c:f></c:strRef></c:cat>'
    + '<c:val><c:numRef><c:f>S!$B$2:$B$4</c:f></c:numRef></c:val></c:ser>'
    + '<c:dLbls><c:showVal val="1"/></c:dLbls></c:barChart>'
    + '<c:catAx><c:axId val="1"/><c:axPos val="b"/>'
    + '<c:title><c:tx><c:rich><a:p><a:r><a:t>月</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    + '</c:catAx>'
    + '<c:valAx><c:axId val="2"/><c:axPos val="l"/>'
    + '<c:title><c:tx><c:rich><a:p><a:r><a:t>売上</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    + '</c:valAx></c:plotArea>'
    + '<c:legend><c:legendPos val="b"/></c:legend>'
    + '</c:chart></c:chartSpace>';

  const def = parseChart(xml);
  assert.equal(def.type, 'column');
  assert.equal(def.title, 'メイン');
  assert.equal(def.legend, 'bottom');
  assert.deepEqual(def.axisTitles, { category: '月', value: '売上' });
  assert.equal(def.dataLabels, true);
  assert.equal(def.style, 42);
  assert.equal(def.series.length, 1);
});

test('chart: 新しい要素が無い XML は従来どおりのキーだけを返す (後方互換)', () => {
  const xml =
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>'
    + '<c:plotArea><c:pieChart/></c:plotArea></c:chart></c:chartSpace>';
  const def = parseChart(xml);
  assert.deepEqual(def, { type: 'pie', title: null, series: [] });
  assert.equal('legend' in def, false);
  assert.equal('axisTitles' in def, false);
  assert.equal('dataLabels' in def, false);
  assert.equal('style' in def, false);
});

// ---------------------------------------------------------------------------
// ピボット: ソート / ページフィルタ / 集計関数 / パース
// ---------------------------------------------------------------------------

const SALES: ExcelValue[][] = [
  ['地域', '商品', '担当', '売上', '備考'],
  ['東', 'A', '佐藤', 100, ''],
  ['東', 'B', '鈴木', 200, 'x'],
  ['西', 'A', '佐藤', 150, null],
  ['西', 'B', '鈴木', 50, 'y'],
  ['東', 'A', '田中', 20, 'z'],
];

function salesDef(overrides: Partial<PivotDefinition['fields'][number]>[] = []): PivotDefinition {
  const base = [
    { sourceIndex: 0, name: '地域', area: 'row' as const },
    { sourceIndex: 1, name: '商品', area: 'column' as const },
    { sourceIndex: 3, name: '売上', area: 'data' as const, function: 'sum' as const },
  ];
  return { fields: base.map((f, i) => ({ ...f, ...(overrides[i] ?? {}) })) };
}

test('pivot: 行フィールドの降順ソート', () => {
  const result = computePivot(SALES, salesDef([{ sort: 'desc' }]));
  assert.deepEqual(result.header, ['地域', 'A', 'B']);
  assert.deepEqual(result.rows, [
    ['西', 150, 50],
    ['東', 120, 200],
  ]);
});

test('pivot: 列フィールドの降順ソートは見出しと値の順を入れ替える', () => {
  const result = computePivot(SALES, salesDef([{}, { sort: 'desc' }]));
  assert.deepEqual(result.header, ['地域', 'B', 'A']);
  assert.deepEqual(result.rows, [
    ['東', 200, 120],
    ['西', 50, 150],
  ]);
});

test('pivot: 複数フィールドのソートはフィールド順に優先する', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row', sort: 'asc' },
      { sourceIndex: 1, name: '商品', area: 'row', sort: 'desc' },
      { sourceIndex: 3, name: '売上', area: 'data', function: 'sum' },
    ],
  };
  const result = computePivot(SALES, def);
  assert.deepEqual(result.rows, [
    ['東', 'B', 200],
    ['東', 'A', 120],
    ['西', 'B', 50],
    ['西', 'A', 150],
  ]);
});

test('pivot: pageSelections で page フィールドの選択値に絞る', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row' },
      { sourceIndex: 1, name: '商品', area: 'page' },
      { sourceIndex: 3, name: '売上', area: 'data', function: 'sum' },
    ],
  };
  const result = computePivot(SALES, def, { pageSelections: { 商品: 'A' } });
  assert.deepEqual(result.header, ['地域', '売上']);
  assert.deepEqual(result.rows, [
    ['東', 120],
    ['西', 150],
  ]);
});

test('pivot: pageSelections が一致しなければ行は空になる', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row' },
      { sourceIndex: 1, name: '商品', area: 'page' },
      { sourceIndex: 3, name: '売上', area: 'data', function: 'sum' },
    ],
  };
  const result = computePivot(SALES, def, { pageSelections: { 商品: 'Z' } });
  assert.deepEqual(result.header, ['地域', '売上']);
  assert.deepEqual(result.rows, []);
});

test('pivot: counta は空文字列も数え、count は数えない', () => {
  const def = (fn: PivotAggregate): PivotDefinition => ({
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row' },
      { sourceIndex: 4, name: '備考', area: 'data', function: fn },
    ],
  });
  assert.deepEqual(computePivot(SALES, def('count')).rows, [
    ['東', 2],
    ['西', 1],
  ]);
  assert.deepEqual(computePivot(SALES, def('counta')).rows, [
    ['東', 3],
    ['西', 1],
  ]);
});

test('pivot: stdev と var は標本 (n-1) で計算する', () => {
  const NUMS: ExcelValue[][] = [['x'], [1], [2], [3]];
  const def = (fn: PivotAggregate): PivotDefinition => ({
    fields: [{ sourceIndex: 0, name: 'x', area: 'data', function: fn }],
  });
  // [1,2,3] の標本分散 = 1、標本標準偏差 = 1
  assert.deepEqual(computePivot(NUMS, def('var')).rows, [[1]]);
  assert.deepEqual(computePivot(NUMS, def('stdev')).rows, [[1]]);
});

test('pivot: stdev / var は 2 件未満で #DIV/0!', () => {
  const ONE: ExcelValue[][] = [['x'], [5]];
  const def = (fn: PivotAggregate): PivotDefinition => ({
    fields: [{ sourceIndex: 0, name: 'x', area: 'data', function: fn }],
  });
  for (const fn of ['stdev', 'var'] as const) {
    const cell = computePivot(ONE, def(fn)).rows[0]![0];
    assert.ok(cell instanceof XlError, fn);
    assert.equal(cell.code, '#DIV/0!', fn);
  }
});

test('pivot: labelFilter は部分一致 (大文字小文字を無視) で項目を絞る', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row', labelFilter: '東' },
      { sourceIndex: 3, name: '売上', area: 'data', function: 'sum' },
    ],
  };
  const result = computePivot(SALES, def);
  assert.deepEqual(result.rows, [['東', 320]]);
});

test('pivot: showAll=false は行の空項目を隠す', () => {
  const BLANKS: ExcelValue[][] = [
    ['k', 'v'],
    ['', 1],
    ['A', 2],
    [null, 3],
  ];
  const base = (showAll?: boolean): PivotDefinition => ({
    fields: [
      { sourceIndex: 0, name: 'k', area: 'row', ...(showAll === undefined ? {} : { showAll }) },
      { sourceIndex: 1, name: 'v', area: 'data', function: 'sum' },
    ],
  });
  assert.deepEqual(computePivot(BLANKS, base()).rows, [
    ['', 1],
    ['A', 2],
    [null, 3],
  ]);
  assert.deepEqual(computePivot(BLANKS, base(true)).rows, [
    ['', 1],
    ['A', 2],
    [null, 3],
  ]);
  assert.deepEqual(computePivot(BLANKS, base(false)).rows, [['A', 2]]);
});

test('pivot: ソートと pageSelections と grandTotals を同時に使える', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row', sort: 'desc' },
      { sourceIndex: 1, name: '商品', area: 'page' },
      { sourceIndex: 3, name: '売上', area: 'data', function: 'sum' },
    ],
  };
  const result = computePivot(SALES, def, {
    pageSelections: { 商品: 'A' },
    grandTotals: true,
  });
  // 列フィールドが無いので合計列は付かず、合計行だけが付く。
  assert.deepEqual(result.header, ['地域', '売上']);
  assert.deepEqual(result.rows, [
    ['西', 150],
    ['東', 120],
    ['Total', 270],
  ]);
});

test('parsePivotTable: sortType / showAll / multipleItemSelectionAllowed / countA を読む', () => {
  const xml = `<pivotTableDefinition>
  <pivotFields count="3">
    <pivotField axis="axisRow" name="地域" sortType="descending" showAll="1"/>
    <pivotField axis="axisCol" name="商品" multipleItemSelectionAllowed="1"/>
    <pivotField dataField="1"/>
  </pivotFields>
  <rowFields count="1"><field x="0"/></rowFields>
  <colFields count="1"><field x="1"/></colFields>
  <dataFields count="1">
    <dataField name="売上件数" fld="2" subtotal="countA"/>
  </dataFields>
</pivotTableDefinition>`;

  const def = parsePivotTable(xml);
  assert.ok(def);
  assert.deepEqual(def.fields, [
    { sourceIndex: 0, name: '地域', area: 'row', sort: 'desc', showAll: true },
    { sourceIndex: 1, name: '商品', area: 'column', showAll: true },
    { sourceIndex: 2, name: '売上件数', area: 'data', function: 'counta' },
  ]);
});

test('parsePivotTable: ascending / stdDev / var を集計関数に反映する', () => {
  const xml = `<pivotTableDefinition>
  <pivotFields count="3">
    <pivotField axis="axisRow" name="地域" sortType="ascending"/>
    <pivotField dataField="1"/>
    <pivotField dataField="1"/>
  </pivotFields>
  <rowFields count="1"><field x="0"/></rowFields>
  <dataFields count="2">
    <dataField name="標準偏差" fld="1" subtotal="stdDev"/>
    <dataField name="分散" fld="1" subtotal="var"/>
  </dataFields>
</pivotTableDefinition>`;

  const def = parsePivotTable(xml);
  assert.ok(def);
  assert.deepEqual(def.fields, [
    { sourceIndex: 0, name: '地域', area: 'row', sort: 'asc' },
    { sourceIndex: 1, name: '標準偏差', area: 'data', function: 'stdev' },
    { sourceIndex: 1, name: '分散', area: 'data', function: 'var' },
  ]);
});

test('parsePivotTable: sortType が manual なら sort を持たない', () => {
  const xml = `<pivotTableDefinition>
  <pivotFields count="2">
    <pivotField axis="axisRow" name="地域" sortType="manual"/>
    <pivotField dataField="1"/>
  </pivotFields>
  <rowFields count="1"><field x="0"/></rowFields>
  <dataFields count="1"><dataField name="売上" fld="1" subtotal="sum"/></dataFields>
</pivotTableDefinition>`;

  const def = parsePivotTable(xml);
  assert.ok(def);
  assert.deepEqual(def.fields[0], { sourceIndex: 0, name: '地域', area: 'row' });
});
