import { test } from 'node:test';
import assert from 'node:assert/strict';

import { Workbook } from '../src/workbook.ts';
import { readZip } from '../src/xlsx.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';
import { parseChart } from '../src/chart.ts';
import type { ChartDefinition } from '../src/chart.ts';
import { parsePivotTable } from '../src/pivot.ts';
import type { PivotDefinition } from '../src/pivot.ts';

/** 書き出した ZIP から指定パーツを文字列で取り出す。 */
function partText(zip: Map<string, Buffer>, name: string): string {
  const buf = zip.get(name);
  assert.ok(buf, `パーツ ${name} がありません`);
  return buf.toString('utf8');
}

const CHART: ChartDefinition = {
  type: 'column',
  title: '売上 & 利益 <2026>',
  series: [
    {
      nameRef: 'Sheet1!$B$1',
      categoryRef: 'Sheet1!$A$2:$A$4',
      valueRef: 'Sheet1!$B$2:$B$4',
    },
    {
      nameRef: 'Sheet1!$C$1',
      categoryRef: 'Sheet1!$A$2:$A$4',
      valueRef: 'Sheet1!$C$2:$C$4',
    },
  ],
};

const PIVOT: PivotDefinition = {
  fields: [
    { sourceIndex: 0, name: '地域', area: 'row' },
    { sourceIndex: 1, name: '商品', area: 'column' },
    { sourceIndex: 2, name: '売上', area: 'data', function: 'sum' },
  ],
};

test('グラフのラウンドトリップ (chart XML -> parseChart)', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addChart(CHART);

  const zip = readZip(writeXlsxBuffer(wb));
  const def = parseChart(partText(zip, 'xl/charts/chart1.xml'));
  assert.deepEqual(def, CHART);
});

test('ピボットのラウンドトリップ (pivotTable XML -> parsePivotTable)', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addPivot(PIVOT);

  const zip = readZip(writeXlsxBuffer(wb));
  const def = parsePivotTable(partText(zip, 'xl/pivotTables/pivotTable1.xml'));
  assert.ok(def);
  assert.deepEqual(def, PIVOT);
});

test('page / hidden を含むピボット定義のラウンドトリップ', () => {
  const def: PivotDefinition = {
    fields: [
      { sourceIndex: 0, name: '地域', area: 'row' },
      { sourceIndex: 1, name: '商品', area: 'column' },
      { sourceIndex: 2, name: '年度', area: 'page' },
      { sourceIndex: 3, name: '売上', area: 'data', function: 'average' },
      { sourceIndex: 4, name: '備考', area: 'hidden' },
    ],
  };
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addPivot(def);

  const zip = readZip(writeXlsxBuffer(wb));
  const parsed = parsePivotTable(partText(zip, 'xl/pivotTables/pivotTable1.xml'));
  assert.ok(parsed);
  assert.deepEqual(parsed, def);
});

test('グラフ関連のパーツと参照関係を生成する', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addChart(CHART);

  const zip = readZip(writeXlsxBuffer(wb));

  // chart / drawing / drawing rels / sheet rels
  assert.ok(zip.has('xl/charts/chart1.xml'));
  assert.ok(zip.has('xl/drawings/drawing1.xml'));
  assert.ok(zip.has('xl/drawings/_rels/drawing1.xml.rels'));
  assert.ok(zip.has('xl/worksheets/_rels/sheet1.xml.rels'));

  // sheet に drawing 参照
  assert.match(partText(zip, 'xl/worksheets/sheet1.xml'), /<drawing r:id="rId1"\/>/);
  assert.match(
    partText(zip, 'xl/worksheets/_rels/sheet1.xml.rels'),
    /Target="\.\.\/drawings\/drawing1\.xml"/,
  );
  assert.match(
    partText(zip, 'xl/drawings/_rels/drawing1.xml.rels'),
    /Target="\.\.\/charts\/chart1\.xml"/,
  );

  // [Content_Types].xml に chart と drawing の Override
  const types = partText(zip, '[Content_Types].xml');
  assert.match(types, /PartName="\/xl\/charts\/chart1\.xml"/);
  assert.match(types, /PartName="\/xl\/drawings\/drawing1\.xml"/);
});

test('複数グラフは chartN.xml と drawing の rIdN を分けて生成する', () => {
  const second: ChartDefinition = {
    type: 'line',
    title: null,
    series: [{ nameRef: null, categoryRef: null, valueRef: 'Sheet1!$D$2:$D$10' }],
  };
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addChart(CHART);
  wb.addChart(second);

  const zip = readZip(writeXlsxBuffer(wb));
  assert.ok(zip.has('xl/charts/chart2.xml'));
  assert.deepEqual(parseChart(partText(zip, 'xl/charts/chart2.xml')), second);
  assert.match(partText(zip, 'xl/drawings/drawing1.xml'), /r:id="rId2"/);
  assert.match(
    partText(zip, 'xl/drawings/_rels/drawing1.xml.rels'),
    /Id="rId2"[^>]*Target="\.\.\/charts\/chart2\.xml"/,
  );
});

test('ピボット関連のパーツと参照関係を生成する', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addPivot(PIVOT);

  const zip = readZip(writeXlsxBuffer(wb));
  assert.ok(zip.has('xl/pivotTables/pivotTable1.xml'));
  assert.ok(zip.has('xl/pivotCache/pivotCacheDefinition1.xml'));
  assert.ok(zip.has('xl/pivotCache/pivotCacheRecords1.xml'));

  // workbook.xml.rels にピボットキャッシュ定義
  assert.match(
    partText(zip, 'xl/_rels/workbook.xml.rels'),
    /Type="[^"]*\/pivotCacheDefinition" Target="pivotCache\/pivotCacheDefinition1\.xml"/,
  );

  // [Content_Types].xml に 3 種の Override
  const types = partText(zip, '[Content_Types].xml');
  assert.match(types, /PartName="\/xl\/pivotTables\/pivotTable1\.xml"/);
  assert.match(types, /PartName="\/xl\/pivotCache\/pivotCacheDefinition1\.xml"/);
  assert.match(types, /PartName="\/xl\/pivotCache\/pivotCacheRecords1\.xml"/);

  // キャッシュ定義は XML として読める
  assert.match(
    partText(zip, 'xl/pivotCache/pivotCacheDefinition1.xml'),
    /<pivotCacheDefinition[^>]*recordCount="0"/,
  );
});

test('グラフもピボットも無ければ関連パーツを生成しない', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);

  const zip = readZip(writeXlsxBuffer(wb));
  assert.equal(zip.has('xl/charts/chart1.xml'), false);
  assert.equal(zip.has('xl/drawings/drawing1.xml'), false);
  assert.equal(zip.has('xl/worksheets/_rels/sheet1.xml.rels'), false);
  assert.equal(zip.has('xl/pivotTables/pivotTable1.xml'), false);
  assert.doesNotMatch(partText(zip, '[Content_Types].xml'), /charts|pivotCache/);
});

test('グラフ・ピボット・セルを同時に書き出せる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Data');
  sheet.set('A1', '地域');
  sheet.set('B1', '売上');
  sheet.set('A2', '東');
  sheet.set('B2', 100);
  sheet.set('A3', '西');
  sheet.set('B3', 200);
  wb.addChart(CHART);
  wb.addPivot(PIVOT);

  const zip = readZip(writeXlsxBuffer(wb));
  assert.deepEqual(parseChart(partText(zip, 'xl/charts/chart1.xml')), CHART);
  assert.deepEqual(parsePivotTable(partText(zip, 'xl/pivotTables/pivotTable1.xml')), PIVOT);

  // sharedStrings にセルの文字列が入っている
  assert.match(partText(zip, 'xl/sharedStrings.xml'), /地域/);
});
