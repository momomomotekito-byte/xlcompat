import { test } from 'node:test';
import assert from 'node:assert/strict';

import { Workbook } from '../src/workbook.ts';
import { readXlsxBuffer, readZip } from '../src/xlsx.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';
import type { ChartDefinition } from '../src/chart.ts';

/** 最小の 1x1 PNG (透明 1 ピクセル)。 */
const PNG_1X1 = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
);

const ANCHOR = { fromCol: 1, fromRow: 2, toCol: 3, toRow: 5 };

function partText(zip: Map<string, Buffer>, name: string): string {
  const buf = zip.get(name);
  assert.ok(buf, `パーツ ${name} がありません`);
  return buf.toString('utf8');
}

/** 意味のある VBA プロジェクト風のバイト列 (実体は任意バイナリでよい)。 */
const VBA_PROJECT = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0x00, 0x01, 0x02, 0xff]);

test('図形を追加すると drawing に xdr:sp とテキストが書かれる', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addShape({
    text: 'こんにちは <&>',
    anchor: { fromCol: 0, fromRow: 0, toCol: 4, toRow: 3 },
    fillColor: '#ffcc00',
    lineColor: '0000FF',
  });

  const zip = readZip(writeXlsxBuffer(wb));
  const drawing = partText(zip, 'xl/drawings/drawing1.xml');

  assert.match(drawing, /<xdr:sp macro="" textlink="">/);
  assert.match(drawing, /<xdr:nvSpPr>/);
  assert.match(drawing, /<xdr:spPr>/);
  assert.match(drawing, /<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom>/);
  assert.match(drawing, /<a:solidFill><a:srgbClr val="FFCC00"\/><\/a:solidFill>/);
  assert.match(drawing, /<a:srgbClr val="0000FF"\/>/);
  assert.match(drawing, /<xdr:txBody>/);
  assert.match(drawing, /<a:t>こんにちは &lt;&amp;&gt;<\/a:t>/);

  // アンカーが反映される
  assert.match(
    drawing,
    /<xdr:from><xdr:col>0<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>0<\/xdr:row>/,
  );
  assert.match(
    drawing,
    /<xdr:to><xdr:col>4<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>3<\/xdr:row>/,
  );

  // 図形はリレーションを持たない
  assert.equal(drawing.includes('r:id='), false);

  // シートは drawing1 を参照し、Content_Types の Override は 1 つだけ
  assert.match(partText(zip, 'xl/worksheets/sheet1.xml'), /<drawing r:id="rId1"\/>/);
  const types = partText(zip, '[Content_Types].xml');
  assert.equal(types.match(/PartName="\/xl\/drawings\/drawing1\.xml"/g)?.length, 1);
});

test('画像・グラフ・図形を同一シートに書いても drawing は 1 つ', () => {
  const chart: ChartDefinition = {
    type: 'column',
    title: '売上',
    series: [
      {
        nameRef: 'Sheet1!$B$1',
        categoryRef: 'Sheet1!$A$2:$A$4',
        valueRef: 'Sheet1!$B$2:$B$4',
      },
    ],
  };
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addChart(chart);
  wb.addImage({ data: PNG_1X1, extension: 'png', anchor: ANCHOR });
  wb.addShape({ text: '図形', anchor: ANCHOR });

  const zip = readZip(writeXlsxBuffer(wb));
  const drawingNames = [...zip.keys()].filter(
    (name) => /^xl\/drawings\/drawing\d+\.xml$/.test(name),
  );
  assert.deepEqual(drawingNames, ['xl/drawings/drawing1.xml']);

  const drawing = partText(zip, 'xl/drawings/drawing1.xml');
  assert.match(drawing, /<xdr:graphicFrame/);
  assert.match(drawing, /<xdr:pic>/);
  assert.match(drawing, /<xdr:sp /);
  assert.match(drawing, /<a:blip r:embed="rId2"\/>/);

  // シート -> drawing の参照は 1 つだけ
  const sheetRels = partText(zip, 'xl/worksheets/_rels/sheet1.xml.rels');
  assert.equal(sheetRels.match(/\/drawing"/g)?.length, 1);
  const types = partText(zip, '[Content_Types].xml');
  assert.equal(types.match(/PartName="\/xl\/drawings\/drawing\d+\.xml"/g)?.length, 1);
});

test('別シートの図形は別の drawing に振り分ける', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addSheet('Sheet2').set('A1', 2);
  wb.addShape({ text: 'one', anchor: ANCHOR, sheet: 'Sheet2' });
  wb.addShape({ text: 'two', anchor: ANCHOR });

  const zip = readZip(writeXlsxBuffer(wb));
  assert.match(partText(zip, 'xl/worksheets/_rels/sheet1.xml.rels'), /drawing1\.xml/);
  assert.match(partText(zip, 'xl/worksheets/_rels/sheet2.xml.rels'), /drawing2\.xml/);
  assert.match(partText(zip, 'xl/drawings/drawing1.xml'), /<a:t>two<\/a:t>/);
  assert.match(partText(zip, 'xl/drawings/drawing2.xml'), /<a:t>one<\/a:t>/);
});

test('vbaProject を設定すると .xlsm として書き出され、読み戻せる', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 42);
  wb.setVbaProject(VBA_PROJECT);

  const buf = writeXlsxBuffer(wb);
  const zip = readZip(buf);

  // パーツがそのまま入る
  assert.deepEqual(zip.get('xl/vbaProject.bin'), VBA_PROJECT);

  // ワークブックの Override がマクロ有効になる
  const types = partText(zip, '[Content_Types].xml');
  assert.match(
    types,
    /PartName="\/xl\/workbook\.xml" ContentType="application\/vnd\.ms-excel\.sheet\.macroEnabled\.main\+xml"/,
  );
  assert.match(types, /PartName="\/xl\/vbaProject\.bin"/);

  // workbook のリレーションから vbaProject を指す
  assert.match(
    partText(zip, 'xl/_rels/workbook.xml.rels'),
    /Type="[^"]*\/vbaProject" Target="vbaProject\.bin"/,
  );

  // 読み戻すと VBA プロジェクトが一致する
  const read = readXlsxBuffer(buf);
  assert.ok(read.vbaProject);
  assert.deepEqual(read.vbaProject, VBA_PROJECT);
  assert.deepEqual(read.workbook.vbaProject, VBA_PROJECT);
  assert.equal(read.sheet.get('A1'), 42);
});

test('vbaProject が無ければパーツを生成せず xlsx のまま', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);

  const zip = readZip(writeXlsxBuffer(wb));
  assert.equal(zip.has('xl/vbaProject.bin'), false);

  const types = partText(zip, '[Content_Types].xml');
  assert.match(
    types,
    /PartName="\/xl\/workbook\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.sheet\.main\+xml"/,
  );
  assert.doesNotMatch(types, /macroEnabled/);
  assert.doesNotMatch(partText(zip, 'xl/_rels/workbook.xml.rels'), /vbaProject/);
});

test('Workbook.addShape / setVbaProject は入力を検証し、コピーを返す', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1');

  assert.throws(
    () => wb.addShape({ text: 'x', anchor: { fromCol: 3, fromRow: 0, toCol: 1, toRow: 0 } }),
    /Invalid shape anchor/,
  );
  assert.throws(
    () => wb.addShape({ text: 'x', anchor: ANCHOR, fillColor: 'red' }),
    /Invalid shape fill color/,
  );
  assert.throws(() => wb.setVbaProject(Buffer.alloc(0)), /non-empty/);

  wb.addShape({ text: 'x', anchor: ANCHOR, fillColor: 'aabbcc' });
  const shapes = wb.shapes;
  assert.equal(shapes.length, 1);
  assert.equal(shapes[0]!.fillColor, 'AABBCC');
  shapes[0]!.anchor.fromCol = 99;
  assert.equal(wb.shapes[0]!.anchor.fromCol, ANCHOR.fromCol);

  wb.setVbaProject(VBA_PROJECT);
  const vba = wb.vbaProject;
  assert.ok(vba);
  vba[0] = 0;
  assert.deepEqual(wb.vbaProject, VBA_PROJECT);

  wb.setVbaProject(undefined);
  assert.equal(wb.vbaProject, undefined);
});
