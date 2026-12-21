import { test } from 'node:test';
import assert from 'node:assert/strict';

import { Workbook } from '../src/workbook.ts';
import { readZip } from '../src/xlsx.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';
import { parseChart } from '../src/chart.ts';
import type { ChartDefinition } from '../src/chart.ts';

/** 最小の 1x1 PNG (透明 1 ピクセル)。 */
const PNG_1X1 = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
);

const ANCHOR = { fromCol: 1, fromRow: 2, toCol: 3, toRow: 5 };

/** 書き出した ZIP から指定パーツを文字列で取り出す。 */
function partText(zip: Map<string, Buffer>, name: string): string {
  const buf = zip.get(name);
  assert.ok(buf, `パーツ ${name} がありません`);
  return buf.toString('utf8');
}

test('画像を埋め込むと media / drawing / リレーションが生成される', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addImage({ data: PNG_1X1, extension: 'png', anchor: ANCHOR });

  const zip = readZip(writeXlsxBuffer(wb));

  // media は元のバイト列そのまま
  const media = zip.get('xl/media/image1.png');
  assert.ok(media, 'xl/media/image1.png がありません');
  assert.deepEqual(media, PNG_1X1);

  // drawing の blip が画像のリレーションを参照する
  const drawing = partText(zip, 'xl/drawings/drawing1.xml');
  assert.match(drawing, /<xdr:twoCellAnchor>/);
  assert.match(drawing, /<xdr:from><xdr:col>1<\/xdr:col>[^<]*<xdr:colOff>0<\/xdr:colOff><xdr:row>2<\/xdr:row>/);
  assert.match(drawing, /<xdr:to><xdr:col>3<\/xdr:col>[^<]*<xdr:colOff>0<\/xdr:colOff><xdr:row>5<\/xdr:row>/);
  assert.match(drawing, /<xdr:pic>/);
  assert.match(drawing, /<a:blip r:embed="rId1"\/>/);

  // drawing の rels が media を指す
  assert.match(
    partText(zip, 'xl/drawings/_rels/drawing1.xml.rels'),
    /Id="rId1" Type="[^"]*\/image" Target="\.\.\/media\/image1\.png"/,
  );

  // シートから drawing への参照
  assert.match(partText(zip, 'xl/worksheets/sheet1.xml'), /<drawing r:id="rId1"\/>/);
  assert.match(
    partText(zip, 'xl/worksheets/_rels/sheet1.xml.rels'),
    /Id="rId1" Type="[^"]*\/drawing" Target="\.\.\/drawings\/drawing1\.xml"/,
  );

  // Content_Types: png の Default と drawing の Override
  const types = partText(zip, '[Content_Types].xml');
  assert.match(types, /<Default Extension="png" ContentType="image\/png"\/>/);
  assert.match(types, /PartName="\/xl\/drawings\/drawing1\.xml"/);
});

test('画像が無ければ media パーツを生成しない', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);

  const zip = readZip(writeXlsxBuffer(wb));

  for (const name of zip.keys()) {
    assert.equal(name.startsWith('xl/media/'), false, `${name} が生成されています`);
  }
  assert.equal(zip.has('xl/drawings/drawing1.xml'), false);
  assert.doesNotMatch(partText(zip, '[Content_Types].xml'), /Extension="png"/);
});

test('グラフと画像を同時に書いてもグラフのパーツは壊れない', () => {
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

  const zip = readZip(writeXlsxBuffer(wb));

  // 既存のグラフは drawing1 に残り、ラウンドトリップできる
  assert.deepEqual(parseChart(partText(zip, 'xl/charts/chart1.xml')), chart);
  const drawing = partText(zip, 'xl/drawings/drawing1.xml');
  assert.match(drawing, /r:id="rId1"/); // グラフ
  assert.match(drawing, /<a:blip r:embed="rId2"\/>/); // 画像 (同じ drawing を共有)

  const rels = partText(zip, 'xl/drawings/_rels/drawing1.xml.rels');
  assert.match(rels, /Id="rId1"[^>]*Target="\.\.\/charts\/chart1\.xml"/);
  assert.match(rels, /Id="rId2"[^>]*Target="\.\.\/media\/image1\.png"/);

  // シートの drawing 参照は 1 つだけ (rId1)
  assert.match(partText(zip, 'xl/worksheets/sheet1.xml'), /<drawing r:id="rId1"\/>/);

  const types = partText(zip, '[Content_Types].xml');
  assert.match(types, /PartName="\/xl\/charts\/chart1\.xml"/);
  assert.match(types, /PartName="\/xl\/drawings\/drawing1\.xml"/);
  assert.match(types, /<Default Extension="png" ContentType="image\/png"\/>/);
});

test('別シートの画像は別の drawing に振り分ける', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  wb.addSheet('Sheet2').set('A1', 2);
  wb.addImage({ data: PNG_1X1, extension: 'png', anchor: ANCHOR, sheet: 'Sheet2' });
  wb.addImage({ data: PNG_1X1, extension: 'jpeg', anchor: ANCHOR });

  const zip = readZip(writeXlsxBuffer(wb));

  assert.ok(zip.has('xl/media/image1.png'));
  assert.ok(zip.has('xl/media/image2.jpeg'));
  // Sheet1 (先頭) は drawing1、Sheet2 は drawing2
  assert.match(partText(zip, 'xl/worksheets/_rels/sheet1.xml.rels'), /drawing1\.xml/);
  assert.match(partText(zip, 'xl/worksheets/_rels/sheet2.xml.rels'), /drawing2\.xml/);

  const types = partText(zip, '[Content_Types].xml');
  assert.match(types, /<Default Extension="png" ContentType="image\/png"\/>/);
  assert.match(types, /<Default Extension="jpeg" ContentType="image\/jpeg"\/>/);
});

test('Workbook.addImage は不正な指定を拒否し、images はコピーを返す', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1');

  assert.throws(
    () => wb.addImage({ data: PNG_1X1, extension: 'bmp' as never, anchor: ANCHOR }),
    /Unsupported image extension/,
  );
  assert.throws(
    () => wb.addImage({ data: Buffer.alloc(0), extension: 'png', anchor: ANCHOR }),
    /non-empty/,
  );
  assert.throws(
    () => wb.addImage({
      data: PNG_1X1,
      extension: 'png',
      anchor: { fromCol: 3, fromRow: 0, toCol: 1, toRow: 0 },
    }),
    /Invalid image anchor/,
  );

  wb.addImage({ data: PNG_1X1, extension: 'gif', anchor: ANCHOR });
  const images = wb.images;
  assert.equal(images.length, 1);
  images[0]!.anchor.fromCol = 99;
  assert.equal(wb.images[0]!.anchor.fromCol, ANCHOR.fromCol);
});
