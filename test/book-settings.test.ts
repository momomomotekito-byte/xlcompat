import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { Workbook } from '../src/workbook.ts';
import { readXlsxBuffer, readZip } from '../src/xlsx.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';

/** 最小の 1x1 PNG (透明 1 ピクセル)。 */
const PNG_1X1 = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
);

function roundTrip(workbook: Workbook) {
  return readXlsxBuffer(writeXlsxBuffer(workbook)).workbook;
}

test('ブックのメタデータを設定すると core.xml / app.xml に書き出され読み戻せる', () => {
  const created = new Date('2024-01-02T03:04:05.000Z');
  const modified = new Date('2024-06-07T08:09:10.000Z');
  const wb = new Workbook();
  wb.addSheet('Sheet1');
  wb.setProperties({
    title: '売上表',
    subject: 'Q1',
    creator: '山田太郎',
    keywords: '売上, 四半期',
    description: 'テスト用の説明',
    lastModifiedBy: '鈴木花子',
    created,
    modified,
    category: 'レポート',
    company: '例示株式会社',
    manager: '佐藤次郎',
  });

  const zip = readZip(writeXlsxBuffer(wb));
  assert.ok(zip.has('docProps/core.xml'), 'docProps/core.xml がありません');
  assert.ok(zip.has('docProps/app.xml'), 'docProps/app.xml がありません');
  const types = zip.get('[Content_Types].xml')!.toString('utf8');
  assert.match(types, /PartName="\/docProps\/core\.xml"/);
  assert.match(types, /PartName="\/docProps\/app\.xml"/);
  const rootRels = zip.get('_rels/.rels')!.toString('utf8');
  assert.match(rootRels, /Target="docProps\/core\.xml"/);
  assert.match(rootRels, /Target="docProps\/app\.xml"/);

  const props = roundTrip(wb).getProperties();
  assert.equal(props.title, '売上表');
  assert.equal(props.subject, 'Q1');
  assert.equal(props.creator, '山田太郎');
  assert.equal(props.keywords, '売上, 四半期');
  assert.equal(props.description, 'テスト用の説明');
  assert.equal(props.lastModifiedBy, '鈴木花子');
  assert.equal(props.category, 'レポート');
  assert.equal(props.company, '例示株式会社');
  assert.equal(props.manager, '佐藤次郎');
  assert.equal(props.created?.toISOString(), created.toISOString());
  assert.equal(props.modified?.toISOString(), modified.toISOString());
});

test('タブ色はラウンドトリップする', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').setTabColor('#12AbCd');
  assert.equal(wb.getSheet('Sheet1')!.getTabColor(), '12ABCD');
  assert.equal(roundTrip(wb).getSheet('Sheet1')!.getTabColor(), '12ABCD');
});

test('非表示シートは state="hidden" としてラウンドトリップする', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1');
  wb.addSheet('Hidden').setHidden(true);

  const zip = readZip(writeXlsxBuffer(wb));
  const workbookXml = zip.get('xl/workbook.xml')!.toString('utf8');
  assert.match(workbookXml, /<sheet name="Hidden"[^>]*state="hidden"/);

  const back = roundTrip(wb);
  assert.equal(back.getSheet('Hidden')!.isHidden(), true);
  assert.equal(back.getSheet('Sheet1')!.isHidden(), false);
});

test('アクティブシートは activeTab としてラウンドトリップする', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1');
  wb.addSheet('Sheet2');
  wb.addSheet('Sheet3');
  wb.setActiveSheet('Sheet2');
  assert.equal(wb.activeSheetName, 'Sheet2');

  const zip = readZip(writeXlsxBuffer(wb));
  assert.match(zip.get('xl/workbook.xml')!.toString('utf8'), /<workbookView activeTab="1"\/>/);
  assert.equal(roundTrip(wb).activeSheetName, 'Sheet2');
});

test('フリーズペインは pane 要素としてラウンドトリップする', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').setFreezePanes('B3');

  const zip = readZip(writeXlsxBuffer(wb));
  const sheetXml = zip.get('xl/worksheets/sheet1.xml')!.toString('utf8');
  assert.match(
    sheetXml,
    /<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"\/>/,
  );
  assert.equal(roundTrip(wb).getSheet('Sheet1')!.getFreezePanes(), 'B3');
});

test('ページ設定と印刷範囲はラウンドトリップする', () => {
  const wb = new Workbook();
  wb.addSheet('Data Sheet').setPageSetup({
    orientation: 'landscape',
    paperSize: 9,
    fitToWidth: 1,
    printArea: 'A1:C10',
  });

  const zip = readZip(writeXlsxBuffer(wb));
  const sheetXml = zip.get('xl/worksheets/sheet1.xml')!.toString('utf8');
  assert.match(sheetXml, /<pageSetup orientation="landscape" paperSize="9" fitToWidth="1" fitToHeight="0"\/>/);
  assert.match(sheetXml, /<printOptions\/>/);
  const workbookXml = zip.get('xl/workbook.xml')!.toString('utf8');
  assert.match(
    workbookXml,
    /<definedName name="_xlnm\.Print_Area" localSheetId="0">&apos;Data Sheet&apos;!\$A\$1:\$C\$10<\/definedName>/,
  );

  const setup = roundTrip(wb).getSheet('Data Sheet')!.getPageSetup();
  assert.deepEqual(setup, {
    orientation: 'landscape',
    paperSize: 9,
    fitToWidth: 1,
    printArea: 'A1:C10',
  });
});

test('addImageFromFile は一時ファイルの 1x1 PNG をそのまま埋め込む', () => {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-img-'));
  try {
    const path = join(dir, 'pixel.png');
    writeFileSync(path, PNG_1X1);

    const wb = new Workbook();
    wb.addSheet('Sheet1');
    wb.addImageFromFile(path, { fromCol: 0, fromRow: 0, toCol: 1, toRow: 1 });

    const zip = readZip(writeXlsxBuffer(wb));
    assert.deepEqual(zip.get('xl/media/image1.png'), PNG_1X1);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
