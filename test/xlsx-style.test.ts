import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Sheet } from '../src/sheet.ts';
import { Workbook } from '../src/workbook.ts';
import { readXlsx, readZip, parseXml } from '../src/xlsx.ts';
import type { XmlElement } from '../src/xlsx.ts';
import { readStyledXlsx } from '../src/styled.ts';
import { writeXlsx, writeXlsxBuffer } from '../src/xlsx-writer.ts';

/** 一時ディレクトリに .xlsx を書き出し、パスを返す。 */
function writeTemp(build: (wb: Workbook) => void): { path: string; cleanup: () => void } {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-style-'));
  const wb = new Workbook();
  build(wb);
  const path = join(dir, 'out.xlsx');
  writeXlsx(wb, path);
  return { path, cleanup: () => rmSync(dir, { recursive: true, force: true }) };
}

function child(el: XmlElement, name: string): XmlElement | undefined {
  for (const c of el.children) {
    if (typeof c !== 'string' && c.name === name) return c;
  }
  return undefined;
}

function children(el: XmlElement, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c !== 'string' && c.name === name) out.push(c);
  }
  return out;
}

function stylesRoot(buf: Buffer): XmlElement {
  const xml = readZip(buf).get('xl/styles.xml');
  assert.ok(xml, 'xl/styles.xml が zip に含まれる');
  return parseXml(xml.toString('utf8'));
}

test('Sheet.setFormat / getFormat は参照を正規化して保持する', () => {
  const sheet = new Sheet('S');
  assert.equal(sheet.getFormat('a1'), undefined);

  sheet.setFormat('$a$1', '#,##0.00');
  assert.equal(sheet.getFormat('A1'), '#,##0.00');
  assert.equal(sheet.getFormat('a1'), '#,##0.00');

  sheet.setFormat('B2', '0%');
  assert.deepEqual(sheet.formatEntries(), [
    ['A1', '#,##0.00'],
    ['B2', '0%'],
  ]);

  // 既存 API の挙動は変わらない
  sheet.set('A1', 1);
  assert.equal(sheet.get('A1'), 1);
});

test('書式付きセルのラウンドトリップ: styleOf が書式コードを返す', () => {
  const { path, cleanup } = writeTemp((wb) => {
    const sheet = wb.addSheet('Sheet1');
    sheet.set('A1', 1234.5);
    sheet.setFormat('A1', '#,##0.000');
    sheet.set('A2', 0.125);
    sheet.setFormat('A2', '0.00%');
    sheet.set('A3', 3);
  });
  try {
    const styled = readStyledXlsx(path);
    assert.equal(styled.styleOf('Sheet1', 'A1')?.formatCode, '#,##0.000');
    assert.equal(styled.styleOf('Sheet1', 'A2')?.formatCode, '0.00%');
    // 書式の無いセルは既定スタイル (General)
    assert.equal(styled.styleOf('Sheet1', 'A3')?.formatCode, 'General');
    // 存在しないセルは undefined
    assert.equal(styled.styleOf('Sheet1', 'Z99'), undefined);
  } finally {
    cleanup();
  }
});

test('数式セルにも書式を付けられる', () => {
  const { path, cleanup } = writeTemp((wb) => {
    const sheet = wb.addSheet('Calc');
    sheet.set('A1', 40);
    sheet.set('A2', 2);
    sheet.set('C1', 42);
    sheet.setFormula('C1', '=A1+A2');
    sheet.setFormat('C1', '0.0');
    // キャッシュ値なしの数式セル
    sheet.setFormula('C2', '=SUM(A1:A2)');
    sheet.setFormat('C2', '#,##0');
  });
  try {
    const parsed = readXlsx(path);
    assert.equal(parsed.sheet.getFormula('C1'), '=A1+A2');
    assert.equal(parsed.sheet.getFormat('C1'), undefined); // 読み込み側は書式コードを持たない
    const styled = readStyledXlsx(path);
    assert.equal(styled.styleOf('Calc', 'C1')?.formatCode, '0.0');
    assert.equal(styled.styleOf('Calc', 'C2')?.formatCode, '#,##0');
  } finally {
    cleanup();
  }
});

test('値の無い書式だけのセルも s 属性付きで書き出される', () => {
  const buf = writeXlsxBuffer(
    (() => {
      const wb = new Workbook();
      const sheet = wb.addSheet('S');
      sheet.setFormat('D4', '0.00');
      return wb;
    })(),
  );
  const sheetXml = readZip(buf).get('xl/worksheets/sheet1.xml');
  assert.ok(sheetXml);
  const root = parseXml(sheetXml.toString('utf8'));
  const sheetData = child(root, 'sheetData');
  assert.ok(sheetData);
  const row = children(sheetData, 'row')[0];
  assert.ok(row);
  assert.equal(row.attrs.r, '4');
  const c = children(row, 'c')[0];
  assert.ok(c);
  assert.equal(c.attrs.r, 'D4');
  assert.equal(c.attrs.s, '1');
});

test('styles.xml の構造と要素順序が Excel の要件を満たす', () => {
  const buf = writeXlsxBuffer(
    (() => {
      const wb = new Workbook();
      const sheet = wb.addSheet('S');
      sheet.set('A1', 1);
      sheet.setFormat('A1', '#,##0.000');
      sheet.set('A2', 2);
      sheet.setFormat('A2', '0.000');
      return wb;
    })(),
  );
  const root = stylesRoot(buf);
  assert.equal(root.name, 'styleSheet');

  // 要素順序: numFmts, fonts, fills, borders, cellStyleXfs, cellXfs, cellStyles, dxfs
  const order = root.children
    .filter((c): c is XmlElement => typeof c !== 'string')
    .map((c) => c.name);
  assert.deepEqual(order, [
    'numFmts',
    'fonts',
    'fills',
    'borders',
    'cellStyleXfs',
    'cellXfs',
    'cellStyles',
    'dxfs',
  ]);

  // カスタム書式は 164 以降
  const numFmts = child(root, 'numFmts');
  assert.ok(numFmts);
  assert.equal(numFmts.attrs.count, '2');
  const numFmtEls = children(numFmts, 'numFmt');
  assert.equal(numFmtEls.length, 2);
  for (const nf of numFmtEls) assert.ok(Number(nf.attrs.numFmtId) >= 164);
  assert.deepEqual(
    numFmtEls.map((nf) => nf.attrs.formatCode),
    ['#,##0.000', '0.000'],
  );

  // フォント / 塗りつぶし / 罫線
  const fonts = child(root, 'fonts');
  assert.ok(fonts);
  assert.equal(fonts.attrs.count, '1');
  const font = children(fonts, 'font')[0];
  assert.ok(font);
  assert.equal(child(font, 'sz')?.attrs.val, '11');
  assert.equal(child(font, 'name')?.attrs.val, 'Calibri');

  const fills = child(root, 'fills');
  assert.ok(fills);
  assert.equal(fills.attrs.count, '2');
  const fillEls = children(fills, 'fill');
  assert.equal(child(fillEls[0]!, 'patternFill')?.attrs.patternType, 'none');
  assert.equal(child(fillEls[1]!, 'patternFill')?.attrs.patternType, 'gray125');

  const borders = child(root, 'borders');
  assert.ok(borders);
  assert.equal(borders.attrs.count, '1');

  const cellStyleXfs = child(root, 'cellStyleXfs');
  assert.ok(cellStyleXfs);
  const baseXf = children(cellStyleXfs, 'xf')[0];
  assert.ok(baseXf);
  assert.equal(baseXf.attrs.numFmtId, '0');

  // cellXfs: 0 番は Normal、以降は (numFmtId, fontId=0, fillId=0, borderId=0, xfId=0)
  const cellXfs = child(root, 'cellXfs');
  assert.ok(cellXfs);
  assert.equal(cellXfs.attrs.count, '3');
  const xfs = children(cellXfs, 'xf');
  assert.equal(xfs[0]!.attrs.numFmtId, '0');
  for (const xf of xfs) {
    assert.equal(xf.attrs.fontId, '0');
    assert.equal(xf.attrs.fillId, '0');
    assert.equal(xf.attrs.borderId, '0');
    assert.equal(xf.attrs.xfId, '0');
  }
  assert.deepEqual(
    xfs.slice(1).map((xf) => xf.attrs.numFmtId),
    numFmtEls.map((nf) => nf.attrs.numFmtId),
  );

  const cellStyles = child(root, 'cellStyles');
  assert.ok(cellStyles);
  const normal = children(cellStyles, 'cellStyle')[0];
  assert.ok(normal);
  assert.equal(normal.attrs.name, 'Normal');
  assert.equal(normal.attrs.xfId, '0');
  assert.equal(normal.attrs.builtinId, '0');

  assert.equal(child(root, 'dxfs')?.attrs.count, '0');
});

test('組み込み書式は既存の numFmtId を再利用し重複登録しない', () => {
  const buf = writeXlsxBuffer(
    (() => {
      const wb = new Workbook();
      const a = wb.addSheet('A');
      a.set('A1', 1);
      a.setFormat('A1', '0.00');
      a.set('A2', 2);
      a.setFormat('A2', '0.00');
      const b = wb.addSheet('B');
      b.set('B1', 3);
      b.setFormat('B1', '0.00');
      b.set('B2', 4);
      b.setFormat('B2', '#,##0.000');
      b.set('B3', 5);
      b.setFormat('B3', '#,##0.000');
      return wb;
    })(),
  );
  const root = stylesRoot(buf);

  // "0.00" は組み込み (id=2) なので numFmts には載らない
  const numFmts = child(root, 'numFmts');
  assert.ok(numFmts);
  const codes = children(numFmts, 'numFmt').map((nf) => nf.attrs.formatCode);
  assert.deepEqual(codes, ['#,##0.000']);

  const xfs = children(child(root, 'cellXfs')!, 'xf');
  // 0: Normal, 1: 0.00 (組み込み 2), 2: #,##0.000 (カスタム 164)
  assert.deepEqual(
    xfs.map((xf) => xf.attrs.numFmtId),
    ['0', '2', '164'],
  );

  // 同一書式のセルは同じスタイル ID を共有する
  const zip = readZip(buf);
  const sheetA = parseXml(zip.get('xl/worksheets/sheet1.xml')!.toString('utf8'));
  const sheetB = parseXml(zip.get('xl/worksheets/sheet2.xml')!.toString('utf8'));
  const styleIds = (rootEl: XmlElement): string[] =>
    children(child(rootEl, 'sheetData')!, 'row').flatMap((row) =>
      children(row, 'c').map((c) => c.attrs.s ?? ''),
    );
  assert.deepEqual(styleIds(sheetA), ['1', '1']);
  assert.deepEqual(styleIds(sheetB), ['1', '2', '2']);
});

test('readXlsx はスタイル ID を "Sheet!A1" キーで返す', () => {
  const { path, cleanup } = writeTemp((wb) => {
    const sheet = wb.addSheet('Data');
    sheet.set('A1', 1);
    sheet.setFormat('A1', '0%');
  });
  try {
    const parsed = readXlsx(path);
    assert.equal(parsed.styleIds.get('Data!A1'), 1);
  } finally {
    cleanup();
  }
});
