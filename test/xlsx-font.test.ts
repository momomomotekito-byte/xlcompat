import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Sheet } from '../src/sheet.ts';
import { Workbook } from '../src/workbook.ts';
import { readZip, parseXml } from '../src/xlsx.ts';
import type { XmlElement } from '../src/xlsx.ts';
import { readStyledXlsx } from '../src/styled.ts';
import { writeXlsx, writeXlsxBuffer } from '../src/xlsx-writer.ts';

/** 一時ディレクトリに .xlsx を書き出し、パスと後始末を返す。 */
function writeTemp(build: (wb: Workbook) => void): { path: string; cleanup: () => void } {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-font-'));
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

test('Sheet.setFont / getFont は参照を正規化して保持する', () => {
  const sheet = new Sheet('S');
  assert.equal(sheet.getFont('a1'), undefined);

  sheet.setFont('$a$1', { bold: true, color: 'ff0000' });
  assert.deepEqual(sheet.getFont('A1'), { bold: true, color: 'ff0000' });
  assert.deepEqual(sheet.getFont('a1'), { bold: true, color: 'ff0000' });

  // 返り値はコピー (書き換えても内部状態に影響しない)
  const font = sheet.getFont('A1')!;
  font.bold = false;
  assert.equal(sheet.getFont('A1')?.bold, true);

  sheet.setFont('B2', { italic: true, size: 14 });
  assert.deepEqual(
    sheet.fontEntries().map(([ref]) => ref),
    ['A1', 'B2'],
  );
});

test('Sheet.setFill / getFill は参照を正規化して保持する', () => {
  const sheet = new Sheet('S');
  assert.equal(sheet.getFill('a1'), undefined);

  sheet.setFill('$a$1', { color: 'FFFF00' });
  assert.deepEqual(sheet.getFill('A1'), { color: 'FFFF00' });
  assert.deepEqual(sheet.fillEntries(), [['A1', { color: 'FFFF00' }]]);

  const fill = sheet.getFill('A1')!;
  fill.color = '000000';
  assert.equal(sheet.getFill('A1')?.color, 'FFFF00');
});

test('フォントと塗りのラウンドトリップ: styleOf が bold/italic/色/塗りを返す', () => {
  const { path, cleanup } = writeTemp((wb) => {
    const sheet = wb.addSheet('Sheet1');
    sheet.set('A1', 'styled');
    sheet.setFont('A1', { bold: true, italic: true, color: '112233', size: 14, name: 'Arial' });
    sheet.setFill('A1', { color: 'AABBCC' });
    sheet.set('A2', 'plain');
  });
  try {
    const styled = readStyledXlsx(path);
    const a1 = styled.styleOf('Sheet1', 'A1');
    assert.ok(a1);
    assert.equal(a1.bold, true);
    assert.equal(a1.italic, true);
    assert.equal(a1.fontColor, 'FF112233');
    assert.equal(a1.fillColor, 'FFAABBCC');
    assert.equal(a1.fontSize, 14);
    assert.equal(a1.fontName, 'Arial');

    const a2 = styled.styleOf('Sheet1', 'A2');
    assert.ok(a2);
    assert.equal(a2.bold, false);
    assert.equal(a2.italic, false);
    assert.equal(a2.fontColor, null);
    assert.equal(a2.fillColor, null);
  } finally {
    cleanup();
  }
});

test('同じフォント / 塗りを使うセルは fonts / fills に重複登録されない', () => {
  const buf = writeXlsxBuffer(
    (() => {
      const wb = new Workbook();
      const sheet = wb.addSheet('S');
      for (const ref of ['A1', 'A2', 'B1']) {
        sheet.set(ref, ref);
        sheet.setFont(ref, { bold: true, color: 'FF0000' });
        sheet.setFill(ref, { color: '00FF00' });
      }
      sheet.set('C1', 'other');
      sheet.setFont('C1', { italic: true });
      return wb;
    })(),
  );

  const root = stylesRoot(buf);
  const fonts = children(child(root, 'fonts')!, 'font');
  const fills = children(child(root, 'fills')!, 'fill');
  // 既定フォント + 太字赤 + 斜体 = 3
  assert.equal(fonts.length, 3);
  // none + gray125 + 緑 = 3
  assert.equal(fills.length, 3);

  // 同じフォントのセルは同じ xf (s) を共有する
  const sheetXml = parseXml(readZip(buf).get('xl/worksheets/sheet1.xml')!.toString('utf8'));
  const rows = children(child(sheetXml, 'sheetData')!, 'row');
  const ids = rows.flatMap((row) => children(row, 'c').map((c) => c.attrs.r + '=' + c.attrs.s));
  assert.deepEqual(ids, ['A1=1', 'B1=1', 'C1=2', 'A2=1']);
});

test('下線・フォントサイズ・フォント名が styles.xml に反映される', () => {
  const buf = writeXlsxBuffer(
    (() => {
      const wb = new Workbook();
      const sheet = wb.addSheet('S');
      sheet.set('A1', 1);
      sheet.setFont('A1', { underline: true, size: 9, name: 'Meiryo UI' });
      return wb;
    })(),
  );
  const root = stylesRoot(buf);
  const fonts = children(child(root, 'fonts')!, 'font');
  assert.equal(fonts.length, 2);
  const font = fonts[1]!;
  assert.ok(child(font, 'u'), '下線要素がある');
  assert.equal(child(font, 'sz')?.attrs.val, '9');
  assert.equal(child(font, 'name')?.attrs.val, 'Meiryo UI');
});

test('書式・フォント・塗りの組み合わせは 1 つの xf にまとまる', () => {
  const buf = writeXlsxBuffer(
    (() => {
      const wb = new Workbook();
      const sheet = wb.addSheet('S');
      sheet.set('A1', 1234.5);
      sheet.setFormat('A1', '#,##0.00');
      sheet.setFont('A1', { bold: true });
      sheet.setFill('A1', { color: 'DDEEFF' });
      return wb;
    })(),
  );
  const root = stylesRoot(buf);
  const xfs = children(child(root, 'cellXfs')!, 'xf');
  assert.equal(xfs.length, 2);
  const xf = xfs[1]!;
  assert.equal(xf.attrs.numFmtId, '4'); // "#,##0.00" は組み込み
  assert.equal(xf.attrs.fontId, '1');
  assert.equal(xf.attrs.fillId, '2');
  assert.equal(xf.attrs.applyFont, '1');
  assert.equal(xf.attrs.applyFill, '1');
  assert.equal(xf.attrs.applyNumberFormat, '1');
});
