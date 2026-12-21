import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Sheet } from '../src/sheet.ts';
import { Workbook } from '../src/workbook.ts';
import { readXlsxBuffer, readZip, parseXml } from '../src/xlsx.ts';
import type { XmlElement } from '../src/xlsx.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';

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

function part(buf: Buffer, name: string): XmlElement {
  const data = readZip(buf).get(name);
  assert.ok(data, `${name} が zip に含まれる`);
  return parseXml(data.toString('utf8'));
}

test('Sheet: 配置・罫線・列幅・行高・結合範囲を保持しコピーを返す', () => {
  const sheet = new Sheet('S');

  sheet.setAlignment('$a$1', { horizontal: 'center', vertical: 'middle', wrapText: true });
  assert.deepEqual(sheet.getAlignment('A1'), {
    horizontal: 'center',
    vertical: 'middle',
    wrapText: true,
  });
  assert.deepEqual(sheet.alignmentEntries(), [
    ['A1', { horizontal: 'center', vertical: 'middle', wrapText: true }],
  ]);

  sheet.setBorder('b2', { top: 'thin:FF0000', bottom: 'double:00FF00' });
  assert.deepEqual(sheet.getBorder('B2'), { top: 'thin:FF0000', bottom: 'double:00FF00' });
  assert.deepEqual(sheet.borderEntries(), [
    ['B2', { top: 'thin:FF0000', bottom: 'double:00FF00' }],
  ]);

  sheet.setColumnWidth(0, 20);
  sheet.setColumnWidth(3, 8.5);
  assert.equal(sheet.getColumnWidth(0), 20);
  assert.deepEqual(sheet.columnWidthEntries(), [
    [0, 20],
    [3, 8.5],
  ]);

  sheet.setRowHeight(0, 30);
  sheet.setRowHeight(4, 12);
  assert.equal(sheet.getRowHeight(4), 12);
  assert.deepEqual(sheet.rowHeightEntries(), [
    [0, 30],
    [4, 12],
  ]);

  sheet.addMergedRange('B2', 'C3');
  sheet.addMergedRange('b2', 'c3'); // 正規化後は重複なので増えない
  assert.deepEqual(sheet.mergedRanges, ['B2:C3']);

  // ゲッターが返すコピーを書き換えても内部状態は変わらない
  const alignment = sheet.getAlignment('A1')!;
  alignment.horizontal = 'left';
  assert.equal(sheet.getAlignment('A1')?.horizontal, 'center');
  const border = sheet.getBorder('B2')!;
  border.top = 'thick';
  assert.equal(sheet.getBorder('B2')?.top, 'thin:FF0000');
});

test('ラウンドトリップ: 列幅・行高・結合範囲が writeXlsxBuffer -> readXlsxBuffer で戻る', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Meta');
  sheet.set('A1', 1);
  sheet.setColumnWidth(2, 20);
  sheet.setColumnWidth(0, 9.5);
  sheet.setRowHeight(0, 30);
  sheet.setRowHeight(3, 15);
  sheet.addMergedRange('B2', 'C3');
  sheet.addMergedRange('A5', 'A5');

  const parsed = readXlsxBuffer(writeXlsxBuffer(wb));
  const read = parsed.sheet;
  assert.equal(read.getColumnWidth(0), 9.5);
  assert.equal(read.getColumnWidth(2), 20);
  assert.equal(read.getColumnWidth(1), undefined);
  assert.equal(read.getRowHeight(0), 30);
  assert.equal(read.getRowHeight(3), 15);
  assert.deepEqual(read.mergedRanges, ['B2:C3', 'A5:A5']);
  // 既存のセル値はそのまま
  assert.equal(read.get('A1'), 1);
});

test('シート XML: <cols> は sheetData の前、mergeCells は後、行高は row の ht', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('S');
  sheet.set('A1', 1);
  sheet.setColumnWidth(0, 20);
  sheet.setRowHeight(0, 30);
  sheet.addMergedRange('A1', 'B2');

  const buf = writeXlsxBuffer(wb);
  const xml = readZip(buf).get('xl/worksheets/sheet1.xml')!.toString('utf8');
  const root = parseXml(xml);

  const names = root.children
    .filter((c): c is XmlElement => typeof c !== 'string')
    .map((c) => c.name);
  assert.ok(names.indexOf('cols') < names.indexOf('sheetData'));
  assert.ok(names.indexOf('mergeCells') > names.indexOf('sheetData'));

  const cols = child(root, 'cols');
  assert.ok(cols);
  const col = children(cols, 'col')[0];
  assert.deepEqual(col?.attrs, { min: '1', max: '1', width: '20', customWidth: '1' });

  const row = children(child(root, 'sheetData')!, 'row')[0];
  assert.equal(row?.attrs.r, '1');
  assert.equal(row?.attrs.ht, '30');
  assert.equal(row?.attrs.customHeight, '1');

  const mergeCells = child(root, 'mergeCells');
  assert.equal(mergeCells?.attrs.count, '1');
  assert.equal(children(mergeCells!, 'mergeCell')[0]?.attrs.ref, 'A1:B2');
});

test('styles.xml: 配置・折り返し・applyAlignment が xf に反映される', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('S');
  sheet.set('A1', 'x');
  sheet.setAlignment('A1', { horizontal: 'right', vertical: 'middle', wrapText: true });

  const buf = writeXlsxBuffer(wb);
  const root = part(buf, 'xl/styles.xml');
  const xfs = children(child(root, 'cellXfs')!, 'xf');
  const xf = xfs[1];
  assert.ok(xf, '配置付きの xf がある');
  assert.equal(xf.attrs.applyAlignment, '1');
  const alignment = child(xf, 'alignment');
  assert.equal(alignment?.attrs.horizontal, 'right');
  // 'middle' は OOXML では 'center'
  assert.equal(alignment?.attrs.vertical, 'center');
  assert.equal(alignment?.attrs.wrapText, '1');

  // セルがその xf を参照している
  const sheetRoot = part(buf, 'xl/worksheets/sheet1.xml');
  const cell = children(children(child(sheetRoot, 'sheetData')!, 'row')[0]!, 'c')[0];
  assert.equal(cell?.attrs.s, '1');
});

test('styles.xml: 罫線は borders に追加され xf の borderId が設定される', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('S');
  sheet.set('A1', 1);
  sheet.setBorder('A1', { top: 'thin:FF0000', bottom: 'double:00FF00', left: 'medium' });

  const buf = writeXlsxBuffer(wb);
  const root = part(buf, 'xl/styles.xml');
  const bordersEl = child(root, 'borders');
  assert.ok(bordersEl);
  assert.equal(bordersEl.attrs.count, '2');
  const borderEls = children(bordersEl, 'border');
  const custom = borderEls[1]!;
  assert.equal(child(custom, 'top')?.attrs.style, 'thin');
  assert.equal(child(child(custom, 'top')!, 'color')?.attrs.rgb, 'FFFF0000');
  assert.equal(child(custom, 'bottom')?.attrs.style, 'double');
  assert.equal(child(child(custom, 'bottom')!, 'color')?.attrs.rgb, 'FF00FF00');
  assert.equal(child(custom, 'left')?.attrs.style, 'medium');
  assert.equal(child(custom, 'left') && child(child(custom, 'left')!, 'color'), undefined);

  const xf = children(child(root, 'cellXfs')!, 'xf')[1]!;
  assert.equal(xf.attrs.borderId, '1');

  // 同じ罫線は重複登録されない
  sheet.setBorder('B2', { top: 'thin:FF0000', bottom: 'double:00FF00', left: 'medium' });
  const root2 = part(writeXlsxBuffer(wb), 'xl/styles.xml');
  assert.equal(child(root2, 'borders')?.attrs.count, '2');
});

test('罫線・配置・折り返しと書式は 1 つの xf にまとまる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('S');
  sheet.set('A1', 1234.5);
  sheet.setFormat('A1', '#,##0.00');
  sheet.setAlignment('A1', { horizontal: 'center', wrapText: true });
  sheet.setBorder('A1', { bottom: 'thin:000000' });

  const buf = writeXlsxBuffer(wb);
  const root = part(buf, 'xl/styles.xml');
  const xfs = children(child(root, 'cellXfs')!, 'xf');
  assert.equal(xfs.length, 2);
  const xf = xfs[1]!;
  assert.equal(xf.attrs.numFmtId, '4');
  assert.equal(xf.attrs.borderId, '1');
  assert.equal(xf.attrs.applyAlignment, '1');
  assert.equal(child(xf, 'alignment')?.attrs.horizontal, 'center');
  assert.equal(child(xf, 'alignment')?.attrs.wrapText, '1');
});
