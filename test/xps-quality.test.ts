import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/workbook.ts';
import type { Sheet } from '../src/sheet.ts';
import { readZip } from '../src/xlsx.ts';
import { sheetToXps } from '../src/xps-export.ts';

/** XPS を ZIP として展開する。 */
function xpsParts(wb: Workbook, options?: { sheet?: string; landscape?: boolean }): Map<string, Buffer> {
  return readZip(sheetToXps(wb, options));
}

/** 1 ページ目の fpage 文字列。 */
function firstPage(wb: Workbook, options?: { sheet?: string; landscape?: boolean }): string {
  return xpsParts(wb, options).get('Documents/1/Pages/1.fpage')!.toString('utf8');
}

/** UnicodeString が text の Glyphs の OriginX を取り出す。 */
function originX(page: string, text: string): number {
  const escaped = text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const m = new RegExp(`<Glyphs [^>]*OriginX="([\\d.]+)"[^>]*UnicodeString="${escaped}"`).exec(page);
  assert.ok(m !== null, `UnicodeString="${text}" の Glyphs がある`);
  return Number(m![1]);
}

/** シートインスタンスに getPageSetup を後付けする (Sheet 本体は変更しない)。 */
function attachPageSetup(sheet: Sheet, printArea: string): void {
  (sheet as unknown as { getPageSetup: () => { printArea: string } }).getPageSetup = () => ({ printArea });
}

test('xps quality: シート名とページ番号が各ページに描かれる', () => {
  const wb = new Workbook();
  wb.addSheet('Quality').set('A1', 'x');
  const page = firstPage(wb);
  assert.ok(page.includes('UnicodeString="Quality"'), 'シート名');
  assert.ok(page.includes('UnicodeString="1 / 1"'), 'ページ番号');
});

test('xps quality: 複数ページでページ番号が連番になる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Big');
  for (let r = 1; r <= 300; r++) s.set(`A${r}`, r);
  const parts = xpsParts(wb);
  assert.ok(parts.has('Documents/1/Pages/2.fpage'), '2 ページ目がある');
  const page2 = parts.get('Documents/1/Pages/2.fpage')!.toString('utf8');
  assert.ok(page2.includes('UnicodeString="Big"'), '2 ページ目にもシート名');
  assert.match(page2, /UnicodeString="2 \/ \d+"/, '2 ページ目のページ番号');
  const fdoc = parts.get('Documents/1/FixedDocument.fdoc')!.toString('utf8');
  assert.ok(fdoc.includes('Source="/Documents/1/Pages/2.fpage"'));
});

test('xps quality: 罫線の色が Path に反映される', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Border');
  s.set('A1', 'b');
  s.setBorder('A1', { top: 'thin:FF0000', left: 'medium:00FF00' });
  const page = firstPage(wb);
  assert.ok(page.includes('Color="#FF0000"'), '上の罫線色');
  assert.ok(page.includes('Color="#00FF00"'), '左の罫線色');
});

test('xps quality: 塗りつぶし色が背景の矩形 Path として描かれる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Fill');
  s.set('A1', 'f');
  s.setFill('A1', { color: 'FFFF00' });
  const page = firstPage(wb);
  assert.ok(page.includes('Color="#FFFF00"'), '背景色');
  // 背景は罫線より前に描かれる
  assert.ok(page.indexOf('#FFFF00') < page.indexOf('#000000'), '背景が罫線より前');
});

test('xps quality: 太字セルは太字用フォント参照を使う', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Font');
  s.set('A1', 'bold');
  s.set('B1', 'normal');
  s.setFont('A1', { bold: true });
  const page = firstPage(wb);
  assert.ok(page.includes('FontUri="/Resources/Fonts/SegoeUI-Bold.ttf"'), '太字フォント');
  assert.ok(page.includes('FontUri="/Resources/Fonts/SegoeUI.ttf"'), '通常フォント');
});

test('xps quality: 水平揃えが OriginX に反映される', () => {
  const left = new Workbook();
  const ls = left.addSheet('L');
  ls.set('A1', 'x');
  ls.setAlignment('A1', { horizontal: 'left' });
  const leftX = originX(firstPage(left), 'x');

  const center = new Workbook();
  const cs = center.addSheet('C');
  cs.set('A1', 'x');
  cs.setAlignment('A1', { horizontal: 'center' });
  const centerX = originX(firstPage(center), 'x');

  const right = new Workbook();
  const rs = right.addSheet('R');
  rs.set('A1', 'x');
  rs.setAlignment('A1', { horizontal: 'right' });
  const rightX = originX(firstPage(right), 'x');

  assert.ok(leftX < centerX, `left(${leftX}) < center(${centerX})`);
  assert.ok(centerX < rightX, `center(${centerX}) < right(${rightX})`);
});

test('xps quality: 列幅が反映され後続列の OriginX がずれる', () => {
  const base = new Workbook();
  const bs = base.addSheet('W');
  bs.set('A1', '1');
  bs.set('B1', '2');
  const baseX = originX(firstPage(base), '2');

  const wide = new Workbook();
  const ws = wide.addSheet('W');
  ws.set('A1', '1');
  ws.set('B1', '2');
  ws.setColumnWidth(0, 30);
  const wideX = originX(firstPage(wide), '2');

  assert.ok(wideX > baseX, `列幅指定で B 列が右へ (${baseX} -> ${wideX})`);
});

test('xps quality: printArea がある範囲だけ出力される', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Print');
  s.set('A1', 'outside');
  s.set('B2', 'inside');
  s.set('C3', 'edge');
  attachPageSetup(s, 'B2:C3');
  const page = firstPage(wb);
  assert.ok(page.includes('UnicodeString="inside"'));
  assert.ok(page.includes('UnicodeString="edge"'));
  assert.ok(!page.includes('UnicodeString="outside"'));
});

test('xps quality: $ 付き・シート名付きの printArea も解釈する', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Print2');
  s.set('A1', 'outside');
  s.set('D4', 'target');
  attachPageSetup(s, 'Print2!$D$4:$D$4');
  const page = firstPage(wb);
  assert.ok(page.includes('UnicodeString="target"'));
  assert.ok(!page.includes('UnicodeString="outside"'));
});

test('xps quality: ZIP の必須パーツと関係は従来どおり', () => {
  const wb = new Workbook();
  wb.addSheet('Parts').set('A1', 'p');
  const parts = xpsParts(wb);
  for (const name of [
    '[Content_Types].xml',
    '_rels/.rels',
    'FixedDocumentSequence.fdseq',
    'Documents/1/FixedDocument.fdoc',
    'Documents/1/_rels/FixedDocument.fdoc.rels',
    'Documents/1/Pages/1.fpage',
  ]) {
    assert.ok(parts.has(name), `${name} が存在する`);
  }
  const rels = parts.get('_rels/.rels')!.toString('utf8');
  assert.ok(rels.includes('Target="/FixedDocumentSequence.fdseq"'));
  const fpage = parts.get('Documents/1/Pages/1.fpage')!.toString('utf8');
  assert.ok(fpage.startsWith('<?xml version="1.0" encoding="utf-8"?>'));
  assert.ok(fpage.includes('</FixedPage>'));
});
