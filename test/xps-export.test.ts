import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/workbook.ts';
import { XlError } from '../src/value.ts';
import { readZip } from '../src/xlsx.ts';
import { sheetToXps } from '../src/xps-export.ts';

/** 値をいくつか入れたワークブック。 */
function makeWorkbook(): Workbook {
  const wb = new Workbook();
  const s = wb.addSheet('Sheet1');
  s.set('A1', 'Name');
  s.set('B1', 'Value');
  s.set('A2', 'apple');
  s.set('B2', 42);
  s.set('A3', true);
  s.set('B3', new XlError('#DIV/0!'));
  return wb;
}

/** XPS を ZIP として展開する。 */
function xpsParts(wb: Workbook, options?: { sheet?: string; landscape?: boolean }): Map<string, Buffer> {
  return readZip(sheetToXps(wb, options));
}

test('sheetToXps: Buffer を返す', () => {
  const buf = sheetToXps(makeWorkbook());
  assert.ok(Buffer.isBuffer(buf));
  assert.ok(buf.length > 0);
});

test('sheetToXps: ZIP として読め、必須パーツが存在する', () => {
  const parts = xpsParts(makeWorkbook());
  for (const name of [
    '[Content_Types].xml',
    '_rels/.rels',
    'FixedDocumentSequence.fdseq',
    'Documents/1/FixedDocument.fdoc',
    'Documents/1/Pages/1.fpage',
  ]) {
    assert.ok(parts.has(name), `${name} が存在する`);
  }
});

test('sheetToXps: OPC の関係と FixedDocumentSequence が正しい', () => {
  const parts = xpsParts(makeWorkbook());
  const rels = parts.get('_rels/.rels')!.toString('utf8');
  assert.ok(rels.includes('http://schemas.microsoft.com/xps/2005/06/fixedrepresentation'));
  assert.ok(rels.includes('Target="/FixedDocumentSequence.fdseq"'));

  const fdseq = parts.get('FixedDocumentSequence.fdseq')!.toString('utf8');
  assert.ok(fdseq.includes('Source="/Documents/1/FixedDocument.fdoc"'));

  const fdoc = parts.get('Documents/1/FixedDocument.fdoc')!.toString('utf8');
  assert.ok(fdoc.includes('Source="/Documents/1/Pages/1.fpage"'));
});

test('sheetToXps: fpage に Glyphs と UnicodeString が含まれる', () => {
  const page = xpsParts(makeWorkbook()).get('Documents/1/Pages/1.fpage')!.toString('utf8');
  assert.ok(page.includes('<Glyphs '));
  assert.ok(page.includes('UnicodeString="apple"'));
  assert.ok(page.includes('UnicodeString="42"'));
  assert.ok(page.includes('UnicodeString="TRUE"'));
  assert.ok(page.includes('UnicodeString="#DIV/0!"'));
  // 罫線は Path + SolidColorBrush
  assert.ok(page.includes('<Path '));
  assert.ok(page.includes('<SolidColorBrush Color="#000000"/>'));
});

test('sheetToXps: 複数ページのデータで Pages/2.fpage が生成される', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Big');
  for (let r = 1; r <= 200; r++) {
    s.set(`A${r}`, r);
    s.set(`B${r}`, `row ${r}`);
  }
  const parts = xpsParts(wb);
  assert.ok(parts.has('Documents/1/Pages/1.fpage'));
  assert.ok(parts.has('Documents/1/Pages/2.fpage'));
  const fdoc = parts.get('Documents/1/FixedDocument.fdoc')!.toString('utf8');
  assert.ok(fdoc.includes('Source="/Documents/1/Pages/2.fpage"'));
});

test('sheetToXps: landscape で幅と高さが入れ替わる', () => {
  const portrait = xpsParts(makeWorkbook()).get('Documents/1/Pages/1.fpage')!.toString('utf8');
  const pm = /Width="([\d.]+)" Height="([\d.]+)"/.exec(portrait);
  assert.ok(pm !== null);
  assert.equal(pm![1], '595.28');
  assert.equal(pm![2], '841.89');

  const land = xpsParts(makeWorkbook(), { landscape: true }).get('Documents/1/Pages/1.fpage')!.toString('utf8');
  const lm = /Width="([\d.]+)" Height="([\d.]+)"/.exec(land);
  assert.ok(lm !== null);
  assert.equal(lm![1], '841.89');
  assert.equal(lm![2], '595.28');
});

test('sheetToXps: XML 特殊文字がエスケープされる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Esc');
  s.set('A1', '<tag> & "quote" \'apos\'');
  const page = xpsParts(wb).get('Documents/1/Pages/1.fpage')!.toString('utf8');
  assert.ok(page.includes('&lt;tag&gt; &amp; &quot;quote&quot; &apos;apos&apos;'));
  assert.ok(!page.includes('<tag>'));
});

test('sheetToXps: 数値はセルの書式を適用して描かれる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Fmt');
  s.set('A1', 1234.567);
  s.setFormat('A1', '#,##0.00');
  const page = xpsParts(wb).get('Documents/1/Pages/1.fpage')!.toString('utf8');
  assert.ok(page.includes('UnicodeString="1,234.57"'));
});

test('sheetToXps: シート指定と存在しないシートの例外', () => {
  const wb = new Workbook();
  wb.addSheet('First').set('A1', 'first');
  wb.addSheet('Second').set('A1', 'second');

  const page = xpsParts(wb, { sheet: 'Second' }).get('Documents/1/Pages/1.fpage')!.toString('utf8');
  assert.ok(page.includes('UnicodeString="second"'));
  assert.ok(!page.includes('UnicodeString="first"'));

  assert.throws(() => sheetToXps(wb, { sheet: 'Nope' }), /Sheet not found/);
});

test('sheetToXps: 空のシートでも 1 ページ生成される', () => {
  const wb = new Workbook();
  wb.addSheet('Empty');
  const parts = xpsParts(wb);
  assert.ok(parts.has('Documents/1/Pages/1.fpage'));
});
