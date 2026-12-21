import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/workbook.ts';
import { XlError } from '../src/value.ts';
import { toMarkdown, toSpreadsheetML, toTsv } from '../src/export2.ts';

/** 特殊文字・エラーを含む 1 シートのワークブック。 */
function makeWorkbook(): Workbook {
  const wb = new Workbook();
  const s = wb.addSheet('Sheet1');
  s.set('A1', 'Name');
  s.set('B1', 'Value');
  s.set('A2', 'pipe|here');
  s.set('B2', 'line1\nline2');
  s.set('C2', new XlError('#DIV/0!'));
  return wb;
}

// ---------------------------------------------------------------- Markdown

test('toMarkdown: 見出し・ヘッダー行・区切り線・値', () => {
  const md = toMarkdown(makeWorkbook());
  assert.ok(md.startsWith('## Sheet1'));
  assert.ok(md.includes('| Name | Value |  |'));
  assert.ok(md.includes('| --- | --- | --- |'));
  assert.ok(md.includes('| pipe\\|here | line1<br>line2 | #DIV/0! |'));
});

test('toMarkdown: 空セルは空欄、エラーはコード文字列', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 1);
  s.set('C1', new XlError('#N/A'));
  const md = toMarkdown(wb);
  assert.ok(md.includes('| 1 |  | #N/A |'));
});

test('toMarkdown: 複数シートを順に出力し、sheet オプションで絞れる', () => {
  const wb = makeWorkbook();
  wb.addSheet('Other').set('A1', 99);
  const all = toMarkdown(wb);
  assert.ok(all.includes('## Sheet1'));
  assert.ok(all.includes('## Other'));
  assert.ok(all.indexOf('## Sheet1') < all.indexOf('## Other'));
  assert.ok(all.includes('| 99 |'));

  const only = toMarkdown(wb, { sheet: 'Other' });
  assert.ok(!only.includes('## Sheet1'));
  assert.ok(only.includes('## Other'));
  assert.equal(toMarkdown(wb, { sheet: 'Missing' }), '');
});

test('toMarkdown: 空シートは見出しのみでテーブルなし', () => {
  const wb = new Workbook();
  wb.addSheet('Empty');
  assert.equal(toMarkdown(wb), '## Empty');
});

// ---------------------------------------------------------------- TSV

test('toTsv: タブ区切り・CRLF・末尾の空列', () => {
  const tsv = toTsv(makeWorkbook());
  assert.equal(tsv, 'Name\tValue\t\r\npipe|here\t"line1\nline2"\t#DIV/0!');
});

test('toTsv: タブ・ダブルクォートを含むセルはクォートしてエスケープ', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 'a\tb');
  s.set('B1', 'say "hi"');
  assert.equal(toTsv(wb), '"a\tb"\t"say ""hi"""');
});

test('toTsv: sheet オプションと複数シートの連結', () => {
  const wb = new Workbook();
  wb.addSheet('S1').set('A1', 'x');
  wb.addSheet('S2').set('A1', 'y');
  assert.equal(toTsv(wb), 'x\r\n\r\ny');
  assert.equal(toTsv(wb, { sheet: 'S2' }), 'y');
  assert.equal(toTsv(wb, { sheet: 'Missing' }), '');
});

// ------------------------------------------------------- SpreadsheetML

test('toSpreadsheetML: 宣言・名前空間・Worksheet/Table/Row/Cell/Data', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  const xml = toSpreadsheetML(wb);
  assert.ok(xml.startsWith('<?xml version="1.0"?>'));
  assert.ok(xml.includes('xmlns="urn:schemas-microsoft-com:office:spreadsheet"'));
  assert.ok(xml.includes('xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"'));
  assert.ok(xml.includes('<Worksheet ss:Name="Sheet1">'));
  assert.ok(xml.includes('<Table>'));
  assert.ok(xml.includes('<Row>'));
  assert.ok(xml.includes('<Cell><Data ss:Type="Number">1</Data></Cell>'));
  assert.ok(xml.trimEnd().endsWith('</Workbook>'));
});

test('toSpreadsheetML: 型 (Number/String/Boolean/Error) と XML エスケープ', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Sheet1');
  s.set('A1', 1);
  s.set('B1', `a & b < c > "d" 'e'`);
  s.set('A2', true);
  s.set('B2', new XlError('#DIV/0!'));
  const xml = toSpreadsheetML(wb);
  assert.ok(xml.includes('<Data ss:Type="Number">1</Data>'));
  assert.ok(
    xml.includes(
      '<Data ss:Type="String">a &amp; b &lt; c &gt; &quot;d&quot; &apos;e&apos;</Data>',
    ),
  );
  assert.ok(xml.includes('<Data ss:Type="Boolean">1</Data>'));
  assert.ok(xml.includes('<Data ss:Type="Error">#DIV/0!</Data>'));
});

test('toSpreadsheetML: 数式は ss:Formula で R1C1 に変換される', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Sheet1');
  s.set('C1', 3);
  s.setFormula('C1', '=SUM($A$1:$A$2)');
  const xml = toSpreadsheetML(wb);
  assert.ok(
    xml.includes('<Cell ss:Formula="=SUM(R1C1:R2C1)"><Data ss:Type="Number">3</Data></Cell>'),
  );
});

test('toSpreadsheetML: 相対参照は基準セルからのオフセットになる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Sheet1');
  s.set('D3', 1);
  s.setFormula('D3', '=A1+B2');
  const xml = toSpreadsheetML(wb);
  assert.ok(xml.includes('ss:Formula="=R[-2]C[-3]+R[-1]C[-2]"'));
});

test('toSpreadsheetML: 空セルは <Cell/> で位置を保ち、シート名をエスケープ', () => {
  const wb = new Workbook();
  const s = wb.addSheet('A&B');
  s.set('A1', 1);
  s.set('C1', 3);
  const xml = toSpreadsheetML(wb);
  assert.ok(xml.includes('<Worksheet ss:Name="A&amp;B">'));
  assert.ok(xml.includes('<Cell><Data ss:Type="Number">1</Data></Cell>'));
  assert.ok(xml.includes('<Cell/>'));
  assert.ok(xml.includes('<Cell><Data ss:Type="Number">3</Data></Cell>'));
});
