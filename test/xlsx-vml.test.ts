import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, writeXlsxBuffer } from '../src/index.ts';
import { readZip } from '../src/xlsx.ts';

test('コメントを書くと VML drawing が生成される', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 1);
  s.set('B3', 2);
  s.addComment({ ref: 'A1', author: 'me', text: 'note' });
  s.addComment({ ref: 'B3', author: 'other', text: 'second' });

  const zip = readZip(writeXlsxBuffer(wb));
  const vml = zip.get('xl/drawings/vmlDrawing1.vml');
  assert.ok(vml, 'vmlDrawing1.vml が存在する');
  const text = vml!.toString('utf8');
  assert.ok(text.includes('ObjectType="Note"'));
  assert.ok(text.includes('<x:Row>0</x:Row>'));
  assert.ok(text.includes('<x:Column>0</x:Column>'));
  assert.ok(text.includes('<x:Row>2</x:Row>'));
  assert.ok(text.includes('<x:Column>1</x:Column>'));

  const sheetXml = zip.get('xl/worksheets/sheet1.xml')!.toString('utf8');
  assert.match(sheetXml, /<legacyDrawing r:id="rId\d+"\/>/);

  const rels = zip.get('xl/worksheets/_rels/sheet1.xml.rels')!.toString('utf8');
  assert.ok(rels.includes('vmlDrawing1.vml'));
  assert.ok(rels.includes('comments1.xml'));

  const contentTypes = zip.get('[Content_Types].xml')!.toString('utf8');
  assert.ok(contentTypes.includes('Extension="vml"'));
});

test('コメントがなければ VML は生成されない', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 1);
  const zip = readZip(writeXlsxBuffer(wb));
  assert.equal(zip.get('xl/drawings/vmlDrawing1.vml'), undefined);
  const sheetXml = zip.get('xl/worksheets/sheet1.xml')!.toString('utf8');
  assert.ok(!sheetXml.includes('legacyDrawing'));
});
