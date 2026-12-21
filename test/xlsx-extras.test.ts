import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/workbook.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';
import { parseXml, readZip } from '../src/xlsx.ts';
import type { XmlElement } from '../src/xlsx.ts';
import {
  parseConditionalFormats,
  parseDataValidations,
  parseSheetProtection,
} from '../src/extras.ts';

// ---------------------------------------------------------------------------
// ヘルパ
// ---------------------------------------------------------------------------

/** ワークブックを書き出して ZIP エントリを取り出す。 */
function writeAndUnzip(build: (wb: Workbook) => void): Map<string, Buffer> {
  const wb = new Workbook();
  build(wb);
  return readZip(writeXlsxBuffer(wb));
}

/** ZIP から UTF-8 テキストを取り出す。無ければ例外。 */
function textPart(zip: Map<string, Buffer>, name: string): string {
  const part = zip.get(name);
  assert.ok(part, `${name} が見つからない`);
  return part.toString('utf8');
}

function childElements(el: XmlElement, name?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c !== 'string' && (name === undefined || c.name === name)) out.push(c);
  }
  return out;
}

function collectElements(el: XmlElement, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c === 'string') continue;
    if (c.name === name) out.push(c);
    out.push(...collectElements(c, name));
  }
  return out;
}

function textContent(el: XmlElement): string {
  let out = '';
  for (const c of el.children) out += typeof c === 'string' ? c : textContent(c);
  return out;
}

// ---------------------------------------------------------------------------
// 付加情報のラウンドトリップ
// ---------------------------------------------------------------------------

test('条件付き書式・データ検証・保護を書き出して読み戻せる', () => {
  const zip = writeAndUnzip((wb) => {
    const sheet = wb.addSheet('Sheet1');
    sheet.set('A1', 1);
    sheet.addConditionalFormat({
      sqref: 'A1:A10',
      type: 'cellIs',
      operator: 'greaterThan',
      formulas: ['5'],
      priority: 1,
      dxfId: 0,
    });
    sheet.addConditionalFormat({
      sqref: 'B1:B10',
      type: 'expression',
      formulas: ['$B1>10', '$B1<20'],
      priority: 2,
    });
    sheet.addDataValidation({
      sqref: 'C1:C10',
      type: 'list',
      formula1: '"red,green,blue"',
      allowBlank: true,
      error: 'invalid',
      prompt: 'choose',
    });
    sheet.addDataValidation({
      sqref: 'D1',
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '9',
    });
    sheet.setProtection({ sheet: true, passwordHash: 'ABCD' });
  });

  const sheetXml = textPart(zip, 'xl/worksheets/sheet1.xml');

  assert.deepEqual(parseConditionalFormats(sheetXml), [
    {
      sqref: 'A1:A10',
      type: 'cellIs',
      operator: 'greaterThan',
      formulas: ['5'],
      priority: 1,
      dxfId: 0,
    },
    {
      sqref: 'B1:B10',
      type: 'expression',
      operator: null,
      formulas: ['$B1>10', '$B1<20'],
      priority: 2,
      dxfId: null,
    },
  ]);

  assert.deepEqual(parseDataValidations(sheetXml), [
    {
      sqref: 'C1:C10',
      type: 'list',
      operator: null,
      formula1: '"red,green,blue"',
      formula2: null,
      allowBlank: true,
      error: 'invalid',
      prompt: 'choose',
    },
    {
      sqref: 'D1',
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '9',
      allowBlank: false,
      error: null,
      prompt: null,
    },
  ]);

  assert.deepEqual(parseSheetProtection(sheetXml), {
    protected: true,
    passwordHash: 'ABCD',
    sheet: true,
  });
});

test('要素順: sheetProtection -> conditionalFormatting -> dataValidations -> hyperlinks', () => {
  const zip = writeAndUnzip((wb) => {
    const sheet = wb.addSheet('Sheet1');
    sheet.set('A1', 1);
    sheet.addConditionalFormat({ sqref: 'A1', type: 'expression', formulas: ['1'], priority: 1 });
    sheet.addDataValidation({ sqref: 'A1', type: 'list', formula1: '"x"' });
    sheet.addHyperlink({ ref: 'A1', target: 'https://example.com' });
    sheet.setProtection({ sheet: true });
  });

  const sheetXml = textPart(zip, 'xl/worksheets/sheet1.xml');
  const order = [
    sheetXml.indexOf('<sheetData>'),
    sheetXml.indexOf('<sheetProtection'),
    sheetXml.indexOf('<conditionalFormatting'),
    sheetXml.indexOf('<dataValidations'),
    sheetXml.indexOf('<hyperlinks'),
  ];
  for (let i = 0; i < order.length; i++) {
    assert.ok(order[i]! >= 0, `要素 ${i} が無い`);
    if (i > 0) assert.ok(order[i - 1]! < order[i]!, `要素順が不正: ${order.join(',')}`);
  }
});

// ---------------------------------------------------------------------------
// コメント
// ---------------------------------------------------------------------------

test('コメント: パーツ・内容・legacyDrawing・リレーションが生成される', () => {
  const zip = writeAndUnzip((wb) => {
    const sheet = wb.addSheet('Sheet1');
    sheet.set('A1', 1);
    sheet.addComment({ ref: 'A1', author: 'Alice', text: 'first comment' });
    sheet.addComment({ ref: 'B2', author: 'Bob', text: 'second & <comment>' });
  });

  const commentsXml = textPart(zip, 'xl/comments1.xml');
  const root = parseXml(commentsXml);
  assert.equal(root.name, 'comments');
  const comments = collectElements(root, 'comment');
  assert.deepEqual(comments.map((c) => c.attrs.ref), ['A1', 'B2']);
  assert.deepEqual(
    comments.map((c) => textContent(childElements(c, 'text')[0]!)),
    ['first comment', 'second & <comment>'],
  );

  const sheetXml = textPart(zip, 'xl/worksheets/sheet1.xml');
  const legacy = collectElements(parseXml(sheetXml), 'legacyDrawing')[0];
  assert.ok(legacy, 'legacyDrawing が無い');

  const relsXml = textPart(zip, 'xl/worksheets/_rels/sheet1.xml.rels');
  const rels = collectElements(parseXml(relsXml), 'Relationship');
  const commentRel = rels.find((r) => r.attrs.Type?.endsWith('/comments'));
  assert.ok(commentRel, 'comments のリレーションが無い');
  assert.equal(commentRel.attrs.Target, '../comments1.xml');
  // legacyDrawing は VML drawing を指す (Excel がコメントを表示するために必要)
  const vmlRel = rels.find((r) => r.attrs.Type?.endsWith('/vmlDrawing'));
  assert.ok(vmlRel, 'vmlDrawing のリレーションが無い');
  assert.equal(vmlRel.attrs.Target, '../drawings/vmlDrawing1.vml');
  assert.equal(legacy.attrs['r:id'], vmlRel.attrs.Id);

  const contentTypes = textPart(zip, '[Content_Types].xml');
  assert.match(contentTypes, /PartName="\/xl\/comments1\.xml"/);
});

test('コメント: 2 番目のシートは comments2.xml になる', () => {
  const zip = writeAndUnzip((wb) => {
    wb.addSheet('First').set('A1', 1);
    const second = wb.addSheet('Second');
    second.addComment({ ref: 'A1', author: 'A', text: 'second sheet' });
  });

  assert.equal(zip.has('xl/comments1.xml'), false);
  assert.ok(zip.has('xl/comments2.xml'));
  assert.match(textPart(zip, 'xl/comments2.xml'), /second sheet/);
  assert.match(textPart(zip, 'xl/worksheets/_rels/sheet2.xml.rels'), /comments2\.xml/);
});

// ---------------------------------------------------------------------------
// ハイパーリンク
// ---------------------------------------------------------------------------

test('ハイパーリンク: シート XML と rels (外部のみ) が生成される', () => {
  const zip = writeAndUnzip((wb) => {
    const sheet = wb.addSheet('Sheet1');
    sheet.addHyperlink({ ref: 'A1', target: 'https://example.com', display: 'example' });
    sheet.addHyperlink({ ref: 'A2', target: '#Sheet1!B2' });
    sheet.addHyperlink({ ref: 'A3', target: 'mailto:a@example.com' });
  });

  const sheetXml = textPart(zip, 'xl/worksheets/sheet1.xml');
  const links = collectElements(parseXml(sheetXml), 'hyperlink');
  assert.equal(links.length, 3);
  assert.equal(links[0]!.attrs['r:id'], 'rId1');
  assert.equal(links[0]!.attrs.display, 'example');
  assert.equal(links[1]!.attrs.location, 'Sheet1!B2');
  assert.equal(links[1]!.attrs['r:id'], undefined);
  assert.equal(links[2]!.attrs['r:id'], 'rId2');

  const rels = collectElements(
    parseXml(textPart(zip, 'xl/worksheets/_rels/sheet1.xml.rels')),
    'Relationship',
  );
  assert.equal(rels.length, 2);
  assert.deepEqual(
    rels.map((r) => [r.attrs.Id, r.attrs.Target, r.attrs.TargetMode]),
    [
      ['rId1', 'https://example.com', 'External'],
      ['rId2', 'mailto:a@example.com', 'External'],
    ],
  );
});

// ---------------------------------------------------------------------------
// 付加情報なし
// ---------------------------------------------------------------------------

test('付加情報が無ければパーツも要素も生成されない', () => {
  const zip = writeAndUnzip((wb) => {
    wb.addSheet('Sheet1').set('A1', 'value');
  });

  assert.equal(zip.has('xl/comments1.xml'), false);
  assert.equal(zip.has('xl/worksheets/_rels/sheet1.xml.rels'), false);

  const sheetXml = textPart(zip, 'xl/worksheets/sheet1.xml');
  for (const tag of [
    'conditionalFormatting',
    'dataValidations',
    'sheetProtection',
    'hyperlinks',
    'legacyDrawing',
  ]) {
    assert.equal(sheetXml.includes(`<${tag}`), false, `${tag} が出てしまっている`);
  }
  assert.equal(textPart(zip, '[Content_Types].xml').includes('/xl/comments'), false);
});

// ---------------------------------------------------------------------------
// Sheet の API
// ---------------------------------------------------------------------------

test('Sheet のゲッターはコピーを返し、元のデータを書き換えられない', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Sheet1');

  sheet.addComment({ ref: 'A1', author: 'A', text: 'original' });
  const comments = sheet.comments;
  comments[0]!.text = 'mutated';
  assert.equal(sheet.comments[0]!.text, 'original');

  sheet.addConditionalFormat({ sqref: 'A1', type: 'expression', formulas: ['1'], priority: 1 });
  const rules = sheet.conditionalFormats;
  rules[0]!.formulas.push('2');
  assert.deepEqual(sheet.conditionalFormats[0]!.formulas, ['1']);

  assert.equal(sheet.protection, undefined);
  sheet.setProtection({ sheet: true });
  const protection = sheet.protection;
  assert.equal(protection?.sheet, true);
  protection!.sheet = false;
  assert.equal(sheet.protection?.sheet, true);
});
