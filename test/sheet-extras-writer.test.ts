import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseXml } from '../src/xlsx.ts';
import type { XmlElement } from '../src/xlsx.ts';
import {
  renderCommentsXml,
  renderHyperlinksXml,
  renderHyperlinksRels,
  renderConditionalFormattingXml,
  renderDataValidationsXml,
  renderSheetProtectionXml,
} from '../src/sheet-extras-writer.ts';

// ---------------------------------------------------------------------------
// XML 読み戻しヘルパ
// ---------------------------------------------------------------------------

function childElements(el: XmlElement, name?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c !== 'string' && (name === undefined || c.name === name)) out.push(c);
  }
  return out;
}

function child(el: XmlElement, name: string): XmlElement {
  const found = childElements(el, name)[0];
  assert.ok(found, `<${name}> が見つからない`);
  return found;
}

function textContent(el: XmlElement): string {
  let out = '';
  for (const c of el.children) out += typeof c === 'string' ? c : textContent(c);
  return out;
}

/** 複数ルートの断片を 1 つの要素で包んでパースする。 */
function parseFragment(fragment: string): XmlElement {
  return parseXml(`<root>${fragment}</root>`);
}

// ---------------------------------------------------------------------------
// コメント
// ---------------------------------------------------------------------------

test('コメント: authors を重複排除し authorId を割り当てる', () => {
  const xml = renderCommentsXml([
    { ref: 'A1', author: 'Alice', text: 'first' },
    { ref: 'B2', author: 'Bob', text: 'second' },
    { ref: 'C3', author: 'Alice', text: 'third' },
  ]);
  const root = parseXml(xml);
  assert.equal(root.name, 'comments');
  assert.equal(root.attrs.xmlns, 'http://schemas.openxmlformats.org/spreadsheetml/2006/main');

  const authors = childElements(child(root, 'authors'), 'author').map(textContent);
  assert.deepEqual(authors, ['Alice', 'Bob']);

  const comments = childElements(child(root, 'commentList'), 'comment');
  assert.deepEqual(comments.map((c) => c.attrs.ref), ['A1', 'B2', 'C3']);
  assert.deepEqual(comments.map((c) => c.attrs.authorId), ['0', '1', '0']);
  assert.deepEqual(comments.map((c) => textContent(child(c, 'text'))), ['first', 'second', 'third']);
});

test('コメント: 空配列なら空文字列', () => {
  assert.equal(renderCommentsXml([]), '');
});

test('コメント: 特殊文字をエスケープして読み戻せる', () => {
  const author = 'A & B <x>';
  const text = '1 < 2 & "q" \'s\' > 0';
  const root = parseXml(renderCommentsXml([{ ref: 'A1', author, text }]));
  assert.equal(textContent(child(child(root, 'authors'), 'author')), author);
  assert.equal(textContent(child(child(root, 'commentList'), 'comment')), text);
});

test('コメント: 改行を含むテキストは xml:space="preserve" になる', () => {
  const root = parseXml(renderCommentsXml([{ ref: 'A1', author: 'A', text: 'line1\nline2' }]));
  const t = child(child(child(child(root, 'commentList'), 'comment'), 'text'), 't');
  assert.equal(t.attrs['xml:space'], 'preserve');
  assert.equal(textContent(t), 'line1\nline2');
});

test('コメント: legacyDrawingRelId を渡すと r:id 参照が付く', () => {
  const root = parseXml(renderCommentsXml([{ ref: 'A1', author: 'A', text: 'x' }], 'rId5'));
  assert.equal(root.attrs['xmlns:r'], 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
  assert.equal(child(root, 'legacyDrawing').attrs['r:id'], 'rId5');
});

test('コメント: legacyDrawingRelId が無ければ legacyDrawing は出ない', () => {
  const root = parseXml(renderCommentsXml([{ ref: 'A1', author: 'A', text: 'x' }]));
  assert.equal(childElements(root, 'legacyDrawing').length, 0);
  assert.equal(root.attrs['xmlns:r'], undefined);
});

// ---------------------------------------------------------------------------
// ハイパーリンク
// ---------------------------------------------------------------------------

test('ハイパーリンク: 外部リンクに rId、内部リンクに location を振る', () => {
  const root = parseXml(
    renderHyperlinksXml([
      { ref: 'A1', target: 'https://example.com/?a=1&b=2', display: 'Example' },
      { ref: 'B2', target: '#Sheet2!A1' },
      { ref: 'C3', target: 'https://x.test/' },
    ]),
  );
  assert.equal(root.name, 'hyperlinks');
  const links = childElements(root, 'hyperlink');
  assert.equal(links.length, 3);

  assert.equal(links[0]!.attrs.ref, 'A1');
  assert.equal(links[0]!.attrs['r:id'], 'rId1');
  assert.equal(links[0]!.attrs.display, 'Example');
  assert.equal(links[0]!.attrs.location, undefined);

  assert.equal(links[1]!.attrs.ref, 'B2');
  assert.equal(links[1]!.attrs.location, 'Sheet2!A1');
  assert.equal(links[1]!.attrs['r:id'], undefined);

  assert.equal(links[2]!.attrs.ref, 'C3');
  assert.equal(links[2]!.attrs['r:id'], 'rId2');
});

test('ハイパーリンク: 空配列なら空文字列', () => {
  assert.equal(renderHyperlinksXml([]), '');
  assert.equal(renderHyperlinksRels([]), '');
});

test('ハイパーリンク rels: 外部リンクのみを同じ rId で出力する', () => {
  const fragment = renderHyperlinksRels([
    { ref: 'A1', target: 'https://example.com/?a=1&b=2' },
    { ref: 'B2', target: '#Sheet2!A1' },
    { ref: 'C3', target: 'https://x.test/' },
  ]);
  const root = parseXml(`<Relationships>${fragment}</Relationships>`);
  const rels = childElements(root, 'Relationship');
  assert.equal(rels.length, 2);
  assert.equal(rels[0]!.attrs.Id, 'rId1');
  assert.equal(rels[0]!.attrs.Target, 'https://example.com/?a=1&b=2');
  assert.equal(rels[0]!.attrs.TargetMode, 'External');
  assert.equal(rels[1]!.attrs.Id, 'rId2');
  assert.equal(rels[1]!.attrs.Target, 'https://x.test/');
});

test('ハイパーリンク rels: 内部リンクだけなら空文字列', () => {
  assert.equal(renderHyperlinksRels([{ ref: 'A1', target: '#Sheet1!A1' }]), '');
});

// ---------------------------------------------------------------------------
// 条件付き書式
// ---------------------------------------------------------------------------

test('条件付き書式: sqref ごとにまとめ、属性と formula を書く', () => {
  const root = parseFragment(
    renderConditionalFormattingXml([
      { sqref: 'A1:B2', type: 'cellIs', operator: 'greaterThan', formulas: ['5'], priority: 1, dxfId: 0 },
      { sqref: 'C1', type: 'expression', formulas: ['$C1>10'], priority: 2 },
      { sqref: 'A1:B2', type: 'colorScale', formulas: [], priority: 3 },
    ]),
  );
  const blocks = childElements(root, 'conditionalFormatting');
  assert.equal(blocks.length, 2);
  assert.equal(blocks[0]!.attrs.sqref, 'A1:B2');
  assert.equal(blocks[1]!.attrs.sqref, 'C1');

  const firstRules = childElements(blocks[0]!, 'cfRule');
  assert.equal(firstRules.length, 2);
  assert.equal(firstRules[0]!.attrs.type, 'cellIs');
  assert.equal(firstRules[0]!.attrs.operator, 'greaterThan');
  assert.equal(firstRules[0]!.attrs.priority, '1');
  assert.equal(firstRules[0]!.attrs.dxfId, '0');
  assert.equal(textContent(child(firstRules[0]!, 'formula')), '5');

  const secondRule = childElements(blocks[0]!, 'cfRule')[1]!;
  assert.equal(secondRule.attrs.type, 'colorScale');
  assert.equal(secondRule.attrs.operator, undefined);
  assert.equal(secondRule.attrs.dxfId, undefined);
  assert.equal(childElements(secondRule, 'formula').length, 0);

  const expression = childElements(blocks[1]!, 'cfRule')[0]!;
  assert.equal(expression.attrs.type, 'expression');
  assert.equal(expression.attrs.priority, '2');
  assert.equal(textContent(child(expression, 'formula')), '$C1>10');
});

test('条件付き書式: 空配列なら空文字列', () => {
  assert.equal(renderConditionalFormattingXml([]), '');
});

test('条件付き書式: 数式の特殊文字をエスケープする', () => {
  const root = parseFragment(
    renderConditionalFormattingXml([
      { sqref: 'A1', type: 'expression', formulas: ['AND($A1<5,$B1>"x"&"y")'], priority: 1 },
    ]),
  );
  const rule = child(child(root, 'conditionalFormatting'), 'cfRule');
  assert.equal(textContent(child(rule, 'formula')), 'AND($A1<5,$B1>"x"&"y")');
});

// ---------------------------------------------------------------------------
// データ検証
// ---------------------------------------------------------------------------

test('データ検証: count と属性・formula1/2 を書く', () => {
  const root = parseXml(
    renderDataValidationsXml([
      {
        sqref: 'A1:A10',
        type: 'list',
        formula1: '"yes,no"',
        allowBlank: true,
        error: 'Invalid value',
        prompt: 'Pick one',
      },
      { sqref: 'B1', type: 'whole', operator: 'between', formula1: '1', formula2: '10' },
    ]),
  );
  assert.equal(root.attrs.count, '2');
  const defs = childElements(root, 'dataValidation');
  assert.equal(defs.length, 2);

  assert.equal(defs[0]!.attrs.sqref, 'A1:A10');
  assert.equal(defs[0]!.attrs.type, 'list');
  assert.equal(defs[0]!.attrs.allowBlank, '1');
  assert.equal(defs[0]!.attrs.error, 'Invalid value');
  assert.equal(defs[0]!.attrs.prompt, 'Pick one');
  assert.equal(textContent(child(defs[0]!, 'formula1')), '"yes,no"');
  assert.equal(childElements(defs[0]!, 'formula2').length, 0);

  assert.equal(defs[1]!.attrs.operator, 'between');
  assert.equal(defs[1]!.attrs.allowBlank, undefined);
  assert.equal(textContent(child(defs[1]!, 'formula1')), '1');
  assert.equal(textContent(child(defs[1]!, 'formula2')), '10');
});

test('データ検証: 数式が無ければ自己終了タグ', () => {
  const root = parseXml(renderDataValidationsXml([{ sqref: 'A1', type: 'any' }]));
  const def = child(root, 'dataValidation');
  assert.equal(def.attrs.sqref, 'A1');
  assert.equal(def.attrs.type, 'any');
  assert.equal(def.children.length, 0);
});

test('データ検証: 空配列なら空文字列', () => {
  assert.equal(renderDataValidationsXml([]), '');
});

test('データ検証: allowBlank=false は 0 になり、error/prompt をエスケープする', () => {
  const root = parseXml(
    renderDataValidationsXml([
      { sqref: 'A1', type: 'textLength', allowBlank: false, error: 'a & b < c', prompt: '"q"' },
    ]),
  );
  const def = child(root, 'dataValidation');
  assert.equal(def.attrs.allowBlank, '0');
  assert.equal(def.attrs.error, 'a & b < c');
  assert.equal(def.attrs.prompt, '"q"');
});

// ---------------------------------------------------------------------------
// シート保護
// ---------------------------------------------------------------------------

test('シート保護: sheet=1 と password を書く', () => {
  const root = parseXml(renderSheetProtectionXml({ sheet: true, passwordHash: 'ABCD' }));
  assert.equal(root.name, 'sheetProtection');
  assert.equal(root.attrs.sheet, '1');
  assert.equal(root.attrs.password, 'ABCD');
});

test('シート保護: sheet=false は 0、パスワード無しなら属性も無し', () => {
  const root = parseXml(renderSheetProtectionXml({ sheet: false }));
  assert.equal(root.attrs.sheet, '0');
  assert.equal(root.attrs.password, undefined);
});

test('シート保護: パスワードのみなら sheet=1 になる', () => {
  const root = parseXml(renderSheetProtectionXml({ passwordHash: 'XYZ' }));
  assert.equal(root.attrs.sheet, '1');
  assert.equal(root.attrs.password, 'XYZ');
});

test('シート保護: 指定が無ければ空文字列', () => {
  assert.equal(renderSheetProtectionXml({}), '');
});

test('シート保護: passwordHash の特殊文字をエスケープする', () => {
  const root = parseXml(renderSheetProtectionXml({ passwordHash: 'A&B<C>' }));
  assert.equal(root.attrs.password, 'A&B<C>');
});
