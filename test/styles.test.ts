import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseStyles, cellStyleId } from '../src/styles.ts';

/** テスト用の最小 styles.xml を組み立てる。 */
function buildStylesXml(opts: {
  numFmts?: string;
  fonts?: string;
  fills?: string;
  cellXfs: string;
}): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
${opts.numFmts !== undefined ? `<numFmts count="1">${opts.numFmts}</numFmts>` : ''}
<fonts count="1">${opts.fonts ?? '<font><sz val="11"/><name val="Calibri"/></font>'}</fonts>
<fills count="1">${opts.fills ?? '<fill><patternFill patternType="none"/></fill>'}</fills>
<borders count="1"><border/></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1">${opts.cellXfs}</cellXfs>
</styleSheet>`;
}

test('組み込み表示形式を解決する', () => {
  const xml = buildStylesXml({
    cellXfs:
      '<xf numFmtId="0"/><xf numFmtId="2"/><xf numFmtId="14"/><xf numFmtId="49"/>',
  });
  const { styles, byId } = parseStyles(xml);
  assert.equal(styles.length, 4);
  assert.equal(byId(0)?.formatCode, 'General');
  assert.equal(byId(1)?.formatCode, '0.00');
  assert.equal(byId(2)?.formatCode, 'm/d/yyyy');
  assert.equal(byId(3)?.formatCode, '@');
});

test('カスタム表示形式 (numFmtId=164) を読む', () => {
  const xml = buildStylesXml({
    numFmts: '<numFmt numFmtId="164" formatCode="#,##0.000"/>',
    cellXfs: '<xf numFmtId="164"/>',
  });
  const { byId } = parseStyles(xml);
  assert.equal(byId(0)?.numFmtId, 164);
  assert.equal(byId(0)?.formatCode, '#,##0.000');
});

test('カスタム表示形式は組み込みより優先される', () => {
  const xml = buildStylesXml({
    numFmts: '<numFmt numFmtId="2" formatCode="0.0"/>',
    cellXfs: '<xf numFmtId="2"/>',
  });
  const { byId } = parseStyles(xml);
  assert.equal(byId(0)?.formatCode, '0.0');
});

test('フォント属性 (太字・斜体・サイズ・名前・色) を読む', () => {
  const xml = buildStylesXml({
    fonts:
      '<font><sz val="11"/><name val="Calibri"/></font>' +
      '<font><b/><i/><sz val="14"/><name val="Arial"/><color rgb="FFFF0000"/></font>',
    cellXfs: '<xf fontId="0"/><xf fontId="1"/>',
  });
  const { byId } = parseStyles(xml);

  const plain = byId(0);
  assert.equal(plain?.bold, false);
  assert.equal(plain?.italic, false);
  assert.equal(plain?.fontSize, 11);
  assert.equal(plain?.fontName, 'Calibri');
  assert.equal(plain?.fontColor, null);

  const fancy = byId(1);
  assert.equal(fancy?.bold, true);
  assert.equal(fancy?.italic, true);
  assert.equal(fancy?.fontSize, 14);
  assert.equal(fancy?.fontName, 'Arial');
  assert.equal(fancy?.fontColor, 'FFFF0000');
});

test('<b val="0"/> は太字なしとして扱う', () => {
  const xml = buildStylesXml({
    fonts: '<font><b val="0"/><sz val="11"/><name val="Calibri"/></font>',
    cellXfs: '<xf fontId="0"/>',
  });
  const { byId } = parseStyles(xml);
  assert.equal(byId(0)?.bold, false);
});

test('塗りつぶし色 (patternFill fgColor) を読む', () => {
  const xml = buildStylesXml({
    fills:
      '<fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill>',
    cellXfs: '<xf fillId="0"/><xf fillId="1"/>',
  });
  const { byId } = parseStyles(xml);
  assert.equal(byId(0)?.fillColor, null);
  assert.equal(byId(1)?.fillColor, 'FFFFFF00');
});

test('xf 属性の欠損は既定値になる', () => {
  const xml = buildStylesXml({ cellXfs: '<xf/>' });
  const { byId } = parseStyles(xml);
  const s = byId(0);
  assert.equal(s?.numFmtId, 0);
  assert.equal(s?.formatCode, 'General');
  assert.equal(s?.fontId, 0);
  assert.equal(s?.fillId, 0);
  assert.equal(s?.borderId, 0);
  assert.equal(s?.bold, false);
  assert.equal(s?.fontSize, 11);
  assert.equal(s?.fontName, 'Calibri');
  assert.equal(s?.fontColor, null);
  assert.equal(s?.fillColor, null);
});

test('byId は範囲外で undefined を返す', () => {
  const xml = buildStylesXml({ cellXfs: '<xf/>' });
  const { byId } = parseStyles(xml);
  assert.equal(byId(1), undefined);
  assert.equal(byId(99), undefined);
  assert.equal(byId(-1), undefined);
});

test('cellStyleId は s 属性を数値で返す', () => {
  assert.equal(cellStyleId({ r: 'A1', s: '3' }), 3);
  assert.equal(cellStyleId({ r: 'A1', s: '0' }), 0);
  assert.equal(cellStyleId({ r: 'A1' }), 0);
  assert.equal(cellStyleId({ r: 'A1', s: '' }), 0);
  assert.equal(cellStyleId({ r: 'A1', s: 'abc' }), 0);
  assert.equal(cellStyleId({ r: 'A1', s: '-2' }), 0);
});
