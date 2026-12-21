import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  parseConditionalFormats,
  parseDataValidations,
  parseSheetProtection,
} from '../src/extras.ts';

/** テスト用の最小 worksheet XML を組み立てる。 */
function buildSheetXml(inner: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<sheetData/>
${inner}
</worksheet>`;
}

// ---------------------------------------------------------------------------
// 条件付き書式
// ---------------------------------------------------------------------------

test('条件付き書式: cfRule の属性と formula を読む', () => {
  const xml = buildSheetXml(
    '<conditionalFormatting sqref="A1:B2">' +
      '<cfRule type="cellIs" operator="greaterThan" priority="1" dxfId="0">' +
      '<formula>5</formula>' +
      '</cfRule>' +
      '</conditionalFormatting>',
  );
  assert.deepEqual(parseConditionalFormats(xml), [
    {
      sqref: 'A1:B2',
      type: 'cellIs',
      operator: 'greaterThan',
      formulas: ['5'],
      priority: 1,
      dxfId: 0,
    },
  ]);
});

test('条件付き書式: 1 ブロック内の複数 cfRule を展開する', () => {
  const xml = buildSheetXml(
    '<conditionalFormatting sqref="C1:C10">' +
      '<cfRule type="expression" priority="2"><formula>$C1&gt;10</formula></cfRule>' +
      '<cfRule type="colorScale" priority="3"/>' +
      '</conditionalFormatting>',
  );
  const rules = parseConditionalFormats(xml);
  assert.equal(rules.length, 2);
  assert.equal(rules[0]?.sqref, 'C1:C10');
  assert.equal(rules[0]?.type, 'expression');
  assert.equal(rules[0]?.operator, null);
  assert.deepEqual(rules[0]?.formulas, ['$C1>10']);
  assert.equal(rules[0]?.priority, 2);
  assert.equal(rules[0]?.dxfId, null);
  assert.equal(rules[1]?.type, 'colorScale');
  assert.deepEqual(rules[1]?.formulas, []);
});

test('条件付き書式: 複数ブロックと複数 formula を順に読む', () => {
  const xml = buildSheetXml(
    '<conditionalFormatting sqref="A1">' +
      '<cfRule type="cellIs" operator="between" priority="1">' +
      '<formula>1</formula><formula>10</formula>' +
      '</cfRule>' +
      '</conditionalFormatting>' +
      '<conditionalFormatting sqref="B1:B5">' +
      '<cfRule type="duplicateValues" priority="2" dxfId="4"/>' +
      '</conditionalFormatting>',
  );
  const rules = parseConditionalFormats(xml);
  assert.equal(rules.length, 2);
  assert.deepEqual(rules[0]?.formulas, ['1', '10']);
  assert.equal(rules[0]?.operator, 'between');
  assert.equal(rules[1]?.sqref, 'B1:B5');
  assert.equal(rules[1]?.dxfId, 4);
});

test('条件付き書式: 該当要素が無ければ空配列', () => {
  assert.deepEqual(parseConditionalFormats(buildSheetXml('')), []);
});

// ---------------------------------------------------------------------------
// データ検証
// ---------------------------------------------------------------------------

test('データ検証: list と formula1 / allowBlank / error / prompt を読む', () => {
  const xml = buildSheetXml(
    '<dataValidations count="1">' +
      '<dataValidation type="list" sqref="A1" allowBlank="1" error="選んでください" prompt="a,b,c から選択">' +
      '<formula1>"a,b,c"</formula1>' +
      '</dataValidation>' +
      '</dataValidations>',
  );
  assert.deepEqual(parseDataValidations(xml), [
    {
      sqref: 'A1',
      type: 'list',
      operator: null,
      formula1: '"a,b,c"',
      formula2: null,
      allowBlank: true,
      error: '選んでください',
      prompt: 'a,b,c から選択',
    },
  ]);
});

test('データ検証: 複数項目・operator・formula2・allowBlank 省略は false', () => {
  const xml = buildSheetXml(
    '<dataValidations count="2">' +
      '<dataValidation type="whole" operator="between" sqref="B2:B9">' +
      '<formula1>1</formula1><formula2>100</formula2>' +
      '</dataValidation>' +
      '<dataValidation type="date" operator="greaterThan" sqref="C1" allowBlank="0">' +
      '<formula1>DATE(2020,1,1)</formula1>' +
      '</dataValidation>' +
      '</dataValidations>',
  );
  const validations = parseDataValidations(xml);
  assert.equal(validations.length, 2);
  assert.equal(validations[0]?.type, 'whole');
  assert.equal(validations[0]?.operator, 'between');
  assert.equal(validations[0]?.formula1, '1');
  assert.equal(validations[0]?.formula2, '100');
  assert.equal(validations[0]?.allowBlank, false);
  assert.equal(validations[0]?.error, null);
  assert.equal(validations[0]?.prompt, null);
  assert.equal(validations[1]?.sqref, 'C1');
  assert.equal(validations[1]?.formula2, null);
  assert.equal(validations[1]?.allowBlank, false);
});

test('データ検証: 該当要素が無ければ空配列', () => {
  assert.deepEqual(parseDataValidations(buildSheetXml('')), []);
});

// ---------------------------------------------------------------------------
// シート保護
// ---------------------------------------------------------------------------

test('シート保護: sheet="1" と password を読む', () => {
  const xml = buildSheetXml('<sheetProtection sheet="1" password="CC1A"/>');
  assert.deepEqual(parseSheetProtection(xml), {
    protected: true,
    passwordHash: 'CC1A',
    sheet: true,
  });
});

test('シート保護: password 無しは null、sheet="0" は false', () => {
  const xml = buildSheetXml('<sheetProtection sheet="0" objects="1"/>');
  assert.deepEqual(parseSheetProtection(xml), {
    protected: true,
    passwordHash: null,
    sheet: false,
  });
});

test('シート保護: 要素が無ければ未保護', () => {
  assert.deepEqual(parseSheetProtection(buildSheetXml('')), {
    protected: false,
    passwordHash: null,
    sheet: false,
  });
});
