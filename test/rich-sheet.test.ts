import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Sheet } from '../src/sheet.ts';
import type { RichTextRun } from '../src/sheet.ts';
import { Workbook } from '../src/workbook.ts';
import { readXlsxBuffer, readZip } from '../src/xlsx.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';

/** ワークブックを書き出して読み戻す。 */
function roundTrip(build: (wb: Workbook) => void): ReturnType<typeof readXlsxBuffer> {
  const wb = new Workbook();
  build(wb);
  const buf = writeXlsxBuffer(wb);
  return readXlsxBuffer(buf);
}

test('リッチテキスト: 部分書式 (太字・色・サイズ) がラウンドトリップする', () => {
  const runs: RichTextRun[] = [
    { text: 'Hello ', bold: true, size: 14, color: 'FF0000' },
    { text: 'World', italic: true, underline: true, font: 'Arial' },
    { text: '!' },
  ];
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('Rich');
    sheet.set('A1', 'Hello World!');
    sheet.setRichText('A1', runs);
  });

  assert.deepEqual(result.sheet.getRichText('A1'), runs);
  // 値自体は連結テキストのまま
  assert.equal(result.sheet.get('A1'), 'Hello World!');
  // 通常の <t> は 1 つの run として読まれる
  const plain = roundTrip((wb) => {
    wb.addSheet('Plain').set('B2', 'plain text');
  });
  assert.deepEqual(plain.sheet.getRichText('B2'), [{ text: 'plain text' }]);
});

test('リッチテキスト: Sheet は runs をコピーして保持する', () => {
  const sheet = new Sheet('S');
  const runs: RichTextRun[] = [{ text: 'abc', bold: true }];
  sheet.setRichText('$a$1', runs);
  runs[0]!.text = 'changed';
  assert.deepEqual(sheet.getRichText('A1'), [{ text: 'abc', bold: true }]);
  const got = sheet.getRichText('A1')!;
  got[0]!.bold = false;
  assert.deepEqual(sheet.getRichText('A1'), [{ text: 'abc', bold: true }]);
  assert.deepEqual(sheet.richTextEntries(), [['A1', [{ text: 'abc', bold: true }]]]);
  assert.equal(sheet.getRichText('Z9'), undefined);
});

test('テーマ: xl/theme/theme1.xml がラウンドトリップする', () => {
  const theme =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test">' +
    '<a:themeElements><a:clrScheme name="Test"><a:dk1><a:sysClr val="windowText"/></a:dk1></a:clrScheme></a:themeElements>' +
    '</a:theme>';
  const result = roundTrip((wb) => {
    wb.addSheet('T').set('A1', 1);
    wb.setTheme(theme);
  });
  assert.equal(result.workbook.getTheme(), theme);
  // パーツが実際に zip に含まれる
  const buf = writeXlsxBuffer((() => {
    const wb = new Workbook();
    wb.addSheet('T');
    wb.setTheme(theme);
    return wb;
  })());
  assert.ok(readZip(buf).has('xl/theme/theme1.xml'));

  // 未設定なら undefined
  assert.equal(roundTrip((wb) => wb.addSheet('T')).workbook.getTheme(), undefined);
});

test('オートフィルタ: 範囲がラウンドトリップし、解除できる', () => {
  const result = roundTrip((wb) => {
    wb.addSheet('F').setAutoFilter('A1:C3');
  });
  assert.equal(result.sheet.getAutoFilter(), 'A1:C3');

  const cleared = roundTrip((wb) => {
    const sheet = wb.addSheet('F');
    sheet.setAutoFilter('B2:D9');
    sheet.setAutoFilter(undefined);
  });
  assert.equal(cleared.sheet.getAutoFilter(), undefined);

  // 範囲は正規化される ($ や小文字は落ちる)
  const sheet = new Sheet('S');
  sheet.setAutoFilter('$b$2:d$9');
  assert.equal(sheet.getAutoFilter(), 'B2:D9');
});

test('autofitColumns: 内容の最大長に応じて列幅が変わる', () => {
  const sheet = new Sheet('S');
  sheet.set('A1', 'x');
  sheet.set('A2', 'ab');
  sheet.set('B1', 'a much longer piece of text');
  sheet.set('B2', 123);
  sheet.autofitColumns();

  const a = sheet.getColumnWidth(0)!;
  const b = sheet.getColumnWidth(1)!;
  assert.equal(a, 8); // 最小幅
  assert.equal(b, 'a much longer piece of text'.length + 2);
  assert.ok(b > a);

  // min/max で丸められる
  sheet.autofitColumns({ min: 4, max: 10 });
  assert.equal(sheet.getColumnWidth(0), 4);
  assert.equal(sheet.getColumnWidth(1), 10);

  // リッチテキストの文字列長も考慮される
  const rich = new Sheet('R');
  rich.setRichText('C1', [{ text: '1234567890' }]);
  rich.autofitColumns();
  assert.equal(rich.getColumnWidth(2), 12);
});

test('非表示の行・列: ラウンドトリップし、解除もできる', () => {
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('H');
    sheet.set('A1', 1);
    sheet.setRowHidden(1, true);
    sheet.setRowHidden(3, true);
    sheet.setColumnHidden(0, true);
    sheet.setColumnHidden(2, true);
    sheet.setColumnWidth(2, 25);
  });
  const sheet = result.sheet;
  assert.equal(sheet.isRowHidden(1), true);
  assert.equal(sheet.isRowHidden(3), true);
  assert.equal(sheet.isRowHidden(0), false);
  assert.equal(sheet.isColumnHidden(0), true);
  assert.equal(sheet.isColumnHidden(2), true);
  assert.equal(sheet.isColumnHidden(1), false);
  assert.equal(sheet.getColumnWidth(2), 25);

  const toggled = new Sheet('S');
  toggled.setRowHidden(0, true);
  toggled.setRowHidden(0, false);
  toggled.setColumnHidden(1, true);
  toggled.setColumnHidden(1, false);
  assert.equal(toggled.isRowHidden(0), false);
  assert.equal(toggled.isColumnHidden(1), false);
});

test('アウトライン: 行のグループレベルがラウンドトリップする', () => {
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('O');
    sheet.set('A1', 'header');
    sheet.setRowOutlineLevel(1, 1);
    sheet.setRowOutlineLevel(2, 1);
    sheet.setRowOutlineLevel(3, 2);
  });
  const sheet = result.sheet;
  assert.equal(sheet.getRowOutlineLevel(1), 1);
  assert.equal(sheet.getRowOutlineLevel(2), 1);
  assert.equal(sheet.getRowOutlineLevel(3), 2);
  assert.equal(sheet.getRowOutlineLevel(0), 0);

  const direct = new Sheet('S');
  direct.setRowOutlineLevel(0, 3);
  assert.equal(direct.getRowOutlineLevel(0), 3);
  direct.setRowOutlineLevel(0, 0);
  assert.equal(direct.getRowOutlineLevel(0), 0);
  assert.throws(() => direct.setRowOutlineLevel(0, -1));
  assert.throws(() => direct.setRowOutlineLevel(0, 8));
});

test('sortRange: 数値の昇順・降順 (空セルは常に最後)', () => {
  const sheet = new Sheet('S');
  sheet.set('A1', 3);
  sheet.set('A2', 1);
  // A3 は空
  sheet.set('A4', 2);

  sheet.sortRange('A1:A4', 0, 'asc');
  assert.deepEqual([sheet.get('A1'), sheet.get('A2'), sheet.get('A3'), sheet.get('A4')], [
    1, 2, 3, null,
  ]);

  sheet.sortRange('A1:A4', 0, 'desc');
  assert.deepEqual([sheet.get('A1'), sheet.get('A2'), sheet.get('A3'), sheet.get('A4')], [
    3, 2, 1, null,
  ]);
});

test('sortRange: 文字列の昇順・降順', () => {
  const sheet = new Sheet('S');
  sheet.set('A1', 'banana');
  sheet.set('A2', 'apple');
  sheet.set('A3', 'cherry');

  sheet.sortRange('A1:A3', 0, 'asc');
  assert.deepEqual([sheet.get('A1'), sheet.get('A2'), sheet.get('A3')], [
    'apple', 'banana', 'cherry',
  ]);

  sheet.sortRange('A1:A3', 0, 'desc');
  assert.deepEqual([sheet.get('A1'), sheet.get('A2'), sheet.get('A3')], [
    'cherry', 'banana', 'apple',
  ]);
});

test('sortRange: 行全体 (複数列) が一緒に移動し、数値と文字列が混在しても壊れない', () => {
  const sheet = new Sheet('S');
  sheet.set('A1', 2);
  sheet.set('B1', 'two');
  sheet.setFormula('C1', '=A1*10');
  sheet.set('A2', 'text');
  sheet.set('B2', 'word');
  sheet.set('A3', 1);
  sheet.set('B3', 'one');
  sheet.set('A4', null);
  sheet.set('B4', 'empty');

  sheet.sortRange('A1:B4', 0, 'asc');
  // 数値 (1, 2) -> 文字列 ('text') -> 空
  assert.deepEqual([sheet.get('A1'), sheet.get('A2'), sheet.get('A3'), sheet.get('A4')], [
    1, 2, 'text', null,
  ]);
  assert.deepEqual([sheet.get('B1'), sheet.get('B2'), sheet.get('B3'), sheet.get('B4')], [
    'one', 'two', 'word', 'empty',
  ]);
  // 範囲外の列は動かさない
  assert.equal(sheet.getFormula('C1'), '=A1*10');

  sheet.sortRange('A1:B4', 0, 'desc');
  assert.deepEqual([sheet.get('A1'), sheet.get('A2'), sheet.get('A3'), sheet.get('A4')], [
    'text', 2, 1, null,
  ]);
});

test('sortRange: 不正な列・順序は例外', () => {
  const sheet = new Sheet('S');
  sheet.set('A1', 1);
  assert.throws(() => sheet.sortRange('A1:B2', 5, 'asc'));
  assert.throws(() => sheet.sortRange('A1:B2', -1, 'asc'));
  assert.throws(() => sheet.sortRange('A1:B2', 0, 'up' as 'asc'));
});
