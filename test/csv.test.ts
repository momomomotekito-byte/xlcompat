import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseCsv, toCsv, sheetFromCsv, sheetToCsv } from '../src/csv.ts';
import { Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/value.ts';

test('基本の解析 (行優先・LF)', () => {
  assert.deepEqual(parseCsv('a,b\n1,2'), [
    ['a', 'b'],
    [1, 2],
  ]);
});

test('型推論: 空文字 / 数値 / 真偽値 / 文字列', () => {
  assert.deepEqual(
    parseCsv('x,,\n1,2.5,-3\nTRUE,FALSE,true\nhello world, 42 ,1e3\n007,+1,.5'),
    [
      ['x', null, null],
      [1, 2.5, -3],
      [true, false, true],
      ['hello world', 42, 1000],
      // 先頭が 0 の数値文字列は数値にしない (文字列のまま)
      ['007', 1, 0.5],
    ],
  );
});

test('ダブルクォートと "" エスケープ', () => {
  assert.deepEqual(parseCsv('"a,b","say ""hi""",plain'), [['a,b', 'say "hi"', 'plain']]);
});

test('クォート内の改行とカンマ', () => {
  assert.deepEqual(parseCsv('"line1\nline2",x\n1,2'), [
    ['line1\nline2', 'x'],
    [1, 2],
  ]);
});

test('CRLF・BOM・末尾改行', () => {
  assert.deepEqual(parseCsv('\uFEFFa,b\r\n1,2\r\n'), [
    ['a', 'b'],
    [1, 2],
  ]);
});

test('行末の空行は無視する', () => {
  assert.deepEqual(parseCsv('a,b\n1,2\n\n\n'), [
    ['a', 'b'],
    [1, 2],
  ]);
  assert.deepEqual(parseCsv(''), []);
  assert.deepEqual(parseCsv('\n\n'), []);
});

test('空フィールドとクォートされた空文字は null', () => {
  assert.deepEqual(parseCsv(',"",x'), [[null, null, 'x']]);
});

test('delimiter オプション', () => {
  assert.deepEqual(parseCsv('a;b\n1;2', { delimiter: ';' }), [
    ['a', 'b'],
    [1, 2],
  ]);
  assert.deepEqual(parseCsv('a\tb\n1\t2', { delimiter: '\t' }), [
    ['a', 'b'],
    [1, 2],
  ]);
});

test('inferTypes: false は全フィールドを文字列にする', () => {
  assert.deepEqual(parseCsv('a,1,2.5,TRUE,,\n', { inferTypes: false }), [
    ['a', '1', '2.5', 'TRUE', '', ''],
  ]);
});

test('emptyAs: empty / zero', () => {
  assert.deepEqual(parseCsv('a,,b', { emptyAs: 'empty' }), [['a', '', 'b']]);
  assert.deepEqual(parseCsv('a,,b', { emptyAs: 'zero' }), [['a', 0, 'b']]);
  // 既定は null
  assert.deepEqual(parseCsv('a,,b'), [['a', null, 'b']]);
});

test('クォートされた数値は文字列として扱う', () => {
  assert.deepEqual(parseCsv('"123",123,"1.5",1.5'), [['123', 123, '1.5', 1.5]]);
});

test('先頭が 0 の数値文字列は文字列のまま', () => {
  assert.deepEqual(parseCsv('00123,0,0.5,007'), [['00123', 0, 0.5, '007']]);
});

test('errorLiterals: true でエラーリテラルを XlError にする', () => {
  const rows = parseCsv('#VALUE!,#DIV/0!,x', { errorLiterals: true });
  const row = rows[0] as ExcelValue[];
  assert.ok(row[0] instanceof XlError);
  assert.equal((row[0] as XlError).code, '#VALUE!');
  assert.ok(row[1] instanceof XlError);
  assert.equal((row[1] as XlError).code, '#DIV/0!');
  assert.equal(row[2], 'x');
  // 既定は文字列のまま
  assert.deepEqual(parseCsv('#VALUE!'), [['#VALUE!']]);
});

test('sheetFromCsv: ParseCsvOptions を引き渡す', () => {
  const sheet = sheetFromCsv('"123",00123,', 'S', { emptyAs: 'zero' });
  assert.equal(sheet.get('A1'), '123');
  assert.equal(sheet.get('B1'), '00123');
  assert.equal(sheet.get('C1'), 0);
});

test('toCsv: 基本と値の変換', () => {
  assert.equal(toCsv([['a', 1, true, false, null]]), 'a,1,TRUE,FALSE,');
});

test('toCsv: 区切り・引用符・改行はクォートする', () => {
  assert.equal(
    toCsv([['a,b', 'say "hi"', 'line\nbreak', 'plain']]),
    '"a,b","say ""hi""","line\nbreak",plain',
  );
});

test('toCsv: エラーはコード文字列になる', () => {
  assert.equal(toCsv([[new XlError('#DIV/0!'), null, false]]), '#DIV/0!,,FALSE');
});

test('toCsv: delimiter / eol オプション', () => {
  assert.equal(
    toCsv(
      [
        ['a', 'b'],
        ['c', 'd'],
      ],
      { delimiter: ';', eol: '\n' },
    ),
    'a;b\nc;d',
  );
});

test('ラウンドトリップ (toCsv → parseCsv)', () => {
  const rows: ExcelValue[][] = [
    ['x', 1, true, null],
    ['a,b', -2.5, false, 'q"q'],
  ];
  assert.deepEqual(parseCsv(toCsv(rows)), rows);
});

test('sheetFromCsv: A1 起点で配置する', () => {
  const sheet = sheetFromCsv('a,1\nb,2', 'Data');
  assert.equal(sheet.name, 'Data');
  assert.equal(sheet.get('A1'), 'a');
  assert.equal(sheet.get('B1'), 1);
  assert.equal(sheet.get('A2'), 'b');
  assert.equal(sheet.get('B2'), 2);
  assert.equal(sheet.get('C1'), null);
});

test('sheetToCsv: 指定範囲だけを CSV 化する', () => {
  const sheet = new Sheet('S');
  sheet.set('A1', 1);
  sheet.set('B1', 2);
  sheet.set('A2', 3);
  sheet.set('B2', 4);
  sheet.set('C3', 9);
  assert.equal(sheetToCsv(sheet, { from: 'A1', to: 'B2' }), '1,2\r\n3,4');
  assert.equal(sheetToCsv(sheet, { from: 'A1', to: 'B2' }, { eol: '\n' }), '1,2\n3,4');
});
