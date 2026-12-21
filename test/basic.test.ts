import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, XlError } from '../src/index.ts';

test('四則演算と優先順位', () => {
  assert.equal(recalc('=1+2*3'), 7);
  assert.equal(recalc('=(1+2)*3'), 9);
  assert.equal(recalc('=-2^2'), 4); // Excel は単項が先: (-2)^2
  assert.equal(recalc('=2^3^2'), 64); // 左結合
  assert.equal(recalc('=10/4'), 2.5);
});

test('エラーの伝播', () => {
  const v = recalc('=1/0');
  assert.ok(v instanceof XlError);
  assert.equal((v as XlError).code, '#DIV/0!');
});

test('文字列連結と比較', () => {
  assert.equal(recalc('="a"&"b"'), 'ab');
  assert.equal(recalc('=1<2'), true);
  assert.equal(recalc('="abc"="ABC"'), true); // 文字列比較は大文字小文字を区別しない
  assert.equal(recalc('=1<"a"'), true); // 数値 < 文字列
});

test('セル参照と範囲', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('A3', 3);
  assert.equal(recalc('=A1+A2', sheet), 3);
  assert.equal(recalc('=SUM(A1:A3)', sheet), 6);
  assert.equal(recalc('=MAX(A1:A3)*2', sheet), 6);
});

test('論理関数', () => {
  assert.equal(recalc('=IF(1>0,"yes","no")'), 'yes');
  assert.equal(recalc('=IF(1<0,"yes","no")'), 'no');
  assert.equal(recalc('=AND(TRUE,1)'), true);
  assert.equal(recalc('=OR(FALSE,0)'), false);
  assert.equal(recalc('=IFERROR(1/0,42)'), 42);
});

test('検索関数', () => {
  const sheet = new Sheet();
  sheet.set('A1', 'x'); sheet.set('B1', 10);
  sheet.set('A2', 'y'); sheet.set('B2', 20);
  sheet.set('A3', 'z'); sheet.set('B3', 30);
  assert.equal(recalc('=VLOOKUP("y",A1:B3,2,FALSE)', sheet), 20);
  assert.equal(recalc('=MATCH("z",A1:A3,0)', sheet), 3);
  assert.equal(recalc('=INDEX(B1:B3,2)', sheet), 20);
});

test('日付: 1900 うるう年バグの再現', () => {
  assert.equal(recalc('=DATE(1900,1,1)'), 1);
  assert.equal(recalc('=DATE(1900,2,28)'), 59);
  assert.equal(recalc('=DATE(1900,2,29)'), 60);
  assert.equal(recalc('=DATE(1900,3,1)'), 61);
  assert.equal(recalc('=DATE(2024,1,1)'), 45292);
  assert.equal(recalc('=YEAR(45292)'), 2024);
  assert.equal(recalc('=MONTH(45292)'), 1);
  assert.equal(recalc('=DAY(45292)'), 1);
  assert.equal(recalc('=DATE(2024,13,1)'), recalc('=DATE(2025,1,1)'));
});

test('テキスト関数', () => {
  assert.equal(recalc('=LEN("abc")'), 3);
  assert.equal(recalc('=LEFT("hello",2)'), 'he');
  assert.equal(recalc('=MID("hello",2,3)'), 'ell');
  assert.equal(recalc('=UPPER("ab")'), 'AB');
  assert.equal(recalc('=TEXT(1234.5,"#,##0.00")'), '1,234.50');
  assert.equal(recalc('=TEXT(0.5,"0%")'), '50%');
});

test('数値関数', () => {
  assert.equal(recalc('=ROUND(2.5,0)'), 3);
  assert.equal(recalc('=ROUND(-2.5,0)'), -3);
  assert.equal(recalc('=ROUND(1.2345,2)'), 1.23);
  assert.equal(recalc('=MOD(-7,3)'), 2); // Excel: 結果の符号は除数と同じ
  assert.equal(recalc('=INT(-1.5)'), -2);
  assert.equal(recalc('=AVERAGE(1,2,3)'), 2);
});
