import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { TEXT3_FUNCTIONS } from '../src/functions/text3.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、既存関数に text3 を足したマップをテスト側で作る。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map([
  ...FUNCTIONS,
  ...Object.entries(TEXT3_FUNCTIONS),
]);

function xl(formula: string, sheet?: Sheet) {
  return recalc(formula, sheet ?? new Sheet(), ALL);
}

function errCode(formula: string): string | undefined {
  const v = xl(formula);
  return v instanceof XlError ? v.code : undefined;
}

test('ASC: 全角英数字・記号を半角に', () => {
  assert.equal(xl('=ASC("ＡＢＣ１２３！")'), 'ABC123!');
  assert.equal(xl('=ASC("　")'), ' ');
  assert.equal(xl('=ASC("ａ～ｚ")'), 'a~z');
  assert.equal(xl('=ASC("abc漢字")'), 'abc漢字');
  assert.equal(xl('=ASC(123)'), '123');
});

test('JIS / DBCS: 半角英数字・記号を全角に', () => {
  assert.equal(xl('=JIS("ABC123!")'), 'ＡＢＣ１２３！');
  assert.equal(xl('=JIS(" ")'), '　');
  assert.equal(xl('=JIS("a~z")'), 'ａ～ｚ');
  assert.equal(xl('=DBCS("abc")'), 'ａｂｃ');
  // ASC と JIS は往復できる
  assert.equal(xl('=ASC(JIS("Hello, World!"))'), 'Hello, World!');
});

test('PHONETIC: 数値は文字列化、漢字はそのまま、空は空文字', () => {
  assert.equal(xl('=PHONETIC(123)'), '123');
  assert.equal(xl('=PHONETIC("漢字")'), '漢字');
  const sheet = new Sheet();
  sheet.set('A1', 123);
  sheet.set('A2', '東京');
  assert.equal(xl('=PHONETIC(A1)', sheet), '123');
  assert.equal(xl('=PHONETIC(A2)', sheet), '東京');
  assert.equal(xl('=PHONETIC(A3)', sheet), '');
  assert.equal(xl('=PHONETIC(A1:A2)', sheet), '123東京');
});

test('REGEXTEST: 一致の有無', () => {
  assert.equal(xl('=REGEXTEST("abc123","\\d+")'), true);
  assert.equal(xl('=REGEXTEST("abc","\\d+")'), false);
  assert.equal(xl('=REGEXTEST("ABC","[A-C]+")'), true);
  assert.equal(errCode('=REGEXTEST("abc","[")'), '#VALUE!');
});

test('REGEXEXTRACT: 最初の一致・キャプチャグループ', () => {
  assert.equal(xl('=REGEXEXTRACT("abc123","\\d+")'), '123');
  assert.equal(xl('=REGEXEXTRACT("abc123","([a-z]+)(\\d+)")'), 'abc123');
  assert.equal(xl('=REGEXEXTRACT("abc123","([a-z]+)(\\d+)",1)'), 'abc');
  assert.equal(xl('=REGEXEXTRACT("abc123","([a-z]+)(\\d+)",0)'), 'abc123');
  assert.equal(errCode('=REGEXEXTRACT("abc","\\d+")'), '#N/A');
  assert.equal(errCode('=REGEXEXTRACT("abc","[a-z]+",1)'), '#N/A');
  assert.equal(errCode('=REGEXEXTRACT("abc","[a-z]+",2)'), '#VALUE!');
  assert.equal(errCode('=REGEXEXTRACT("abc","[")'), '#VALUE!');
});

test('REGEXREPLACE: すべて・n 番目・負の n 番目', () => {
  assert.equal(xl('=REGEXREPLACE("a1b2c3","\\d","X")'), 'aXbXcX');
  assert.equal(xl('=REGEXREPLACE("a1b2c3","\\d","X",0)'), 'aXbXcX');
  assert.equal(xl('=REGEXREPLACE("a1b2c3","\\d","X",1)'), 'aXb2c3');
  assert.equal(xl('=REGEXREPLACE("a1b2c3","\\d","X",2)'), 'a1bXc3');
  assert.equal(xl('=REGEXREPLACE("a1b2c3","\\d","X",-1)'), 'a1b2cX');
  assert.equal(xl('=REGEXREPLACE("a1b2c3","\\d","X",9)'), 'a1b2c3'); // 範囲外は不変
  // 置換テンプレートの $ 記法
  assert.equal(
    xl('=REGEXREPLACE("2024-01-02","(\\d+)-(\\d+)-(\\d+)","$3/$2/$1")'),
    '02/01/2024',
  );
  assert.equal(errCode('=REGEXREPLACE("abc","[","X")'), '#VALUE!');
});

test('ENCODEURL: !\'()* もエンコード', () => {
  assert.equal(xl('=ENCODEURL("http://example.com/")'), 'http%3A%2F%2Fexample.com%2F');
  assert.equal(xl('=ENCODEURL("a b")'), 'a%20b');
  assert.equal(xl('=ENCODEURL("!\'()*")'), '%21%27%28%29%2A');
  assert.equal(xl('=ENCODEURL("漢字")'), '%E6%BC%A2%E5%AD%97');
  assert.equal(xl('=ENCODEURL("a-b_c.d~e")'), 'a-b_c.d~e');
});

test('NUMBERSTRING: 漢数字表記', () => {
  assert.equal(xl('=NUMBERSTRING(123,1)'), '百二十三');
  assert.equal(xl('=NUMBERSTRING(123,2)'), '壱百弐拾参');
  assert.equal(xl('=NUMBERSTRING(123,3)'), '一二三');
  assert.equal(xl('=NUMBERSTRING(11,1)'), '十一');
  assert.equal(xl('=NUMBERSTRING(10000,1)'), '一万');
  assert.equal(xl('=NUMBERSTRING(0,1)'), '零');
  assert.equal(xl('=NUMBERSTRING(-123,1)'), 'マイナス百二十三');
  assert.equal(errCode('=NUMBERSTRING(123,4)'), '#VALUE!');
});

test('YEN: 円記号付き書式', () => {
  assert.equal(xl('=YEN(1234.567)'), '¥1,235');
  assert.equal(xl('=YEN(1234.5,1)'), '¥1,234.5');
  assert.equal(xl('=YEN(-1234)'), '¥-1,234');
  assert.equal(xl('=YEN(0)'), '¥0');
  assert.equal(xl('=YEN(1234567)'), '¥1,234,567');
});
