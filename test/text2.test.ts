import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { TEXT2_FUNCTIONS } from '../src/functions/text2.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、既存関数に text2 を足したマップをテスト側で作る。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map([
  ...FUNCTIONS,
  ...Object.entries(TEXT2_FUNCTIONS),
]);

function xl(formula: string, sheet?: Sheet) {
  return recalc(formula, sheet ?? new Sheet(), ALL);
}

function errCode(formula: string): string | undefined {
  const v = xl(formula);
  return v instanceof XlError ? v.code : undefined;
}

test('PROPER: 単語先頭だけ大文字', () => {
  assert.equal(xl('=PROPER("hello world")'), 'Hello World');
  assert.equal(xl('=PROPER("HELLO wORLD")'), 'Hello World');
  assert.equal(xl('=PROPER("2-way street")'), '2-Way Street');
  assert.equal(xl('=PROPER("don\'t")'), "Don'T");
  assert.equal(xl('=PROPER(123)'), '123');
});

test('REPLACE: 位置と文字数で置換', () => {
  assert.equal(xl('=REPLACE("abcdef",2,3,"XY")'), 'aXYef');
  assert.equal(xl('=REPLACE("abc",4,0,"X")'), 'abcX');
  assert.equal(xl('=REPLACE("abc",1,10,"")'), '');
  assert.equal(xl('=REPLACE("abc",2,1,"ZZ")'), 'aZZc');
  assert.equal(errCode('=REPLACE("abc",0,1,"x")'), '#VALUE!');
  assert.equal(errCode('=REPLACE("abc",1,-1,"x")'), '#VALUE!');
});

test('CHAR / CODE: 8 ビット文字と ASCII', () => {
  assert.equal(xl('=CHAR(65)'), 'A');
  assert.equal(xl('=CHAR(97)'), 'a');
  assert.equal(xl('=CHAR(32)'), ' ');
  assert.equal(xl('=CODE("A")'), 65);
  assert.equal(xl('=CODE("abc")'), 97);
  // Windows-1252 の 128 はユーロ記号。CODE で往復できる。
  assert.equal(xl('=CHAR(128)'), '€');
  assert.equal(xl('=CODE(CHAR(128))'), 128);
  assert.equal(xl('=CODE(CHAR(200))'), 200);
  assert.equal(errCode('=CHAR(0)'), '#VALUE!');
  assert.equal(errCode('=CHAR(256)'), '#VALUE!');
  assert.equal(errCode('=CODE("")'), '#VALUE!');
});

test('UNICHAR / UNICODE: Unicode コードポイント', () => {
  assert.equal(xl('=UNICHAR(65)'), 'A');
  assert.equal(xl('=UNICHAR(128512)'), '😀');
  assert.equal(xl('=UNICODE("A")'), 65);
  assert.equal(xl('=UNICODE("😀")'), 128512);
  assert.equal(xl('=UNICODE("あ")'), 12354);
  assert.equal(errCode('=UNICHAR(0)'), '#VALUE!');
  assert.equal(errCode('=UNICHAR(1114112)'), '#VALUE!');
  assert.equal(errCode('=UNICODE("")'), '#VALUE!');
});

test('NUMBERVALUE: 区切り文字と % を解釈', () => {
  assert.equal(xl('=NUMBERVALUE("1,234.56")'), 1234.56);
  assert.equal(xl('=NUMBERVALUE("1.234,56",",",".")'), 1234.56);
  assert.equal(xl('=NUMBERVALUE("1 234,5",","," ")'), 1234.5);
  assert.equal(errCode('=NUMBERVALUE("2,5",",")'), '#VALUE!'); // 小数点と桁区切りが同一
  assert.equal(xl('=NUMBERVALUE("3.5%")'), 0.035);
  assert.equal(xl('=NUMBERVALUE(" 1 234 ")'), 1234);
  assert.equal(xl('=NUMBERVALUE("")'), 0);
  assert.equal(errCode('=NUMBERVALUE("abc")'), '#VALUE!');
  assert.equal(errCode('=NUMBERVALUE("1,2",",",",")'), '#VALUE!');
  assert.equal(errCode('=NUMBERVALUE("1.2.3")'), '#VALUE!');
});

test('TEXTBEFORE: 基本・instance_num 正負', () => {
  assert.equal(xl('=TEXTBEFORE("a-b-c","-")'), 'a');
  assert.equal(xl('=TEXTBEFORE("a-b-c","-",2)'), 'a-b');
  assert.equal(xl('=TEXTBEFORE("a-b-c","-",-1)'), 'a-b');
  assert.equal(xl('=TEXTBEFORE("a-b-c","-",-2)'), 'a');
  assert.equal(errCode('=TEXTBEFORE("abc","x")'), '#N/A');
});

test('TEXTAFTER: 基本・instance_num 正負', () => {
  assert.equal(xl('=TEXTAFTER("a-b-c","-")'), 'b-c');
  assert.equal(xl('=TEXTAFTER("a-b-c","-",2)'), 'c');
  assert.equal(xl('=TEXTAFTER("a-b-c","-",-1)'), 'c');
  assert.equal(xl('=TEXTAFTER("a-b-c","-",-2)'), 'b-c');
  assert.equal(errCode('=TEXTAFTER("a-b-c","-",4)'), '#N/A');
});

test('TEXTBEFORE/TEXTAFTER: match_mode / match_end / if_not_found', () => {
  assert.equal(errCode('=TEXTBEFORE("xAy","a")'), '#N/A');
  assert.equal(xl('=TEXTBEFORE("xAy","a",1,1)'), 'x');
  assert.equal(xl('=TEXTAFTER("xAy","a",1,1)'), 'y');
  assert.equal(xl('=TEXTBEFORE("abc","x",1,0,1)'), 'abc');
  assert.equal(xl('=TEXTAFTER("abc","x",1,0,1)'), '');
  assert.equal(xl('=TEXTBEFORE("abc","x",1,0,0,"none")'), 'none');
  assert.equal(xl('=TEXTAFTER("abc","x",1,0,0,"none")'), 'none');
  assert.equal(errCode('=TEXTBEFORE("abc","")'), '#VALUE!');
  assert.equal(errCode('=TEXTAFTER("abc","")'), '#VALUE!');
  assert.equal(errCode('=TEXTBEFORE("a-b","-",0)'), '#VALUE!');
  assert.equal(errCode('=TEXTBEFORE("a-b","-",1,2)'), '#VALUE!');
});

test('FIXED: 四捨五入・桁区切り・負の桁数', () => {
  assert.equal(xl('=FIXED(1234.567)'), '1,234.57');
  assert.equal(xl('=FIXED(1234.567,1)'), '1,234.6');
  assert.equal(xl('=FIXED(1234.567,0)'), '1,235');
  assert.equal(xl('=FIXED(1234.567,-2)'), '1,200');
  assert.equal(xl('=FIXED(1234.567,2,TRUE)'), '1234.57');
  assert.equal(xl('=FIXED(-1234.567,2)'), '-1,234.57');
  assert.equal(xl('=FIXED(0.5,0)'), '1');
  assert.equal(xl('=FIXED(2.675,2)'), '2.68');
  assert.equal(xl('=FIXED(1.005,2)'), '1.01');
});

test('DOLLAR: $ と桁区切り、負値は括弧', () => {
  assert.equal(xl('=DOLLAR(1234.567)'), '$1,234.57');
  assert.equal(xl('=DOLLAR(1234.567,1)'), '$1,234.6');
  assert.equal(xl('=DOLLAR(-1234.567,2)'), '($1,234.57)');
  assert.equal(xl('=DOLLAR(50,0)'), '$50');
});

test('T: テキストだけ返す', () => {
  assert.equal(xl('=T("abc")'), 'abc');
  assert.equal(xl('=T("")'), '');
  assert.equal(xl('=T(123)'), '');
  assert.equal(xl('=T(TRUE)'), '');
});

test('CLEAN: 制御文字を除去', () => {
  assert.equal(xl('=CLEAN(CHAR(9)&"abc"&CHAR(10))'), 'abc');
  assert.equal(xl('=CLEAN("a b")'), 'a b');
  assert.equal(xl('=CLEAN(CHAR(31)&"x"&CHAR(32))'), 'x ');
});
