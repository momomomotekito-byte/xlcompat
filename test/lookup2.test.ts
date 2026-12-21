import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { LOOKUP2_FUNCTIONS } from '../src/functions/lookup2.ts';

// index.ts はまだ LOOKUP2_FUNCTIONS を登録していないので、テスト側で合成する。
const FUNCS = new Map([...FUNCTIONS, ...Object.entries(LOOKUP2_FUNCTIONS)]);

function calc(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FUNCS);
}

function errCode(v: ExcelValue): string | undefined {
  return v instanceof XlError ? v.code : undefined;
}

function fruitSheet(): Sheet {
  const sheet = new Sheet();
  sheet.set('A1', 'apple'); sheet.set('B1', 10);
  sheet.set('A2', 'banana'); sheet.set('B2', 20);
  sheet.set('A3', 'cherry'); sheet.set('B3', 30);
  return sheet;
}

function numberSheet(): Sheet {
  const sheet = new Sheet();
  const nums = [1, 3, 5, 7, 9];
  const labels = ['a', 'b', 'c', 'd', 'e'];
  nums.forEach((n, i) => {
    sheet.set(`A${i + 1}`, n);
    sheet.set(`B${i + 1}`, labels[i]!);
  });
  return sheet;
}

test('XLOOKUP: 列方向の完全一致', () => {
  const sheet = fruitSheet();
  assert.equal(calc('=XLOOKUP("banana",A1:A3,B1:B3)', sheet), 20);
  assert.equal(calc('=XLOOKUP("apple",A1:A3,B1:B3)', sheet), 10);
  // 文字列比較は大文字小文字を区別しない
  assert.equal(calc('=XLOOKUP("BANANA",A1:A3,B1:B3)', sheet), 20);
});

test('XLOOKUP: 行方向 (横並び) の lookup/return', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1); sheet.set('B1', 2); sheet.set('C1', 3);
  sheet.set('A2', 'one'); sheet.set('B2', 'two'); sheet.set('C2', 'three');
  assert.equal(calc('=XLOOKUP(2,A1:C1,A2:C2)', sheet), 'two');
  // lookup が列、return が列でも同じ長さなら可
  sheet.set('A3', 'x'); sheet.set('A4', 'y'); sheet.set('A5', 'z');
  sheet.set('B3', 100); sheet.set('B4', 200); sheet.set('B5', 300);
  assert.equal(calc('=XLOOKUP("y",A3:A5,B3:B5)', sheet), 200);
});

test('XLOOKUP: 見つからない場合は #N/A、if_not_found があればそれを返す', () => {
  const sheet = fruitSheet();
  assert.equal(errCode(calc('=XLOOKUP("kiwi",A1:A3,B1:B3)', sheet)), '#N/A');
  assert.equal(calc('=XLOOKUP("kiwi",A1:A3,B1:B3,"none")', sheet), 'none');
  assert.equal(calc('=XLOOKUP("kiwi",A1:A3,B1:B3,0)', sheet), 0);
});

test('XLOOKUP: match_mode -1 (完全一致または次に小さい)', () => {
  const sheet = numberSheet();
  assert.equal(calc('=XLOOKUP(5,A1:A5,B1:B5,"none",-1)', sheet), 'c'); // 完全一致
  assert.equal(calc('=XLOOKUP(6,A1:A5,B1:B5,"none",-1)', sheet), 'c'); // 5 が次に小さい
  assert.equal(calc('=XLOOKUP(9,A1:A5,B1:B5,"none",-1)', sheet), 'e');
  assert.equal(calc('=XLOOKUP(0,A1:A5,B1:B5,"none",-1)', sheet), 'none');
});

test('XLOOKUP: match_mode 1 (完全一致または次に大きい)', () => {
  const sheet = numberSheet();
  assert.equal(calc('=XLOOKUP(7,A1:A5,B1:B5,"none",1)', sheet), 'd'); // 完全一致
  assert.equal(calc('=XLOOKUP(6,A1:A5,B1:B5,"none",1)', sheet), 'd'); // 7 が次に大きい
  assert.equal(calc('=XLOOKUP(1,A1:A5,B1:B5,"none",1)', sheet), 'a');
  assert.equal(calc('=XLOOKUP(10,A1:A5,B1:B5,"none",1)', sheet), 'none');
});

test('XLOOKUP: match_mode 2 (ワイルドカード)', () => {
  const sheet = fruitSheet();
  assert.equal(calc('=XLOOKUP("b*",A1:A3,B1:B3,"none",2)', sheet), 20);
  assert.equal(calc('=XLOOKUP("?herry",A1:A3,B1:B3,"none",2)', sheet), 30);
  // ~ はワイルドカード文字のエスケープ
  const s2 = new Sheet();
  s2.set('A1', 'a*b'); s2.set('B1', 'star');
  s2.set('A2', 'axb'); s2.set('B2', 'plain');
  assert.equal(calc('=XLOOKUP("a~*b",A1:A2,B1:B2,"none",2)', s2), 'star');
  assert.equal(calc('=XLOOKUP("z*",A1:A3,B1:B3,"none",2)', sheet), 'none');
});

test('XLOOKUP: search_mode -1 (末尾から検索)', () => {
  const sheet = new Sheet();
  const keys = [1, 2, 1, 2];
  const labels = ['first', 'second', 'third', 'fourth'];
  keys.forEach((k, i) => {
    sheet.set(`A${i + 1}`, k);
    sheet.set(`B${i + 1}`, labels[i]!);
  });
  assert.equal(calc('=XLOOKUP(1,A1:A4,B1:B4)', sheet), 'first');
  assert.equal(calc('=XLOOKUP(1,A1:A4,B1:B4,"none",0,-1)', sheet), 'third');
  assert.equal(calc('=XLOOKUP(2,A1:A4,B1:B4,"none",0,-1)', sheet), 'fourth');
});

test('XLOOKUP: search_mode 2 (昇順二分探索)', () => {
  const sheet = numberSheet();
  assert.equal(calc('=XLOOKUP(7,A1:A5,B1:B5,"none",0,2)', sheet), 'd');
  assert.equal(calc('=XLOOKUP(6,A1:A5,B1:B5,"none",-1,2)', sheet), 'c');
  assert.equal(calc('=XLOOKUP(6,A1:A5,B1:B5,"none",1,2)', sheet), 'd');
  assert.equal(calc('=XLOOKUP(10,A1:A5,B1:B5,"none",-1,2)', sheet), 'e');
  assert.equal(calc('=XLOOKUP(0,A1:A5,B1:B5,"none",1,2)', sheet), 'a');
});

test('XLOOKUP: search_mode -2 (降順二分探索)', () => {
  const sheet = new Sheet();
  const nums = [9, 7, 5, 3, 1];
  const labels = ['e', 'd', 'c', 'b', 'a'];
  nums.forEach((n, i) => {
    sheet.set(`A${i + 1}`, n);
    sheet.set(`B${i + 1}`, labels[i]!);
  });
  assert.equal(calc('=XLOOKUP(5,A1:A5,B1:B5,"none",0,-2)', sheet), 'c');
  assert.equal(calc('=XLOOKUP(6,A1:A5,B1:B5,"none",-1,-2)', sheet), 'c'); // 5
  assert.equal(calc('=XLOOKUP(6,A1:A5,B1:B5,"none",1,-2)', sheet), 'd'); // 7
  assert.equal(calc('=XLOOKUP(3,A1:A5,B1:B5,"none",-1,-2)', sheet), 'b');
});

test('XLOOKUP: lookup_array と return_array の長さ不一致は #VALUE!', () => {
  const sheet = fruitSheet();
  assert.equal(errCode(calc('=XLOOKUP("apple",A1:A3,B1:B2)', sheet)), '#VALUE!');
  assert.equal(errCode(calc('=XLOOKUP("apple",A1:A3,A1:A2)', sheet)), '#VALUE!');
});

test('XLOOKUP: 2 次元の lookup_array / return_array は #VALUE!', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1); sheet.set('B1', 2);
  sheet.set('A2', 3); sheet.set('B2', 4);
  assert.equal(errCode(calc('=XLOOKUP(1,A1:B2,A1:B2)', sheet)), '#VALUE!');
});

test('XLOOKUP: 不正な match_mode / search_mode は #VALUE!', () => {
  const sheet = numberSheet();
  assert.equal(errCode(calc('=XLOOKUP(1,A1:A5,B1:B5,"none",3)', sheet)), '#VALUE!');
  assert.equal(errCode(calc('=XLOOKUP(1,A1:A5,B1:B5,"none",0,0)', sheet)), '#VALUE!');
  // ワイルドカード + 二分探索は未対応
  assert.equal(errCode(calc('=XLOOKUP("a*",A1:A5,B1:B5,"none",2,2)', sheet)), '#VALUE!');
});

test('XLOOKUP: lookup がエラーならそのエラーを返す', () => {
  const sheet = fruitSheet();
  assert.equal(errCode(calc('=XLOOKUP(1/0,A1:A3,B1:B3)', sheet)), '#DIV/0!');
  // return_array 側のエラーはそのまま返る
  const s2 = fruitSheet();
  s2.set('B2', new XlError('#N/A'));
  assert.equal(errCode(calc('=XLOOKUP("banana",A1:A3,B1:B3)', s2)), '#N/A');
});

test('XMATCH: 完全一致・逆順・大文字小文字', () => {
  const sheet = new Sheet();
  const keys = [1, 2, 1, 2];
  keys.forEach((k, i) => sheet.set(`A${i + 1}`, k));
  assert.equal(calc('=XMATCH(1,A1:A4)', sheet), 1);
  assert.equal(calc('=XMATCH(2,A1:A4)', sheet), 2);
  assert.equal(calc('=XMATCH(1,A1:A4,0,-1)', sheet), 3);
  assert.equal(calc('=XMATCH(2,A1:A4,0,-1)', sheet), 4);

  const s2 = fruitSheet();
  assert.equal(calc('=XMATCH("CHERRY",A1:A3)', s2), 3);
});

test('XMATCH: 近似一致 (match_mode -1/1) と二分探索', () => {
  const sheet = numberSheet();
  assert.equal(calc('=XMATCH(6,A1:A5,-1)', sheet), 3); // 5
  assert.equal(calc('=XMATCH(6,A1:A5,1)', sheet), 4); // 7
  assert.equal(calc('=XMATCH(5,A1:A5,-1)', sheet), 3); // 完全一致
  assert.equal(calc('=XMATCH(6,A1:A5,-1,2)', sheet), 3);
  assert.equal(calc('=XMATCH(6,A1:A5,1,2)', sheet), 4);

  const desc = new Sheet();
  const nums = [9, 7, 5, 3, 1];
  nums.forEach((n, i) => desc.set(`A${i + 1}`, n));
  assert.equal(calc('=XMATCH(6,A1:A5,-1,-2)', desc), 3); // 5
  assert.equal(calc('=XMATCH(6,A1:A5,1,-2)', desc), 2); // 7
});

test('XMATCH: ワイルドカードと見つからない場合', () => {
  const sheet = fruitSheet();
  assert.equal(calc('=XMATCH("b*",A1:A3,2)', sheet), 2);
  assert.equal(calc('=XMATCH("?herry",A1:A3,2)', sheet), 3);
  assert.equal(errCode(calc('=XMATCH("kiwi",A1:A3)', sheet)), '#N/A');
  assert.equal(errCode(calc('=XMATCH("b*",A1:A3,2,2)', sheet)), '#VALUE!'); // ワイルドカード + 二分探索
  assert.equal(errCode(calc('=XMATCH(1,A1:A3,0,5)', sheet)), '#VALUE!'); // 不正な search_mode
});
