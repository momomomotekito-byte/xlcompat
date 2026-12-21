import { test } from 'node:test';
import assert from 'node:assert/strict';
import { tokenize } from '../src/tokenizer.ts';
import type { Token, TokenType } from '../src/tokenizer.ts';

function tok(type: TokenType, value: string, pos: number): Token {
  return { type, value, pos };
}

test('数値のトークン列', () => {
  assert.deepEqual(tokenize('123 1.5 .5 1e10 2.5E-3'), [
    tok('number', '123', 0),
    tok('number', '1.5', 4),
    tok('number', '.5', 8),
    tok('number', '1e10', 11),
    tok('number', '2.5E-3', 16),
    tok('eof', '', 22),
  ]);
});

test('文字列のトークン列 ("" エスケープ)', () => {
  assert.deepEqual(tokenize('"abc" "" "a""b"'), [
    tok('string', 'abc', 0),
    tok('string', '', 6),
    tok('string', 'a"b', 9),
    tok('eof', '', 15),
  ]);
});

test('参照のトークン列', () => {
  assert.deepEqual(tokenize('$A$1 B2'), [
    tok('ref', '$A$1', 0),
    tok('ref', 'B2', 5),
    tok('eof', '', 7),
  ]);
});

test('クォートされたシート名', () => {
  assert.deepEqual(tokenize("'My Sheet'!A1"), [
    tok('name', 'My Sheet', 0),
    tok('op', '!', 10),
    tok('ref', 'A1', 11),
    tok('eof', '', 13),
  ]);
});

test('関数名と引数', () => {
  assert.deepEqual(tokenize('SUM(A1, 2)'), [
    tok('name', 'SUM', 0),
    tok('lparen', '(', 3),
    tok('ref', 'A1', 4),
    tok('comma', ',', 6),
    tok('number', '2', 8),
    tok('rparen', ')', 9),
    tok('eof', '', 10),
  ]);
});

test('エラーリテラル', () => {
  assert.deepEqual(tokenize('#N/A #value!'), [
    tok('error', '#N/A', 0),
    tok('error', '#VALUE!', 5),
    tok('eof', '', 12),
  ]);
});

test('構造化参照', () => {
  assert.deepEqual(tokenize('Table1[Column1]'), [
    tok('name', 'Table1', 0),
    tok('lbracket', '[', 6),
    tok('name', 'Column1', 7),
    tok('rbracket', ']', 14),
    tok('eof', '', 15),
  ]);
});

test('真偽値リテラル', () => {
  assert.deepEqual(tokenize('TRUE FALSE true'), [
    tok('boolean', 'TRUE', 0),
    tok('boolean', 'FALSE', 5),
    tok('boolean', 'TRUE', 11),
    tok('eof', '', 15),
  ]);
});

test('2 文字演算子', () => {
  assert.deepEqual(tokenize('1<=2<>3>=4'), [
    tok('number', '1', 0),
    tok('op', '<=', 1),
    tok('number', '2', 3),
    tok('op', '<>', 4),
    tok('number', '3', 6),
    tok('op', '>=', 7),
    tok('number', '4', 9),
    tok('eof', '', 10),
  ]);
});

test('10 万文字の数式を 2 秒以内にトークン化できる', () => {
  const formula = '1+'.repeat(50_000); // 100,000 文字
  assert.equal(formula.length, 100_000);
  const t0 = performance.now();
  const tokens = tokenize(formula);
  const elapsed = performance.now() - t0;
  assert.equal(tokens.length, 100_001); // 50,000 個の数値 + 50,000 個の演算子 + eof
  assert.equal(tokens[0]!.type, 'number');
  assert.equal(tokens[tokens.length - 1]!.type, 'eof');
  assert.ok(elapsed < 2000, `elapsed ${elapsed.toFixed(1)}ms >= 2000ms`);
});

test('1 万文字の文字列を素早くトークン化できる', () => {
  const literal = '"' + 'a'.repeat(9_998) + '"'; // 10,000 文字
  assert.equal(literal.length, 10_000);
  const t0 = performance.now();
  const tokens = tokenize(literal);
  const elapsed = performance.now() - t0;
  assert.equal(tokens.length, 2);
  assert.equal(tokens[0]!.type, 'string');
  assert.equal(tokens[0]!.value.length, 9_998);
  assert.ok(elapsed < 1000, `elapsed ${elapsed.toFixed(1)}ms >= 1000ms`);
});

test('1 万文字の "" エスケープを含む文字列', () => {
  const literal = '"' + 'a""'.repeat(3_333) + '"'; // 10,001 文字
  const t0 = performance.now();
  const tokens = tokenize(literal);
  const elapsed = performance.now() - t0;
  assert.equal(tokens.length, 2);
  assert.equal(tokens[0]!.type, 'string');
  assert.equal(tokens[0]!.value.length, 6_666);
  assert.ok(elapsed < 1000, `elapsed ${elapsed.toFixed(1)}ms >= 1000ms`);
});
