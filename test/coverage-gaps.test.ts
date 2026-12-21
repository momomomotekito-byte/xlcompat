import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc } from '../src/index.ts';

test('EXACT: 大文字小文字を区別する', () => {
  assert.equal(recalc('=EXACT("a","a")'), true);
  assert.equal(recalc('=EXACT("a","A")'), false);
  assert.equal(recalc('=EXACT("日本","日本")'), true);
});

test('IFNA: #N/A のときだけ代替値', () => {
  assert.equal(recalc('=IFNA(NA(),5)'), 5);
  assert.equal(recalc('=IFNA(1,5)'), 1);
  assert.equal(String(recalc('=IFNA(1/0,5)')), '#DIV/0!');
});

test('ROUNDDOWN / ROUNDUP: ゼロ方向とゼロから遠ざかる方向', () => {
  assert.equal(recalc('=ROUNDDOWN(1.9,0)'), 1);
  assert.equal(recalc('=ROUNDDOWN(-1.9,0)'), -1);
  assert.equal(recalc('=ROUNDDOWN(1.234,2)'), 1.23);
  assert.equal(recalc('=ROUNDUP(1.1,0)'), 2);
  assert.equal(recalc('=ROUNDUP(-1.1,0)'), -2);
  assert.equal(recalc('=ROUNDUP(1.231,2)'), 1.24);
});
