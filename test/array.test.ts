import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseFormula } from '../src/parser.ts';
import { evaluate } from '../src/evaluator.ts';
import { FUNCTIONS, Sheet } from '../src/index.ts';

function ev(formula: string, sheet: Sheet = new Sheet()): unknown {
  return evaluate(parseFormula(formula), { sheet, functions: FUNCTIONS });
}

function makeSheet(): Sheet {
  const s = new Sheet();
  s.set('A1', 3);
  s.set('A2', 1);
  s.set('A3', 2);
  s.set('B1', 'c');
  s.set('B2', 'a');
  s.set('B3', 'b');
  return s;
}

test('SEQUENCE', () => {
  assert.deepEqual(ev('=SEQUENCE(2,3)'), [[1, 2, 3], [4, 5, 6]]);
  assert.deepEqual(ev('=SEQUENCE(2,2,10,5)'), [[10, 15], [20, 25]]);
});

test('SORT', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=SORT(A1:A3)', s), [[1], [2], [3]]);
  assert.deepEqual(ev('=SORT(A1:A3,1,-1)', s), [[3], [2], [1]]);
});

test('SORTBY', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=SORTBY(B1:B3,A1:A3)', s), [['a'], ['b'], ['c']]);
});

test('UNIQUE', () => {
  const s = new Sheet();
  s.set('A1', 1); s.set('A2', 1); s.set('A3', 2);
  assert.deepEqual(ev('=UNIQUE(A1:A3)', s), [[1], [2]]);
});

test('FILTER', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=FILTER(A1:A3,A1:A3>1)', s), [[3], [2]]);
  assert.equal(ev('=FILTER(A1:A3,A1:A3>100,"none")', s), 'none');
});

test('TRANSPOSE', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=TRANSPOSE(A1:A3)', s), [[3, 1, 2]]);
});

test('HSTACK / VSTACK', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=HSTACK(A1:A2,B1:B2)', s), [[3, 'c'], [1, 'a']]);
  assert.deepEqual(ev('=VSTACK(A1:A2,A3:A3)', s), [[3], [1], [2]]);
});

test('CHOOSECOLS / TAKE / DROP', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=CHOOSECOLS(A1:B3,2)', s), [['c'], ['a'], ['b']]);
  assert.deepEqual(ev('=TAKE(A1:A3,2)', s), [[3], [1]]);
  assert.deepEqual(ev('=DROP(A1:A3,1)', s), [[1], [2]]);
});
