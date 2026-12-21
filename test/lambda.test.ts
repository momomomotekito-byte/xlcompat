import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseFormula } from '../src/parser.ts';
import { evaluate } from '../src/evaluator.ts';
import { FUNCTIONS, Sheet, recalc } from '../src/index.ts';

function ev(formula: string, sheet: Sheet = new Sheet()): unknown {
  return evaluate(parseFormula(formula), { sheet, functions: FUNCTIONS });
}

function makeSheet(): Sheet {
  const s = new Sheet();
  s.set('A1', 1);
  s.set('A2', 2);
  s.set('A3', 3);
  s.set('B1', 10);
  s.set('B2', 20);
  return s;
}

test('LAMBDA の即時適用', () => {
  assert.equal(recalc('=LAMBDA(x,x*2)(5)'), 10);
  assert.equal(recalc('=LAMBDA(x,y,x+y)(1,2)'), 3);
  assert.equal(recalc('=LAMBDA(x,x^2+1)(3)'), 10);
});

test('LAMBDA と LET の組み合わせ', () => {
  assert.equal(recalc('=LET(f,LAMBDA(x,x+1),f(10))'), 11);
});

test('MAP', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=MAP(A1:A3,LAMBDA(x,x*2))', s), [[2], [4], [6]]);
});

test('REDUCE', () => {
  const s = makeSheet();
  assert.equal(recalc('=REDUCE(0,A1:A3,LAMBDA(acc,x,acc+x))', s), 6);
  assert.equal(recalc('=REDUCE(1,A1:A3,LAMBDA(acc,x,acc*x))', s), 6);
});

test('SCAN', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=SCAN(0,A1:A3,LAMBDA(acc,x,acc+x))', s), [[1], [3], [6]]);
});

test('BYROW / BYCOL', () => {
  const s = makeSheet();
  assert.deepEqual(ev('=BYROW(A1:B2,LAMBDA(row,SUM(row)))', s), [[11], [22]]);
  assert.deepEqual(ev('=BYCOL(A1:B2,LAMBDA(col,SUM(col)))', s), [[3, 30]]);
});

test('MAKEARRAY', () => {
  assert.deepEqual(ev('=MAKEARRAY(2,3,LAMBDA(r,c,r*c))'), [[1, 2, 3], [2, 4, 6]]);
});

test('LAMBDA の引数数が合わない場合はエラー', () => {
  assert.equal(String(recalc('=LAMBDA(x,x+1)(1,2)')), '#VALUE!');
  assert.equal(String(recalc('=LAMBDA(x,y,x+y)(1)')), '#VALUE!');
});
