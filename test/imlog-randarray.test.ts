import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, Sheet, recalc } from '../src/index.ts';
import { evaluate } from '../src/evaluator.ts';
import { parseFormula } from '../src/parser.ts';

test('IMLOG: 底を指定した複素対数', () => {
  assert.equal(recalc('=IMLOG("8",2)'), '3');
  assert.equal(recalc('=IMLOG("1+i")'), '0.150514997831991+0.34109408846046i');
});

test('IMLOG: 不正な底と 0', () => {
  assert.equal(String(recalc('=IMLOG("1",0)')), '#NUM!');
  assert.equal(String(recalc('=IMLOG("0")')), '#NUM!');
});

test('RANDARRAY: 形状と範囲', () => {
  const v = evaluate(parseFormula('=RANDARRAY(2,3,1,10,TRUE)'), { sheet: new Sheet(), functions: FUNCTIONS });
  assert.ok(Array.isArray(v));
  const grid = v as number[][];
  assert.equal(grid.length, 2);
  assert.equal(grid[0]!.length, 3);
  for (const row of grid) {
    for (const x of row) {
      assert.ok(Number.isInteger(x));
      assert.ok(x >= 1 && x <= 10);
    }
  }
});

test('RANDARRAY: 不正な引数', () => {
  const v = evaluate(parseFormula('=RANDARRAY(0,1)'), { sheet: new Sheet(), functions: FUNCTIONS });
  assert.equal(String(v), '#VALUE!');
});
