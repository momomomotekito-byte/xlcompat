import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc } from '../src/index.ts';

test('LET: 単一束縛', () => {
  assert.equal(recalc('=LET(x,1,x+2)'), 3);
});

test('LET: 複数束縛 (後の束縛は前を参照できる)', () => {
  assert.equal(recalc('=LET(x,2,y,x*3,y+1)'), 7);
});

test('LET: 計算式を束縛できる', () => {
  assert.equal(recalc('=LET(a,SUM(1,2),a*2)'), 6);
});

test('LET: 引数が不正', () => {
  assert.equal(String(recalc('=LET(x,1)')), '#VALUE!');
  assert.equal(String(recalc('=LET(1,2,3)')), '#VALUE!');
});

test('IFS', () => {
  assert.equal(recalc('=IFS(1>2,"a",2>1,"b")'), 'b');
  assert.equal(String(recalc('=IFS(1>2,"a",2>3,"b")')), '#N/A');
});

test('SWITCH', () => {
  assert.equal(recalc('=SWITCH(2,1,"one",2,"two","other")'), 'two');
  assert.equal(recalc('=SWITCH(9,1,"one","other")'), 'other');
  assert.equal(recalc('=SWITCH("b","a",1,"b",2)'), 2);
});
