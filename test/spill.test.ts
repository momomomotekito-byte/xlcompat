import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, FUNCTIONS, WorkbookEvaluator } from '../src/index.ts';

test('スピル: SEQUENCE が複数セルに展開される', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.setFormula('A1', '=SEQUENCE(2,3)');
  new WorkbookEvaluator(wb, FUNCTIONS).recalcAll();
  assert.equal(s.get('A1'), 1);
  assert.equal(s.get('B1'), 2);
  assert.equal(s.get('C1'), 3);
  assert.equal(s.get('A2'), 4);
  assert.equal(s.get('B2'), 5);
  assert.equal(s.get('C2'), 6);
});

test('スピル: 再計算しても冪等', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.setFormula('A1', '=SEQUENCE(2,2)');
  const ev = new WorkbookEvaluator(wb, FUNCTIONS);
  ev.recalcAll();
  ev.recalcAll();
  assert.equal(s.get('A1'), 1);
  assert.equal(s.get('B2'), 4);
});

test('スピル: 塞がっていると #SPILL!', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('B1', 99);
  s.setFormula('A1', '=SEQUENCE(1,3)');
  new WorkbookEvaluator(wb, FUNCTIONS).recalcAll();
  assert.equal(String(s.get('A1')), '#SPILL!');
});

test('スピル: SORT と FILTER', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 3);
  s.set('A2', 1);
  s.set('A3', 2);
  s.setFormula('C1', '=SORT(A1:A3)');
  s.setFormula('E1', '=FILTER(A1:A3,A1:A3>1)');
  new WorkbookEvaluator(wb, FUNCTIONS).recalcAll();
  assert.equal(s.get('C1'), 1);
  assert.equal(s.get('C2'), 2);
  assert.equal(s.get('C3'), 3);
  assert.equal(s.get('E1'), 3);
  assert.equal(s.get('E2'), 2);
});

test('スピル: 数式セルの上には展開しない', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.setFormula('B1', '=1+1');
  s.setFormula('A1', '=SEQUENCE(1,3)');
  new WorkbookEvaluator(wb, FUNCTIONS).recalcAll();
  assert.equal(String(s.get('A1')), '#SPILL!');
});
