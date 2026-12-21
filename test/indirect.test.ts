import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, Workbook, XlError } from '../src/index.ts';

function makeSheet(): Sheet {
  const s = new Sheet();
  s.set('A1', 42);
  s.set('A2', 10);
  s.set('A3', 20);
  return s;
}

test('INDIRECT: セル参照', () => {
  const s = makeSheet();
  assert.equal(recalc('=INDIRECT("A1")', s), 42);
  assert.equal(recalc('=INDIRECT("A1")+1', s), 43);
});

test('INDIRECT: 範囲を SUM に渡す', () => {
  const s = makeSheet();
  assert.equal(recalc('=SUM(INDIRECT("A1:A3"))', s), 72);
});

test('INDIRECT: シート間参照', () => {
  const wb = new Workbook();
  const s1 = wb.addSheet('Sheet1');
  const s2 = wb.addSheet('Data');
  s2.set('A1', 123);
  s2.set('B1', 7);
  assert.equal(recalc('=INDIRECT("Data!A1")', s1, undefined, wb), 123);
  assert.equal(recalc('=INDIRECT("Data!A1")+INDIRECT("Data!B1")', s1, undefined, wb), 130);
});

test('INDIRECT: クォートされたシート名', () => {
  const wb = new Workbook();
  const s1 = wb.addSheet('Sheet1');
  const s2 = wb.addSheet('Data Sheet');
  s2.set('A1', 55);
  assert.equal(recalc(`=INDIRECT("'Data Sheet'!A1")`, s1, undefined, wb), 55);
});

test('INDIRECT: 不正な参照は #REF!', () => {
  const s = makeSheet();
  const v = recalc('=INDIRECT("")', s);
  assert.ok(v instanceof XlError);
  assert.equal((v as XlError).code, '#REF!');
});

test('FORMULATEXT: 参照先の式を返す', () => {
  const s = makeSheet();
  s.setFormula('B1', '=A1+1');
  s.setFormula('B2', '=SUM(A1:A3)');
  assert.equal(recalc('=FORMULATEXT(B1)', s), '=A1+1');
  assert.equal(recalc('=FORMULATEXT(B2)', s), '=SUM(A1:A3)');
});

test('FORMULATEXT: 式がないセルは #N/A', () => {
  const s = makeSheet();
  const v = recalc('=FORMULATEXT(A1)', s);
  assert.ok(v instanceof XlError);
  assert.equal((v as XlError).code, '#N/A');
});
