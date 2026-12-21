import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, Workbook, XlError } from '../src/index.ts';
import { toMhtml } from '../src/export3.ts';

test('外部リンク: 登録した値を解決する', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  wb.setExternalValue('Book1.xlsx', 'Sheet1', 'A1', 42);
  assert.equal(recalc('=[Book1.xlsx]Sheet1!A1', s, undefined, wb), 42);
  assert.equal(recalc('=[Book1.xlsx]Sheet1!A1+1', s, undefined, wb), 43);
});

test('外部リンク: 未登録は #REF!', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  const v = recalc('=[Book1.xlsx]Sheet1!A1', s, undefined, wb);
  assert.ok(v instanceof XlError);
  assert.equal((v as XlError).code, '#REF!');
});

test('外部リンク: シート名なしの参照', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  wb.setExternalValue('Book1.xlsx', 'Data', 'B2', 7);
  assert.equal(recalc('=[Book1.xlsx]B2', s, undefined, wb), 7);
});

test('MHTML: MIME マルチパートとして出力する', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 1);
  s.set('B1', 'text');
  const mhtml = toMhtml(wb);
  assert.ok(mhtml.startsWith('MIME-Version: 1.0'));
  assert.match(mhtml, /multipart\/related/);
  assert.match(mhtml, /text\/html/);
  assert.ok(mhtml.includes('<table'));
  assert.ok(mhtml.includes('text'));
  assert.ok(mhtml.trimEnd().endsWith('--'));
});
