import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readStyledXlsx } from '../src/styled.ts';

test('sample.xlsx のスタイルを読める', () => {
  const wb = readStyledXlsx('oracle/sample.xlsx');
  assert.ok(wb.workbook.getSheet('Sheet1'));
  // A1 には Excel の既定スタイルが付いているはず
  const style = wb.styleOf('Sheet1', 'A1');
  assert.ok(style);
  assert.equal(typeof style.formatCode, 'string');
  assert.equal(typeof style.fontName, 'string');
});

test('存在しないセルは undefined', () => {
  const wb = readStyledXlsx('oracle/sample.xlsx');
  assert.equal(wb.styleOf('Sheet1', 'ZZ999'), undefined);
  assert.equal(wb.styleOf('NoSuchSheet', 'A1'), undefined);
});
