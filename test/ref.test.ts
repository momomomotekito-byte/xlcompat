import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, Sheet, XlError, recalc } from '../src/index.ts';
import type { FunctionImpl } from '../src/evaluator.ts';
import { REF_FUNCTIONS } from '../src/functions/ref.ts';

// src/index.ts は編集せず、関数表をテスト側で合成して recalc に渡す
const FUNCS: ReadonlyMap<string, FunctionImpl> = new Map([
  ...FUNCTIONS,
  ...Object.entries(REF_FUNCTIONS),
]);

function ev(formula: string, sheet: Sheet = new Sheet()): unknown {
  return recalc(formula, sheet, FUNCS);
}

function errCode(v: unknown): string {
  assert.ok(v instanceof XlError, `expected XlError, got ${String(v)}`);
  return v.code;
}

function makeSheet(): Sheet {
  const s = new Sheet();
  s.set('A1', 5);
  s.set('A2', 'text');
  s.set('A3', 10);
  s.set('B1', true);
  s.set('B3', 20);
  return s;
}

test('ROW / COLUMN', () => {
  const s = makeSheet();
  assert.equal(ev('=ROW()', s), 1);
  assert.equal(ev('=ROW(A5:A7)', s), 5);
  assert.equal(ev('=COLUMN()', s), 1);
  assert.equal(ev('=COLUMN(C1:C3)', s), 3);
});

test('ROWS / COLUMNS', () => {
  const s = makeSheet();
  assert.equal(ev('=ROWS(A1:B3)', s), 3);
  assert.equal(ev('=COLUMNS(A1:B3)', s), 2);
  assert.equal(ev('=ROWS(A1:A3)', s), 3);
  assert.equal(ev('=COLUMNS(5)', s), 1);
});

test('ADDRESS (A1 形式)', () => {
  assert.equal(ev('=ADDRESS(2,3)'), '$C$2');
  assert.equal(ev('=ADDRESS(2,3,2)'), 'C$2');
  assert.equal(ev('=ADDRESS(2,3,3)'), '$C2');
  assert.equal(ev('=ADDRESS(2,3,4)'), 'C2');
  assert.equal(ev('=ADDRESS(1,1)'), '$A$1');
  assert.equal(ev('=ADDRESS(1,28)'), '$AB$1');
});

test('ADDRESS (R1C1 形式とシート名)', () => {
  assert.equal(ev('=ADDRESS(2,3,1,FALSE)'), 'R2C3');
  assert.equal(ev('=ADDRESS(2,3,4,FALSE)'), 'R[2]C[3]');
  assert.equal(ev('=ADDRESS(2,3,2,FALSE)'), 'R2C[3]');
  assert.equal(ev('=ADDRESS(2,3,3,FALSE)'), 'R[2]C3');
  assert.equal(ev('=ADDRESS(2,3,1,TRUE,"Sheet1")'), 'Sheet1!$C$2');
  assert.equal(ev('=ADDRESS(2,3,1,TRUE,"My Sheet")'), "'My Sheet'!$C$2");
});

test('ADDRESS のエラー', () => {
  assert.equal(errCode(ev('=ADDRESS(0,1)')), '#VALUE!');
  assert.equal(errCode(ev('=ADDRESS(1,1,5)')), '#VALUE!');
  assert.equal(ev('=ADDRESS(1,1,1,TRUE)'), '$A$1');
});

test('CELL: address / col / row は参照の座標を返す', () => {
  const s = makeSheet();
  assert.equal(ev('=CELL("address",A1:A3)', s), 'A1');
  assert.equal(ev('=CELL("col",A1:B3)', s), 1);
  assert.equal(ev('=CELL("row",A1:B3)', s), 1);
  // 単一セル参照でも座標が取れる (Excel は $A$1 形式)
  assert.equal(ev('=CELL("address",A1)', s), 'A1');
});

test('CELL: contents / type', () => {
  const s = makeSheet();
  assert.equal(ev('=CELL("contents",A1)', s), 5);
  assert.equal(ev('=CELL("contents",A2)', s), 'text');
  assert.equal(ev('=CELL("type",A1)', s), 'v');
  assert.equal(ev('=CELL("type",A2)', s), 'l');
  assert.equal(ev('=CELL("type",A4)', s), 'b');
});

test('INFO', () => {
  assert.equal(ev('=INFO("numfile")'), 1);
  assert.equal(ev('=INFO("recalc")'), 'Automatic');
  assert.equal(ev('=INFO("release")'), '24');
  assert.equal(ev('=INFO("system")'), 'pcdos');
  assert.equal(errCode(ev('=INFO("unknown")')), '#N/A');
});

test('ISREF', () => {
  const s = makeSheet();
  assert.equal(ev('=ISREF(A1:A3)', s), true);
  assert.equal(ev('=ISREF(5)', s), false);
});

test('HYPERLINK', () => {
  assert.equal(ev('=HYPERLINK("https://example.com")'), 'https://example.com');
  assert.equal(ev('=HYPERLINK("https://example.com","例")'), '例');
});
