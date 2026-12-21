import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Workbook } from '../src/workbook.ts';
import { readXlsx } from '../src/xlsx.ts';
import { writeXlsx } from '../src/xlsx-writer.ts';
import { XlError } from '../src/value.ts';

/** 一時ディレクトリに .xlsx を吐き、読み戻す。 */
function roundTrip(build: (wb: Workbook) => void): ReturnType<typeof readXlsx> {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-writer-'));
  try {
    const wb = new Workbook();
    build(wb);
    const path = join(dir, 'out.xlsx');
    writeXlsx(wb, path);
    return readXlsx(path);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

test('値のラウンドトリップ (数値・文字列・真偽値・エラー・空セル)', () => {
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('Sheet1');
    sheet.set('A1', 42);
    sheet.set('A2', 3.5);
    sheet.set('A3', -0.25);
    sheet.set('B1', 'こんにちは');
    sheet.set('B2', 'A & B < C > D "quote" \'apos\'');
    sheet.set('B3', '');
    sheet.set('C1', true);
    sheet.set('C2', false);
    sheet.set('D1', new XlError('#DIV/0!'));
    sheet.set('A4', null);
  });

  const sheet = result.sheet;
  assert.equal(sheet.get('A1'), 42);
  assert.equal(sheet.get('A2'), 3.5);
  assert.equal(sheet.get('A3'), -0.25);
  assert.equal(sheet.get('B1'), 'こんにちは');
  assert.equal(sheet.get('B2'), 'A & B < C > D "quote" \'apos\'');
  assert.equal(sheet.get('B3'), '');
  assert.equal(sheet.get('C1'), true);
  assert.equal(sheet.get('C2'), false);

  const err = sheet.get('D1');
  assert.ok(err instanceof XlError);
  assert.equal((err as XlError).code, '#DIV/0!');

  // null セルは書き出さないので、読み戻しでも空 (null)
  assert.equal(sheet.get('A4'), null);
});

test('数式とキャッシュ値のラウンドトリップ', () => {
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('Calc');
    sheet.set('A1', 40);
    sheet.set('A2', 2);
    // キャッシュ値あり (数値)
    sheet.set('C1', 42);
    sheet.setFormula('C1', '=A1+A2');
    // キャッシュ値なし
    sheet.setFormula('C2', '=SUM(A1:A2)');
    // キャッシュ値が文字列
    sheet.set('C3', 'yes');
    sheet.setFormula('C3', '=IF(TRUE,"yes","no")');
    // キャッシュ値が真偽値
    sheet.set('C4', true);
    sheet.setFormula('C4', '=A1>A2');
  });

  const sheet = result.sheet;
  assert.equal(sheet.getFormula('C1'), '=A1+A2');
  assert.equal(sheet.get('C1'), 42);

  assert.equal(sheet.getFormula('C2'), '=SUM(A1:A2)');
  assert.equal(sheet.get('C2'), null);

  assert.equal(sheet.getFormula('C3'), '=IF(TRUE,"yes","no")');
  assert.equal(sheet.get('C3'), 'yes');

  assert.equal(sheet.getFormula('C4'), '=A1>A2');
  assert.equal(sheet.get('C4'), true);

  // 後方互換の formulas マップにも最初のシートの数式が入る
  assert.equal(result.formulas.get('C1'), '=A1+A2');
});

test('複数シートのラウンドトリップ', () => {
  const result = roundTrip((wb) => {
    const first = wb.addSheet('First');
    first.set('A1', 1);
    first.set('A2', 'one');
    const second = wb.addSheet('Second Sheet');
    second.set('B1', 2);
    second.set('B2', false);
  });

  const wb = result.workbook;
  assert.deepEqual(wb.sheetNames(), ['First', 'Second Sheet']);
  assert.equal(wb.getSheet('First')?.get('A1'), 1);
  assert.equal(wb.getSheet('First')?.get('A2'), 'one');
  assert.equal(wb.getSheet('Second Sheet')?.get('B1'), 2);
  assert.equal(wb.getSheet('Second Sheet')?.get('B2'), false);
  assert.equal(wb.getSheet('Second Sheet')?.get('A1'), null);
});

test('名前付き範囲のラウンドトリップ', () => {
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('Data');
    sheet.set('A1', 10);
    sheet.set('A2', 20);
    wb.setName('MyRange', 'Data!$A$1:$A$2');
  });

  // 名前は大文字小文字を区別しない (内部は大文字で保持)
  assert.equal(result.workbook.getName('MyRange'), 'Data!$A$1:$A$2');
  assert.equal(result.workbook.getName('myrange'), 'Data!$A$1:$A$2');
});

test('date1904 のラウンドトリップ', () => {
  const mac = roundTrip((wb) => {
    wb.date1904 = true;
    wb.addSheet('Sheet1').set('A1', 1);
  });
  assert.equal(mac.workbook.date1904, true);

  const win = roundTrip((wb) => {
    wb.addSheet('Sheet1').set('A1', 1);
  });
  assert.equal(win.workbook.date1904, false);
});
