/**
 * .xlsb ライターのラウンドトリップテスト。
 *
 * Workbook に値を入れ、writeXlsbBuffer / writeXlsb で書き出し、
 * readXlsbBuffer / readXlsb で読み戻して値を検証する。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Workbook } from '../src/workbook.ts';
import { XlError } from '../src/value.ts';
import { readXlsb, readXlsbBuffer } from '../src/xlsb.ts';
import { writeXlsb, writeXlsbBuffer } from '../src/xlsb-writer.ts';

test('数値セルを書き出して読み戻せる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Numbers');
  sheet.set('A1', 42);
  sheet.set('B1', -3.5);
  sheet.set('C1', 12345.678);
  sheet.set('A2', 0);
  sheet.set('B2', 1e20);

  const { sheet: back } = readXlsbBuffer(writeXlsbBuffer(wb));
  assert.equal(back.get('A1'), 42);
  assert.equal(back.get('B1'), -3.5);
  assert.equal(back.get('C1'), 12345.678);
  assert.equal(back.get('A2'), 0);
  assert.equal(back.get('B2'), 1e20);
});

test('文字列セル (日本語含む) を共有文字列として読み戻せる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Text');
  sheet.set('A1', 'hello');
  sheet.set('B1', '日本語');
  sheet.set('A2', 'hello'); // 重複は共有
  sheet.set('B2', '');

  const { sheet: back } = readXlsbBuffer(writeXlsbBuffer(wb));
  assert.equal(back.get('A1'), 'hello');
  assert.equal(back.get('B1'), '日本語');
  assert.equal(back.get('A2'), 'hello');
  assert.equal(back.get('B2'), '');
});

test('真偽値・エラーを読み戻せる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Mixed');
  sheet.set('A1', true);
  sheet.set('B1', false);
  sheet.set('C1', new XlError('#DIV/0!'));
  sheet.set('D1', new XlError('#N/A'));

  const { sheet: back } = readXlsbBuffer(writeXlsbBuffer(wb));
  assert.equal(back.get('A1'), true);
  assert.equal(back.get('B1'), false);

  const div0 = back.get('C1');
  assert.ok(div0 instanceof XlError);
  assert.equal(div0.code, '#DIV/0!');

  const na = back.get('D1');
  assert.ok(na instanceof XlError);
  assert.equal(na.code, '#N/A');
});

test('複数シートの名前と内容が保たれる', () => {
  const wb = new Workbook();
  wb.addSheet('First').set('A1', 1);
  wb.addSheet('Second').set('A1', 'two');
  wb.addSheet('Third').set('B2', 3.25);

  const { workbook, sheet } = readXlsbBuffer(writeXlsbBuffer(wb));
  assert.deepEqual(workbook.sheetNames(), ['First', 'Second', 'Third']);
  assert.equal(sheet.name, 'First');
  assert.equal(sheet.get('A1'), 1);
  assert.equal(workbook.getSheet('Second')!.get('A1'), 'two');
  assert.equal(workbook.getSheet('Third')!.get('B2'), 3.25);
});

test('空セルはレコードを書かず、読み戻すと null になる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Empty');
  sheet.set('A1', null);
  sheet.set('B2', 5);

  const { sheet: back } = readXlsbBuffer(writeXlsbBuffer(wb));
  assert.equal(back.get('A1'), null);
  assert.equal(back.get('B2'), 5);
});

test('writeXlsb はファイルパスに保存でき、readXlsb で読み戻せる', () => {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-xlsb-writer-'));
  try {
    const wb = new Workbook();
    wb.addSheet('Data').set('A1', '保存テスト');
    wb.addSheet('Sheet2').set('A1', 99);

    const path = join(dir, 'nested', 'out.xlsb');
    writeXlsb(wb, path);

    const { workbook, sheet } = readXlsb(path);
    assert.deepEqual(workbook.sheetNames(), ['Data', 'Sheet2']);
    assert.equal(sheet.get('A1'), '保存テスト');
    assert.equal(workbook.getSheet('Sheet2')!.get('A1'), 99);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('date1904 フラグが workbook.bin 経由で保たれる', () => {
  const wb = new Workbook();
  wb.date1904 = true;
  wb.addSheet('Dates').set('A1', 1);

  const { workbook } = readXlsbBuffer(writeXlsbBuffer(wb));
  assert.equal(workbook.date1904, true);
});
