import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Workbook } from '../src/workbook.ts';
import { readOds } from '../src/ods.ts';
import type { OdsWorkbook } from '../src/ods.ts';
import { writeOds, writeOdsBuffer } from '../src/ods-writer.ts';
import { XlError } from '../src/value.ts';

/** 一時ディレクトリに .ods を吐き、読み戻す。 */
function roundTrip(build: (wb: Workbook) => void): OdsWorkbook {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-ods-writer-'));
  try {
    const wb = new Workbook();
    build(wb);
    const path = join(dir, 'out.ods');
    writeOds(wb, path);
    return readOds(path);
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
    sheet.set('A4', 0);
    sheet.set('B1', 'こんにちは');
    sheet.set('B2', 'A & B < C > D "quote" \'apos\'');
    sheet.set('B3', '');
    sheet.set('C1', true);
    sheet.set('C2', false);
    sheet.set('D1', new XlError('#DIV/0!'));
    sheet.set('E4', null);
  });

  const sheet = result.sheet;
  assert.equal(sheet.get('A1'), 42);
  assert.equal(sheet.get('A2'), 3.5);
  assert.equal(sheet.get('A3'), -0.25);
  assert.equal(sheet.get('A4'), 0);
  assert.equal(sheet.get('B1'), 'こんにちは');
  assert.equal(sheet.get('B2'), 'A & B < C > D "quote" \'apos\'');
  assert.equal(sheet.get('B3'), '');
  assert.equal(sheet.get('C1'), true);
  assert.equal(sheet.get('C2'), false);

  // エラーは ODS では文字列として保存される
  assert.equal(sheet.get('D1'), '#DIV/0!');

  // null セルは書き出さないので、読み戻しでも空 (null)
  assert.equal(sheet.get('E4'), null);
});

test('空セル・空行があっても位置がずれない', () => {
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('Gaps');
    sheet.set('A1', 1);
    sheet.set('C1', 3); // B1 は空
    sheet.set('B3', 20); // 2 行目は空
    sheet.set('D5', 'x');
  });

  const sheet = result.sheet;
  assert.equal(sheet.get('A1'), 1);
  assert.equal(sheet.get('B1'), null);
  assert.equal(sheet.get('C1'), 3);
  assert.equal(sheet.get('B3'), 20);
  assert.equal(sheet.get('A3'), null);
  assert.equal(sheet.get('C3'), null);
  assert.equal(sheet.get('D5'), 'x');
  assert.equal(sheet.get('D4'), null);
});

test('数式のラウンドトリップ (値と best-effort な数式)', () => {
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
  assert.equal(sheet.get('C1'), 42);
  assert.equal(sheet.getFormula('C1'), '=A1+A2');

  assert.equal(sheet.get('C2'), null);
  assert.equal(sheet.getFormula('C2'), '=SUM(A1:A2)');

  assert.equal(sheet.get('C3'), 'yes');
  assert.equal(sheet.getFormula('C3'), '=IF(TRUE,"yes","no")');

  assert.equal(sheet.get('C4'), true);
  assert.equal(sheet.getFormula('C4'), '=A1>A2');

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

test('ZIP 構造: mimetype が先頭かつ無圧縮 (STORED)', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  const buf = writeOdsBuffer(wb);

  // 先頭ローカルヘッダ
  assert.equal(buf.readUInt32LE(0), 0x04034b50);
  assert.equal(buf.readUInt16LE(8), 0, 'mimetype は STORED (method 0)');
  const nameLen = buf.readUInt16LE(26);
  const extraLen = buf.readUInt16LE(28);
  const name = buf.subarray(30, 30 + nameLen).toString('utf8');
  assert.equal(name, 'mimetype');

  const dataStart = 30 + nameLen + extraLen;
  const size = buf.readUInt32LE(18);
  assert.equal(
    buf.subarray(dataStart, dataStart + size).toString('utf8'),
    'application/vnd.oasis.opendocument.spreadsheet',
  );

  // 必須エントリがセントラルディレクトリに並んでいる
  const text = buf.toString('latin1');
  for (const entry of [
    'content.xml',
    'styles.xml',
    'meta.xml',
    'META-INF/manifest.xml',
  ]) {
    assert.ok(text.includes(entry), `${entry} が含まれる`);
  }
});

test('シート名・文字列の XML エスケープ', () => {
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('A & B < C > "D" \'E\'');
    sheet.set('A1', '<tag> & "quote" \'apos\'');
  });

  assert.deepEqual(result.workbook.sheetNames(), ['A & B < C > "D" \'E\'']);
  assert.equal(result.sheet.get('A1'), '<tag> & "quote" \'apos\'');
});
