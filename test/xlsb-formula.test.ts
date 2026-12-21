/**
 * .xlsb の数式ラウンドトリップテスト。
 *
 * Workbook に値と数式を入れ、writeXlsbBuffer -> readXlsbBuffer して
 * 数式文字列が復元され、値も一致することを検証する。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/workbook.ts';
import { XlError } from '../src/value.ts';
import { readXlsbBuffer } from '../src/xlsb.ts';
import { writeXlsbBuffer } from '../src/xlsb-writer.ts';
import { parseFormula } from '../src/parser.ts';
import { serializeFormula } from '../src/serialize.ts';

/** 数式がパース可能であることを確認し、正規化した文字列を返す。 */
function assertParseable(formula: string): string {
  const normalized = '=' + serializeFormula(parseFormula(formula));
  // 正規化した文字列がもう一度パースできることまで確認する
  assert.doesNotThrow(() => parseFormula(normalized), `パース不能: ${formula}`);
  return normalized;
}

function roundtrip(wb: Workbook) {
  return readXlsbBuffer(writeXlsbBuffer(wb));
}

test('算術演算子の数式と値がラウンドトリップする', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Arith');
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('B1', 3);
  sheet.setFormula('C1', '=A1+A2');
  sheet.set('C1', 3);
  sheet.setFormula('C2', '=B1*A2-A1');
  sheet.set('C2', 5);

  const result = roundtrip(wb);
  const back = result.sheet;
  assert.equal(back.get('C1'), 3);
  assert.equal(back.get('C2'), 5);
  assert.equal(back.getFormula('C1'), '=A1+A2');
  assert.equal(back.getFormula('C2'), '=B1*A2-A1');
  assert.equal(result.formulas.get('C1'), '=A1+A2');
  assert.equal(result.formulas.get('C2'), '=B1*A2-A1');
  assertParseable(back.getFormula('C1')!);
  assertParseable(back.getFormula('C2')!);
});

test('範囲参照と関数 (SUM/ROUND) を復元できる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Func');
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('B1', 3);
  sheet.set('B2', 4);
  sheet.setFormula('D1', '=SUM(A1:B2)');
  sheet.set('D1', 10);
  sheet.setFormula('D2', '=ROUND(A1/3,2)');
  sheet.set('D2', 0.33);

  const result = roundtrip(wb);
  const back = result.sheet;
  assert.equal(back.get('D1'), 10);
  assert.equal(back.get('D2'), 0.33);
  assert.equal(back.getFormula('D1'), '=SUM(A1:B2)');
  assert.equal(back.getFormula('D2'), '=ROUND(A1/3,2)');
  assertParseable(back.getFormula('D1')!);
  assertParseable(back.getFormula('D2')!);
});

test('文字列数式 (連結・文字列リテラル・日本語) を復元できる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Text');
  sheet.set('A1', 1);
  sheet.set('B1', 3);
  sheet.setFormula('E1', '=A1&"-x"');
  sheet.set('E1', '1-x');
  sheet.setFormula('E2', '="日本語"&B1');
  sheet.set('E2', '日本語3');

  const result = roundtrip(wb);
  const back = result.sheet;
  assert.equal(back.get('E1'), '1-x');
  assert.equal(back.get('E2'), '日本語3');
  assert.equal(back.getFormula('E1'), '=A1&"-x"');
  assert.equal(back.getFormula('E2'), '="日本語"&B1');
  assertParseable(back.getFormula('E1')!);
  assertParseable(back.getFormula('E2')!);
});

test('真偽値・エラー結果の数式を復元できる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Mixed');
  sheet.set('A1', 1);
  sheet.set('B1', 3);
  sheet.setFormula('F1', '=A1<B1');
  sheet.set('F1', true);
  sheet.setFormula('G1', '=1/0');
  sheet.set('G1', new XlError('#DIV/0!'));

  const result = roundtrip(wb);
  const back = result.sheet;
  assert.equal(back.get('F1'), true);
  const err = back.get('G1');
  assert.ok(err instanceof XlError);
  assert.equal(err.code, '#DIV/0!');
  assert.equal(back.getFormula('F1'), '=A1<B1');
  assert.equal(back.getFormula('G1'), '=1/0');
  assertParseable(back.getFormula('F1')!);
  assertParseable(back.getFormula('G1')!);
});

test('絶対・相対参照の $ が保たれる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Refs');
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('B1', 3);
  sheet.setFormula('H1', '=$A$1+A$2+$B1');
  sheet.set('H1', 6);

  const back = roundtrip(wb).sheet;
  assert.equal(back.get('H1'), 6);
  assert.equal(back.getFormula('H1'), '=$A$1+A$2+$B1');
  assertParseable(back.getFormula('H1')!);
});

test('単項演算子とパーセントを復元できる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Unary');
  sheet.set('A1', 1);
  sheet.setFormula('I1', '=-A1%');
  sheet.set('I1', -0.01);

  const back = roundtrip(wb).sheet;
  assert.equal(back.get('I1'), -0.01);
  assert.equal(back.getFormula('I1'), '=-A1%');
  assertParseable(back.getFormula('I1')!);
});

test('複数シートでも数式がシートごとに復元される', () => {
  const wb = new Workbook();
  const first = wb.addSheet('First');
  first.set('A1', 2);
  first.setFormula('B1', '=A1*10');
  first.set('B1', 20);
  const second = wb.addSheet('Second');
  second.set('A1', 5);
  second.setFormula('B1', '=ABS(A1-8)');
  second.set('B1', 3);

  const { workbook, formulas } = roundtrip(wb);
  assert.equal(workbook.getSheet('First')!.getFormula('B1'), '=A1*10');
  assert.equal(workbook.getSheet('Second')!.getFormula('B1'), '=ABS(A1-8)');
  assert.equal(workbook.getSheet('First')!.get('B1'), 20);
  assert.equal(workbook.getSheet('Second')!.get('B1'), 3);
  assert.equal(formulas.get('B1'), '=ABS(A1-8)'); // 最後のシートの同名セルで上書き
});

test('エンコードできない数式は値だけを書き、数式は復元されない', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Fallback');
  sheet.setFormula('J1', '=SOMENAME+1');
  sheet.set('J1', 5);

  const result = roundtrip(wb);
  assert.equal(result.sheet.get('J1'), 5);
  assert.equal(result.sheet.getFormula('J1'), undefined);
  assert.equal(result.formulas.size, 0);
});

test('ファイルパス経由でも数式を読み書きできる', async () => {
  const { mkdtempSync, rmSync } = await import('node:fs');
  const { tmpdir } = await import('node:os');
  const { join } = await import('node:path');
  const { writeXlsb } = await import('../src/xlsb-writer.ts');
  const { readXlsb } = await import('../src/xlsb.ts');

  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-xlsb-formula-'));
  try {
    const wb = new Workbook();
    const sheet = wb.addSheet('Saved');
    sheet.set('A1', 4);
    sheet.setFormula('B1', '=A1^2');
    sheet.set('B1', 16);

    const path = join(dir, 'formula.xlsb');
    writeXlsb(wb, path);
    const back = readXlsb(path).sheet;
    assert.equal(back.get('B1'), 16);
    assert.equal(back.getFormula('B1'), '=A1^2');
    assertParseable(back.getFormula('B1')!);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
