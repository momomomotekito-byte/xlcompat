import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { XlsxStreamWriter } from '../src/xlsx-stream-writer.ts';
import { readXlsx } from '../src/xlsx.ts';
import { formatRef } from '../src/sheet.ts';
import { XlError } from '../src/value.ts';

/** 一時ディレクトリに .xlsx を書き、読み戻す。 */
function withTempFile(run: (path: string) => void): void {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-stream-'));
  try {
    run(join(dir, 'out.xlsx'));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

test('10000 行 × 5 列の数値をストリーミング書き込みして読み戻せる', () => {
  withTempFile((path) => {
    const ROWS = 10000;
    const COLS = 5;

    const writer = new XlsxStreamWriter(path, 'Data');
    for (let r = 0; r < ROWS; r++) {
      const cells: { col: number; value: number }[] = [];
      for (let c = 0; c < COLS; c++) cells.push({ col: c, value: r * COLS + c + 0.5 });
      writer.writeRow(r, cells);
    }
    writer.close();

    const result = readXlsx(path);
    assert.equal(result.sheet.name, 'Data');

    // 先頭・中間・末尾
    for (const r of [0, 1, 5000, ROWS - 1]) {
      for (let c = 0; c < COLS; c++) {
        assert.equal(result.sheet.get(formatRef(c, r)), r * COLS + c + 0.5);
      }
    }

    // 全セルが漏れなく書かれている
    let count = 0;
    for (const _ of result.sheet.cellEntries()) count++;
    assert.equal(count, ROWS * COLS);
  });
});

test('文字列・真偽値・エラー・数式 (キャッシュ値付き) を書き込める', () => {
  withTempFile((path) => {
    const writer = new XlsxStreamWriter(path);
    writer.writeRow(0, [
      { col: 0, value: 'こんにちは' },
      { col: 1, value: 'A & B < C > D "quote" \'apos\'' },
      { col: 2, value: true },
      { col: 3, value: false },
      { col: 4, value: new XlError('#DIV/0!') },
    ]);
    writer.writeRow(1, [
      { col: 0, value: 3, formula: '=1+2' },
      { col: 1, value: 5, formula: 'A2*2-1' },
      { col: 2, value: '合計 5', formula: '="合計 "&B2' },
    ]);
    writer.close();

    const sheet = readXlsx(path).sheet;
    assert.equal(sheet.get('A1'), 'こんにちは');
    assert.equal(sheet.get('B1'), 'A & B < C > D "quote" \'apos\'');
    assert.equal(sheet.get('C1'), true);
    assert.equal(sheet.get('D1'), false);

    const err = sheet.get('E1');
    assert.ok(err instanceof XlError);
    assert.equal((err as XlError).code, '#DIV/0!');

    assert.equal(sheet.get('A2'), 3);
    assert.equal(sheet.getFormula('A2'), '=1+2');
    assert.equal(sheet.get('B2'), 5);
    assert.equal(sheet.getFormula('B2'), '=A2*2-1');
    assert.equal(sheet.get('C2'), '合計 5');
    assert.equal(sheet.getFormula('C2'), '="合計 "&B2');
  });
});

test('空セルは読み戻しで null になり、後続セルは保持される', () => {
  withTempFile((path) => {
    const writer = new XlsxStreamWriter(path);
    writer.writeRow(0, [
      { col: 0, value: 1 },
      { col: 1, value: null },
      { col: 2, value: 3 },
    ]);
    writer.writeRow(1, [{ col: 4, value: 'sparse' }]);
    writer.close();

    const sheet = readXlsx(path).sheet;
    assert.equal(sheet.get('A1'), 1);
    assert.equal(sheet.get('B1'), null);
    assert.equal(sheet.get('C1'), 3);
    assert.equal(sheet.get('E2'), 'sparse');
  });
});

test('close() は冪等で、close 後の writeRow は例外になる', () => {
  withTempFile((path) => {
    const writer = new XlsxStreamWriter(path);
    writer.writeRow(0, [{ col: 0, value: 1 }]);
    writer.close();
    writer.close(); // 二度目は何もしない
    assert.throws(() => writer.writeRow(1, [{ col: 0, value: 2 }]));
  });
});
