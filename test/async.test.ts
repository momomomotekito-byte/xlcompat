import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  readCsvAsync,
  readXlsxAsync,
  readXlsxStreamAsync,
  writeCsvAsync,
  writeXlsxAsync,
} from '../src/async.ts';
import { Workbook } from '../src/workbook.ts';
import type { StreamCell } from '../src/xlsx-stream.ts';
import type { ExcelValue } from '../src/value.ts';

/** テストごとの一時ディレクトリを作り、終了時に必ず消す。 */
async function makeTempDir(t: { after(fn: () => void | Promise<void>): void }): Promise<string> {
  const dir = await mkdtemp(join(tmpdir(), 'xlcompat-async-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  return dir;
}

test('xlsx: 非同期で書き出して読み戻す (往復)', async (t) => {
  const dir = await makeTempDir(t);
  const path = join(dir, 'roundtrip.xlsx');

  const workbook = new Workbook();
  const sheet = workbook.addSheet('Sheet1');
  sheet.set('A1', 42);
  sheet.set('B2', 'hello');
  sheet.set('C3', true);
  sheet.set('D4', null);

  await writeXlsxAsync(workbook, path);
  const back = await readXlsxAsync(path);

  assert.equal(back.sheet.get('A1'), 42);
  assert.equal(back.sheet.get('B2'), 'hello');
  assert.equal(back.sheet.get('C3'), true);
  assert.equal(back.sheet.get('D4'), null);
});

test('xlsx: readXlsxStreamAsync が全セルをコールバックに渡す', async (t) => {
  const dir = await makeTempDir(t);
  const path = join(dir, 'stream.xlsx');

  const workbook = new Workbook();
  const sheet = workbook.addSheet('Sheet1');
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  await writeXlsxAsync(workbook, path);

  const cells: StreamCell[] = [];
  await readXlsxStreamAsync(path, (cell) => cells.push(cell));

  const a1 = cells.find((c) => c.ref === 'A1');
  const a2 = cells.find((c) => c.ref === 'A2');
  assert.ok(a1, 'A1 が読み込まれる');
  assert.ok(a2, 'A2 が読み込まれる');
  assert.equal(a1.value, 1);
  assert.equal(a2.value, 2);
});

test('csv: 非同期で書き出して読み戻す (往復)', async (t) => {
  const dir = await makeTempDir(t);
  const path = join(dir, 'roundtrip.csv');

  const rows: ExcelValue[][] = [
    ['name', 'n', 'flag'],
    ['alpha', 1, true],
    ['beta', 2.5, false],
    [null, 0, null],
  ];

  await writeCsvAsync(rows, path);
  const back = await readCsvAsync(path);

  assert.deepEqual(back, rows);
});

test('存在しないファイルは reject する', async (t) => {
  const dir = await makeTempDir(t);
  const missing = join(dir, 'does-not-exist.xlsx');

  await assert.rejects(readXlsxAsync(missing), { code: 'ENOENT' });
  await assert.rejects(readCsvAsync(missing), { code: 'ENOENT' });
});

test('types/index.d.ts が構文的に妥当 (存在・export・括弧の対応)', async () => {
  const path = fileURLToPath(new URL('../types/index.d.ts', import.meta.url));
  const text = await readFile(path, 'utf8');

  assert.ok(text.length > 0, '空ではない');
  assert.match(text, /\bexport\b/, 'export を含む');

  // 文字列リテラルとコメントを無視して括弧の対応を確認する。
  const pairs: Record<string, string> = { ')': '(', ']': '[', '}': '{' };
  const stack: string[] = [];
  let quote: string | null = null;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (quote !== null) {
      if (ch === '\\') {
        i++;
      } else if (ch === quote) {
        quote = null;
      }
      continue;
    }
    if (ch === '"' || ch === "'" || ch === '`') {
      quote = ch;
      continue;
    }
    if (ch === '/' && text[i + 1] === '/') {
      while (i < text.length && text[i] !== '\n') i++;
      continue;
    }
    if (ch === '/' && text[i + 1] === '*') {
      i += 2;
      while (i < text.length && !(text[i] === '*' && text[i + 1] === '/')) i++;
      i++;
      continue;
    }
    if (ch === '(' || ch === '[' || ch === '{') {
      stack.push(ch);
    } else if (ch in pairs) {
      assert.equal(stack.pop(), pairs[ch], `位置 ${i} の ${ch} が対応していない`);
    }
  }

  assert.equal(stack.length, 0, '閉じられていない括弧がある');
});
