import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readXlsx } from '../src/xlsx.ts';
import { readXlsxStream } from '../src/xlsx-stream.ts';
import type { StreamCell } from '../src/xlsx-stream.ts';
import { writeXlsx } from '../src/xlsx-writer.ts';
import { Workbook } from '../src/workbook.ts';
import { formatRef } from '../src/sheet.ts';
import { XlError } from '../src/value.ts';
import type { ExcelValue } from '../src/value.ts';

/** XlError はインスタンス比較だと読み手ごとに別物なのでコード文字列に寄せる。 */
function normalizeValue(v: ExcelValue): unknown {
  return v instanceof XlError ? `ERR:${v.code}` : v;
}

interface SheetSnapshot {
  cells: Map<string, unknown>;
  formulas: Map<string, string>;
}

/** readXlsx (DOM) 側の期待値。全シートを対象にする。 */
function snapshotWithReadXlsx(path: string): Map<string, SheetSnapshot> {
  const result = readXlsx(path);
  const out = new Map<string, SheetSnapshot>();
  for (const name of result.workbook.sheetNames()) {
    const sheet = result.workbook.getSheet(name)!;
    const cells = new Map<string, unknown>();
    for (const [ref, value] of sheet.cellEntries()) cells.set(ref, normalizeValue(value));
    const formulas = new Map<string, string>();
    for (const [ref, formula] of sheet.formulaEntries()) formulas.set(ref, formula);
    out.set(name, { cells, formulas });
  }
  return out;
}

/** readXlsxStream 側の実際値。 */
function snapshotWithStream(path: string): Map<string, SheetSnapshot> {
  const out = new Map<string, SheetSnapshot>();
  readXlsxStream(path, (cell: StreamCell) => {
    let snap = out.get(cell.sheet);
    if (!snap) {
      snap = { cells: new Map(), formulas: new Map() };
      out.set(cell.sheet, snap);
    }
    assert.ok(
      !snap.cells.has(cell.ref),
      `同じセルが二度ストリームされた: ${cell.sheet}!${cell.ref}`,
    );
    snap.cells.set(cell.ref, normalizeValue(cell.value));
    if (cell.formula !== null) snap.formulas.set(cell.ref, cell.formula);
  });
  return out;
}

function assertSameAsReadXlsx(path: string): void {
  const expected = snapshotWithReadXlsx(path);
  const actual = snapshotWithStream(path);
  assert.deepEqual([...actual.keys()], [...expected.keys()], 'シート名と順序');
  for (const [sheet, exp] of expected) {
    const act = actual.get(sheet)!;
    assert.deepEqual(act.cells, exp.cells, `${sheet}: セル値`);
    assert.deepEqual(act.formulas, exp.formulas, `${sheet}: 数式`);
  }
}

test('oracle/sample.xlsx: readXlsx と同じセル値・数式になる', () => {
  const sample = join(process.cwd(), 'oracle', 'sample.xlsx');
  if (existsSync(sample)) {
    assertSameAsReadXlsx(sample);
    return;
  }

  // サンプルが無い環境では writeXlsx で同等の入力を組み立てて比較する
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-stream-sample-'));
  try {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    data.set('A1', 123);
    data.set('A2', 77);
    const calc = wb.addSheet('Sheet1');
    calc.set('A1', 10);
    calc.set('A2', 20);
    calc.set('A3', 30);
    calc.set('B1', 'hello');
    calc.set('C1', 'big');
    calc.setFormula('C1', '=IF(A1>5,"big","small")');
    calc.set('D1', 246);
    calc.setFormula('D1', '=Data!A1*2');
    calc.setFormula('A3', '=SUM(A1:A2)');
    const path = join(dir, 'fallback.xlsx');
    writeXlsx(wb, path);
    assertSameAsReadXlsx(path);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('チャンク境界をまたぐセル・長い数式も readXlsx と一致する', () => {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-stream-chunk-'));
  try {
    const wb = new Workbook();
    const long = wb.addSheet('Long');
    for (let row = 0; row < 200; row++) {
      for (let col = 0; col < 15; col++) {
        const ref = formatRef(col, row);
        switch (col % 5) {
          case 0:
            long.set(ref, row * 1000 + col + 0.5);
            break;
          case 1:
            long.set(ref, `str-${row}-${col}-` + 'あ'.repeat(50));
            break;
          case 2:
            long.set(ref, row + col);
            long.setFormula(ref, `=SUM(A${row + 1}:B${row + 1})`);
            break;
          case 3:
            long.set(ref, col % 2 === 0);
            break;
          default:
            long.set(ref, new XlError('#N/A'));
            break;
        }
      }
    }
    // 64KB チャンクを何度もまたぐ巨大な数式 (キャッシュ値なし)
    long.setFormula('Z1', '="' + 'x'.repeat(70_000) + '"');
    // XML エスケープが必要な数式
    long.set('Z2', 'yes');
    long.setFormula('Z2', '=IF(A1<10,"yes&ok","no")');

    const second = wb.addSheet('Second Sheet');
    second.set('B1', 2);
    second.set('B2', false);
    second.set('B3', 'B & C < D > E "q" \'a\'');

    const path = join(dir, 'stress.xlsx');
    writeXlsx(wb, path);
    assertSameAsReadXlsx(path);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('数式は必ず "=" 始まりで、シート名が StreamCell に入る', () => {
  const sample = join(process.cwd(), 'oracle', 'sample.xlsx');
  assert.ok(existsSync(sample), 'oracle/sample.xlsx が必要');

  const formulas: string[] = [];
  const sheets = new Set<string>();
  readXlsxStream(sample, (cell) => {
    sheets.add(cell.sheet);
    if (cell.formula !== null) formulas.push(cell.formula);
  });

  assert.ok(formulas.length > 0);
  for (const f of formulas) assert.ok(f.startsWith('='), f);
  assert.deepEqual([...sheets].sort(), ['Data', 'Sheet1']);
});

test('存在しないファイルは例外になる', () => {
  const missing = join(tmpdir(), `xlcompat-missing-${process.pid}-${Date.now()}.xlsx`);
  assert.throws(() => readXlsxStream(missing, () => {}), /ENOENT/);
});
