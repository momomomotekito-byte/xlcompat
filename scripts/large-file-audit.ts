/**
 * 大規模ファイル監査: メモリと時間。
 *
 *   node scripts/large-file-audit.ts
 *
 * より正確なメモリ数値を得たい場合:
 *   node --expose-gc --max-old-space-size=4096 scripts/large-file-audit.ts
 *
 * 1) XlsxStreamWriter で 100,000 行 x 10 列 (100 万セル) の xlsx を一時ファイルへ書く
 * 2) readXlsxStream で読み、セル数を数える
 * 3) readXlsx で同じファイルを通常読み込みし、ストリーミングとの差を見る
 * 4) 100 万セルの数式入りワークブックを作り、recalcWorkbook の時間とメモリを測る
 *
 * 計測はすべて同一プロセス内。--expose-gc が無い場合、heapUsed は GC のタイミングに
 * 左右される点に注意 (差分の目安として読む)。
 */

import {
  Workbook,
  XlsxStreamWriter,
  readXlsx,
  readXlsxStream,
  recalcWorkbook,
} from '../src/index.ts';
import type { XlsxWorkbook } from '../src/index.ts';
import { mkdtempSync, rmSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { getHeapStatistics } from 'node:v8';

// ---------------------------------------------------------------------------
// 計測ユーティリティ
// ---------------------------------------------------------------------------

interface AuditRow {
  operation: string;
  ms: number;
  heapDeltaMb: number;
  peakMb: number;
  note: string;
}

const MB = 1024 * 1024;

function heapMb(): number {
  return process.memoryUsage().heapUsed / MB;
}

function forceGc(): void {
  const gc = (globalThis as { gc?: () => void }).gc;
  if (gc !== undefined) gc();
}

const hasGc = (globalThis as { gc?: () => void }).gc !== undefined;

/**
 * 同期処理を 1 回計測する。処理中に sample() を呼ぶと、その時点の heapUsed を
 * ピークとして記録できる (同期呼び出しの内部は外から観測できないため、
 * ループの切れ目で呼ぶ)。
 */
function measure(
  operation: string,
  note: string,
  work: (sample: () => void) => void,
): AuditRow {
  forceGc();
  const base = heapMb();
  let peak = base;
  const sample = (): void => {
    const h = heapMb();
    if (h > peak) peak = h;
  };
  const start = performance.now();
  work(sample);
  const ms = performance.now() - start;
  const after = heapMb();
  if (after > peak) peak = after;
  return { operation, ms, heapDeltaMb: after - base, peakMb: peak, note };
}

// ---------------------------------------------------------------------------
// 1〜3: xlsx の書き込み・ストリーミング読み込み・通常読み込み
// ---------------------------------------------------------------------------

const ROWS = 100_000;
const COLS = 10;

function buildRowCells(row: number): { col: number; value: number | string; formula?: string }[] {
  const cells: { col: number; value: number | string; formula?: string }[] = [];
  for (let col = 0; col < COLS; col++) {
    if (col === 2) {
      cells.push({ col, value: `label-${row}-${col}` });
    } else if (col === COLS - 1) {
      // 数式 + キャッシュ値
      cells.push({ col, value: row * COLS + col, formula: `=A${row + 1}+${col}` });
    } else {
      cells.push({ col, value: row * COLS + col + 0.5 });
    }
  }
  return cells;
}

function auditXlsx(dir: string): { rows: AuditRow[]; streamCells: number; loadedCells: number; fileBytes: number } {
  const file = join(dir, 'large.xlsx');
  const rows: AuditRow[] = [];
  let streamCells = 0;
  let loadedCells = 0;
  let normalWorkbook: XlsxWorkbook | undefined;

  // 1) ストリーミング書き込み
  rows.push(
    measure('xlsx 書き込み (ストリーム)', `${ROWS} 行 x ${COLS} 列 = ${ROWS * COLS} セル`, (sample) => {
      const writer = new XlsxStreamWriter(file, 'Large');
      for (let r = 0; r < ROWS; r++) {
        writer.writeRow(r, buildRowCells(r));
        if (r % 5000 === 0) sample();
      }
      writer.close();
      sample();
    }),
  );

  // 2) ストリーミング読み込み
  rows.push(
    measure('xlsx 読み込み (ストリーム)', 'セルを 1 個ずつ処理、DOM なし', (sample) => {
      readXlsxStream(file, () => {
        streamCells++;
        if (streamCells % 50_000 === 0) sample();
      });
      sample();
    }),
  );

  // 3) 通常読み込み (シート XML 全体の DOM を作る)
  rows.push(
    measure('xlsx 読み込み (通常)', 'readXlsx: シート XML 全部を DOM 化', (sample) => {
      normalWorkbook = readXlsx(file);
      loadedCells = normalWorkbook.sheet.cellEntries().length;
      // 同期呼び出しの内部は観測できないため、戻った直後の値が唯一のサンプル
      sample();
    }),
  );

  // 後続の計測にメモリが残らないよう参照を切る (--expose-gc 時のみ実際に解放される)
  normalWorkbook = undefined;
  forceGc();

  return { rows, streamCells, loadedCells, fileBytes: statSync(file).size };
}

// ---------------------------------------------------------------------------
// 4: 100 万セルの数式入りワークブック + recalcWorkbook
// ---------------------------------------------------------------------------

const RECALC_ROWS = 100_000;
const RECALC_COLS = 10;

function buildFormulaWorkbook(): Workbook {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Formulas');
  for (let r = 1; r <= RECALC_ROWS; r++) {
    sheet.set(`A${r}`, r);
    sheet.setFormula(`B${r}`, `=A${r}*2`);
    sheet.setFormula(`C${r}`, `=B${r}+1`);
    sheet.setFormula(`D${r}`, `=C${r}-A${r}`);
    sheet.setFormula(`E${r}`, `=SUM(A${r}:D${r})`);
    sheet.setFormula(`F${r}`, `=A${r}/3`);
    sheet.setFormula(`G${r}`, `=MOD(A${r},7)`);
    sheet.setFormula(`H${r}`, `=IF(A${r}>10,A${r},-A${r})`);
    sheet.setFormula(`I${r}`, `=E${r}/2`);
    sheet.setFormula(`J${r}`, `=ROUND(F${r},2)`);
  }
  return workbook;
}

function auditRecalc(): AuditRow[] {
  const rows: AuditRow[] = [];
  let workbook: Workbook | undefined;

  rows.push(
    measure('ワークブック構築 (100 万セル)', `${RECALC_ROWS} 行 x ${RECALC_COLS} 列 (90 万式)`, (sample) => {
      workbook = buildFormulaWorkbook();
      sample();
    }),
  );

  const wb = workbook!;
  let errors = -1;
  rows.push(
    measure('recalcWorkbook', '依存関係を解決して全数式を評価', (sample) => {
      const result = recalcWorkbook(wb);
      errors = result.errors;
      sample();
    }),
  );
  rows[rows.length - 1]!.note += ` (errors=${errors})`;
  workbook = undefined;
  forceGc();
  return rows;
}

// ---------------------------------------------------------------------------
// 出力
// ---------------------------------------------------------------------------

/** 全角文字を 2 桁として数える (表の桁ずれ防止)。 */
function displayWidth(text: string): number {
  let width = 0;
  for (const ch of text) {
    const code = ch.codePointAt(0) ?? 0;
    width += code >= 0x1100 && (code <= 0x115f || (code >= 0x2e80 && code <= 0xa4cf) || code >= 0xac00) ? 2 : 1;
  }
  return width;
}

function pad(text: string, width: number, align: 'left' | 'right'): string {
  const space = Math.max(0, width - displayWidth(text));
  return align === 'left' ? text + ' '.repeat(space) : ' '.repeat(space) + text;
}

function fmt(n: number, digits = 1): string {
  return n.toFixed(digits);
}

function printTable(rows: AuditRow[]): void {
  const headers = ['操作', '時間 ms', 'heap 増分 MB', 'ピーク MB', '備考'];
  const widths = [28, 12, 14, 12, 44];
  const aligns: ('left' | 'right')[] = ['left', 'right', 'right', 'right', 'left'];
  const line = (cells: string[]): string =>
    cells.map((cell, i) => pad(cell, widths[i]!, aligns[i]!)).join('  ');

  console.log('');
  console.log(line(headers));
  console.log(widths.map((w) => '-'.repeat(w)).join('  '));
  for (const row of rows) {
    console.log(
      line([
        row.operation,
        fmt(row.ms),
        fmt(row.heapDeltaMb),
        fmt(row.peakMb),
        row.note,
      ]),
    );
  }
  console.log('');
}

function main(): void {
  console.log('xlcompat 大規模ファイル監査');
  console.log(
    `node ${process.version} / heap limit ${fmt(getHeapStatistics().heap_size_limit / MB, 0)} MB / gc 露出: ${hasGc ? 'あり' : 'なし'}`,
  );

  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-audit-'));
  try {
    const xlsx = auditXlsx(dir);
    const recalcRows = auditRecalc();
    const all = [...xlsx.rows, ...recalcRows];
    printTable(all);

    const MBper = (b: number): string => `${fmt(b / MB)} MB`;
    console.log(`一時ファイル: ${dir}\\large.xlsx (${MBper(xlsx.fileBytes)})`);
    console.log(`ストリームで数えたセル数: ${xlsx.streamCells.toLocaleString()}`);
    console.log(`通常読み込みで保持したセル数: ${xlsx.loadedCells.toLocaleString()}`);

    // 7) 警告
    const streamRead = xlsx.rows[1]!;
    const normalRead = xlsx.rows[2]!;
    const warnings: string[] = [];
    if (streamRead.heapDeltaMb >= normalRead.heapDeltaMb) {
      warnings.push(
        `ストリーミング読み込みの heap 増分 (${fmt(streamRead.heapDeltaMb)} MB) が通常読み込み (${fmt(normalRead.heapDeltaMb)} MB) 以上です。` +
          'readXlsxStream はシート XML 全体を展開してから走査するため、セル数に比例したメモリを使う可能性があります。',
      );
    }
    if (streamRead.peakMb - streamRead.heapDeltaMb > 200) {
      warnings.push(
        `ストリーミング読み込みのピークが大きいです (ピーク ${fmt(streamRead.peakMb)} MB)。ZIP エントリの展開バッファを疑ってください。`,
      );
    }
    if (streamRead.heapDeltaMb > 100) {
      warnings.push(
        `ストリーミング読み込み後も ${fmt(streamRead.heapDeltaMb)} MB が残っています (GC 未実行の可能性)。--expose-gc で再計測すると正確です。`,
      );
    }
    if (warnings.length > 0) {
      console.log('');
      console.log('警告:');
      for (const warning of warnings) console.log(`  - ${warning}`);
    } else {
      console.log('');
      console.log('警告: なし (ストリーミングは通常読み込みより少ないメモリで済んでいます)');
    }

    console.log('');
    console.log('補足: 既定の max-old-space-size では足りない場合は');
    console.log('  node --max-old-space-size=4096 scripts/large-file-audit.ts');
    console.log('のように増やしてください。正確なメモリ数値には --expose-gc を併用します。');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

main();
