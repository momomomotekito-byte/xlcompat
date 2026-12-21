/**
 * xlcompat のマイクロベンチマーク。
 *
 *   node bench/bench.ts
 *
 * 日付・乱数・マシン依存の入力は使わず、毎回同じ入力で計測する。
 * 各ベンチは warm-up を数回してから本計測し、表と JSON を標準出力に出す。
 */

import {
  recalc,
  recalcWorkbook,
  Sheet,
  Workbook,
  parseFormula,
  serializeFormula,
} from '../src/index.ts';

interface BenchResult {
  name: string;
  iterations: number;
  totalMs: number;
  opsPerSec: number;
}

/** 0 始まりの列番号を Excel の列名 (A, B, ..., AA) に変換する。 */
function columnName(col: number): string {
  let n = col + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

const WARMUP_RUNS = 3;

/**
 * fn を warm-up してから iterations 回計測する。
 * warm-up は本計測の 1 割 (最低 1 回・最大 iterations 回) を 3 セット。
 */
function runBench(name: string, iterations: number, fn: (index: number) => void): BenchResult {
  const warmupIterations = Math.min(
    iterations,
    Math.max(1, Math.round(iterations * 0.1)),
  );
  for (let run = 0; run < WARMUP_RUNS; run++) {
    for (let i = 0; i < warmupIterations; i++) fn(i);
  }

  const start = performance.now();
  for (let i = 0; i < iterations; i++) fn(i);
  const totalMs = performance.now() - start;

  return {
    name,
    iterations,
    totalMs,
    opsPerSec: totalMs > 0 ? (iterations * 1000) / totalMs : 0,
  };
}

function padEnd(text: string, width: number): string {
  return text.length >= width ? text : text + ' '.repeat(width - text.length);
}

function padStart(text: string, width: number): string {
  return text.length >= width ? text : ' '.repeat(width - text.length) + text;
}

function formatMicros(result: BenchResult): string {
  const micros = (result.totalMs * 1000) / result.iterations;
  return micros.toFixed(3);
}

function formatOpsPerSec(result: BenchResult): string {
  return Math.round(result.opsPerSec).toString();
}

function printTable(results: BenchResult[]): void {
  const headers = ['name', 'iterations', 'total ms', 'us/op', 'ops/sec'];
  const widths = [30, 12, 12, 12, 14];
  const line = (cells: string[]): string =>
    cells.map((cell, i) => (i === 0 ? padEnd(cell, widths[i]!) : padStart(cell, widths[i]!))).join('  ');

  console.log('');
  console.log(line(headers));
  console.log(widths.map((w) => '-'.repeat(w)).join('  '));
  for (const result of results) {
    console.log(
      line([
        result.name,
        result.iterations.toString(),
        result.totalMs.toFixed(2),
        formatMicros(result),
        formatOpsPerSec(result),
      ]),
    );
  }
  console.log('');
}

/** 100x100 のシート。A 列は定数、B 列以降は「左のセル + 上のセル」で依存チェーンを作る。 */
function buildWorkbook(size: number): Workbook {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Bench');

  for (let row = 0; row < size; row++) {
    sheet.set(`A${row + 1}`, row + 1);
  }
  for (let col = 1; col < size; col++) {
    for (let row = 0; row < size; row++) {
      const left = `${columnName(col - 1)}${row + 1}`;
      const above = row === 0 ? 'A1' : `${columnName(col)}${row}`;
      sheet.setFormula(`${columnName(col)}${row + 1}`, `=${left}+${above}`);
    }
  }
  return workbook;
}

function main(): void {
  // 1) 単純な数式 10 万回
  const simpleSheet = new Sheet('Simple');
  simpleSheet.set('A1', 1);
  simpleSheet.set('B1', 2);
  const simpleFormula = '=A1+B1*2';

  // 2) セル範囲を含む数式 1 万回
  const rangeSheet = new Sheet('Range');
  for (let row = 1; row <= 100; row++) {
    rangeSheet.set(`A${row}`, row);
  }
  const rangeFormula = '=SUM(A1:A100)';

  // 3) 100x100 の依存チェーンを持つワークブックの再計算
  const workbook = buildWorkbook(100);

  // 4) parseFormula / serializeFormula
  const parseTarget = '=SUM(A1:A100)+IF(B1>0,C1*2,D1/3)';
  const parsedNode = parseFormula(parseTarget);

  const results: BenchResult[] = [
    runBench('recalc simple formula', 100_000, () => {
      recalc(simpleFormula, simpleSheet);
    }),
    runBench('recalc range formula', 10_000, () => {
      recalc(rangeFormula, rangeSheet);
    }),
    runBench('recalcWorkbook 100x100', 20, () => {
      recalcWorkbook(workbook);
    }),
    runBench('parseFormula', 50_000, () => {
      parseFormula(parseTarget);
    }),
    runBench('serializeFormula', 50_000, () => {
      serializeFormula(parsedNode);
    }),
  ];

  console.log('xlcompat benchmark');
  printTable(results);

  const json = results.map((result) => ({
    name: result.name,
    iterations: result.iterations,
    totalMs: Number(result.totalMs.toFixed(3)),
    opsPerSec: Math.round(result.opsPerSec),
  }));
  console.log(JSON.stringify(json, null, 2));
}

main();
