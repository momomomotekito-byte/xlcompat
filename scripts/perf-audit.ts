/**
 * xlcompat の詳細パフォーマンス監査。
 *
 *   node scripts/perf-audit.ts
 *
 * bench/bench.ts より細かい粒度でボトルネックを探る。各計測は warm-up の後に
 * 3 回測り、中央値を採用する。結果は表と JSON で標準出力に出す。
 */

import {
  FUNCTIONS,
  Sheet,
  Workbook,
  parseFormula,
  readXlsxBuffer,
  recalc,
  recalcWorkbook,
  writeXlsxBuffer,
} from '../src/index.ts';
import { normalizeRef } from '../src/sheet.ts';

// ---------------------------------------------------------------------------
// 計測ユーティリティ
// ---------------------------------------------------------------------------

interface Sample {
  name: string;
  /** 1 回の計測対象に含まれる内部操作数 (ops/sec の分子)。 */
  opsPerRun: number;
  /** 3 回の計測値 (ms)。 */
  samples: number[];
  medianMs: number;
}

const WARMUP_RUNS = 2;
const MEASURE_RUNS = 3;

function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  if (sorted.length % 2 === 1) return sorted[mid]!;
  return (sorted[mid - 1]! + sorted[mid]!) / 2;
}

/** 同じ入力を再利用できる計測。 */
function measure(name: string, opsPerRun: number, fn: () => void): Sample {
  for (let i = 0; i < WARMUP_RUNS; i++) fn();
  const samples: number[] = [];
  for (let i = 0; i < MEASURE_RUNS; i++) {
    const start = performance.now();
    fn();
    samples.push(performance.now() - start);
  }
  return { name, opsPerRun, samples, medianMs: median(samples) };
}

/**
 * 1 回ごとに新しい資源を作る必要がある計測 (スピルなど)。
 * setup は計測時間に含めず、run だけを測る。
 */
function measureWithSetup<T>(
  name: string,
  opsPerRun: number,
  setup: () => T,
  run: (value: T) => void,
): Sample {
  for (let i = 0; i < WARMUP_RUNS; i++) run(setup());
  const samples: number[] = [];
  for (let i = 0; i < MEASURE_RUNS; i++) {
    const value = setup();
    const start = performance.now();
    run(value);
    samples.push(performance.now() - start);
  }
  return { name, opsPerRun, samples, medianMs: median(samples) };
}

// ---------------------------------------------------------------------------
// 入力生成
// ---------------------------------------------------------------------------

/** 0 始まりの列番号 → 列名 (A, B, ..., Z, AA)。 */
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

/**
 * 1000 行 x 20 列のワークブック。
 * A..E は定数、F..T は「左のセル * 2 + 5 列前のセル」の数式 (15,000 式)。
 */
function buildLargeWorkbook(): Workbook {
  const rows = 1000;
  const cols = 20;
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Large');

  for (let row = 0; row < rows; row++) {
    for (let col = 0; col < cols; col++) {
      const ref = `${columnName(col)}${row + 1}`;
      if (col < 5) {
        sheet.set(ref, row + col + 1);
      } else {
        const left = `${columnName(col - 1)}${row + 1}`;
        const earlier = `${columnName(col - 5)}${row + 1}`;
        sheet.setFormula(ref, `=${left}*2+${earlier}`);
      }
    }
  }
  return workbook;
}

/** 1000 セル (100 行 x 10 列) のワークブック。数値・文字列・数式を混在させる。 */
function buildRoundtripWorkbook(): Workbook {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Roundtrip');
  for (let row = 1; row <= 100; row++) {
    for (let col = 0; col < 10; col++) {
      const ref = `${columnName(col)}${row}`;
      if (col === 0) {
        sheet.set(ref, row);
      } else if (col === 1) {
        sheet.set(ref, `text-${row}-${col}`);
      } else if (col < 5) {
        sheet.set(ref, row * col + 0.5);
      } else {
        sheet.setFormula(ref, `=A${row}+${columnName(col - 5)}${row}`);
      }
    }
  }
  return workbook;
}

function buildNumbersSheet(rows: number): Sheet {
  const sheet = new Sheet('Numbers');
  for (let row = 1; row <= rows; row++) sheet.set(`A${row}`, row);
  return sheet;
}

function buildTwoColumnsSheet(rows: number): Sheet {
  const sheet = new Sheet('TwoCols');
  for (let row = 1; row <= rows; row++) {
    sheet.set(`A${row}`, row);
    sheet.set(`B${row}`, row * 0.5);
  }
  return sheet;
}

function buildSpillWorkbook(): Workbook {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Spill');
  for (let row = 1; row <= 1000; row++) {
    sheet.set(`A${row}`, row);
    sheet.set(`B${row}`, row * 0.5);
  }
  // 配列を返す式。C1 から 1000 行にスピルする。
  sheet.setFormula('C1', '=A1:A1000*B1:B1000');
  return workbook;
}

const LONG_FORMULA = '=' + Array.from({ length: 101 }, (_, i) => `A${i + 1}`).join('+');

// ---------------------------------------------------------------------------
// 計測
// ---------------------------------------------------------------------------

function runAudit(): Sample[] {
  const results: Sample[] = [];

  // 1) 大きなワークブックの再計算
  const largeWorkbook = buildLargeWorkbook();
  results.push(
    measure('recalcWorkbook 1000x20', 1, () => {
      recalcWorkbook(largeWorkbook);
    }),
  );

  // 2) xlsx の書き出し → 読み込み (1000 セル)
  const roundtripWorkbook = buildRoundtripWorkbook();
  results.push(
    measure('xlsx write+read 1000 cells', 1, () => {
      const buffer = writeXlsxBuffer(roundtripWorkbook);
      void readXlsxBuffer(buffer);
    }),
  );

  // 3) parseFormula: 短い式 vs 100 演算子の長い式
  results.push(
    measure('parseFormula short', 1, () => {
      parseFormula('=A1+B1*2');
    }),
  );
  results.push(
    measure('parseFormula long (100 ops)', 1, () => {
      parseFormula(LONG_FORMULA);
    }),
  );

  // 4) 関数ディスパッチ (Map.get) のコスト
  const dispatchRuns = 1_000_000;
  let dispatchHits = 0;
  results.push(
    measure('Map.get dispatch', dispatchRuns, () => {
      for (let i = 0; i < dispatchRuns; i++) {
        if (FUNCTIONS.get('SUM') !== undefined) dispatchHits++;
      }
    }),
  );

  // 5) 文字列連結 vs 配列 join (1000 ピース)
  const pieces = Array.from({ length: 1000 }, (_, i) => `part-${i};`);
  results.push(
    measure('string concat 1000', pieces.length, () => {
      let text = '';
      for (const piece of pieces) text += piece;
    }),
  );
  results.push(
    measure('array join 1000', pieces.length, () => {
      const text = pieces.join('');
    }),
  );

  // 6) セル参照 1 回あたりのコスト (ボトルネックの内訳)
  results.push(
    measure('normalizeRef x1000', 1000, () => {
      for (let i = 0; i < 1000; i++) normalizeRef('$a$1');
    }),
  );
  const lookupSheet = buildNumbersSheet(1000);
  results.push(
    measure('Sheet.get x1000', 1000, () => {
      for (let i = 1; i <= 1000; i++) lookupSheet.get(`A${i}`);
    }),
  );

  // 7) 1000 セルの SUM
  const numbersSheet = buildNumbersSheet(1000);
  results.push(
    measure('SUM(A1:A1000)', 1, () => {
      recalc('=SUM(A1:A1000)', numbersSheet);
    }),
  );

  // 8) スピルを含む再計算 (毎回新しいワークブックが必要)
  results.push(
    measureWithSetup(
      'spill recalc 1000 rows',
      1,
      buildSpillWorkbook,
      (workbook) => {
        recalcWorkbook(workbook);
      },
    ),
  );

  // 9) 配列演算 A1:A1000 * B1:B1000
  const twoColumnsSheet = buildTwoColumnsSheet(1000);
  results.push(
    measure('array A1:A1000*B1:B1000', 1, () => {
      recalc('=A1:A1000*B1:B1000', twoColumnsSheet);
    }),
  );

  // 集計値が最適化で消されないように参照する
  if (dispatchHits < 0) console.log(dispatchHits);

  return results;
}

// ---------------------------------------------------------------------------
// 出力
// ---------------------------------------------------------------------------

function padEnd(text: string, width: number): string {
  return text.length >= width ? text : text + ' '.repeat(width - text.length);
}

function padStart(text: string, width: number): string {
  return text.length >= width ? text : ' '.repeat(width - text.length) + text;
}

function printTable(results: Sample[]): void {
  const headers = ['name', 'median ms', 'us/op', 'ops/sec', 'samples ms'];
  const widths = [30, 12, 12, 14, 30];
  const line = (cells: string[]): string =>
    cells
      .map((cell, i) => (i === 0 ? padEnd(cell, widths[i]!) : padStart(cell, widths[i]!)))
      .join('  ');

  console.log('');
  console.log(line(headers));
  console.log(widths.map((w) => '-'.repeat(w)).join('  '));
  for (const result of results) {
    const usPerOp = (result.medianMs * 1000) / result.opsPerRun;
    const opsPerSec = result.medianMs > 0 ? (result.opsPerRun * 1000) / result.medianMs : 0;
    console.log(
      line([
        result.name,
        result.medianMs.toFixed(3),
        usPerOp.toFixed(3),
        Math.round(opsPerSec).toString(),
        result.samples.map((s) => s.toFixed(3)).join(', '),
      ]),
    );
  }
  console.log('');
}

function main(): void {
  console.log('xlcompat performance audit');
  const results = runAudit();
  printTable(results);

  const json = results.map((result) => ({
    name: result.name,
    medianMs: Number(result.medianMs.toFixed(4)),
    usPerOp: Number(((result.medianMs * 1000) / result.opsPerRun).toFixed(4)),
    samples: result.samples.map((s) => Number(s.toFixed(4))),
  }));
  console.log(JSON.stringify(json, null, 2));
}

main();

// ---------------------------------------------------------------------------
// ボトルネックの推定 (この監査から言えること)
// ---------------------------------------------------------------------------
//
// - セル参照のたびに normalizeRef() が正規表現 replace + toUpperCase を回す。
//   Sheet.get/set は範囲の全セルで呼ばれるので、範囲が広いほど効いてくる。
// - Sheet は文字列キーの Map なので、1000x20 の再計算では参照解決の分だけ
//   GC と文字列生成のコストが積み上がる。行・列の数値キーや参照パースの
//   キャッシュがあると効く可能性が高い。
// - 範囲演算は broadcast() が 2 次元配列を毎回新規に確保する。要素数に比例した
//   メモリ割り当てが配列演算の主コスト。
// - スピルの可否判定はスピル範囲の全セルについて sheet.get / getFormula を
//   呼ぶため、スピル行数 x 列数のオーダーになる。
// - parseFormula は式の長さ (演算子数) にほぼ線形。ワークブック再計算では
//   AST キャッシュがあるので初回のみのコスト。
// - xlsx の往復は ZIP 圧縮・解凍と XML 生成・解析が支配的で、セル数に比例。
