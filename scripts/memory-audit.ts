/**
 * メモリリーク監査。
 *
 *   node scripts/memory-audit.ts
 *   node --expose-gc scripts/memory-audit.ts   // GC を挟むのでより正確
 *
 * 次の 4 操作をそれぞれ 2000 回繰り返し、200 回ごとの heapUsed を記録する。
 *
 *   1) recalc('=SUM(A1:A10)*2', sheet)     同じ Sheet を使い回す
 *   2) parseFormula -> serializeFormula
 *   3) Workbook を毎回作り、WorkbookEvaluator で再計算
 *   4) writeXlsxBuffer -> readXlsxBuffer  (小さなブック)
 *
 * 各操作について最初の 5 サンプル平均と最後の 5 サンプル平均を比べ、
 * 50% 以上増えていれば「リークの疑い」として警告する。ただしキャッシュによる
 * 正当な増加と区別するため、増加が収束しているか単調増加かを併記する。
 *
 * --expose-gc が無い場合、heapUsed は GC のタイミングに左右される。
 * その場合は傾向 (収束/単調増加) を主な判断材料にする。
 */

import {
  FUNCTIONS,
  Sheet,
  Workbook,
  WorkbookEvaluator,
  parseFormula,
  readXlsxBuffer,
  recalc,
  serializeFormula,
  writeXlsxBuffer,
} from '../src/index.ts';

// ---------------------------------------------------------------------------
// 設定
// ---------------------------------------------------------------------------

const MB = 1024 * 1024;
const TOTAL_RUNS = 2000;
const SAMPLE_EVERY = 200;
const WARMUP_RUNS = 20;

/** 50% 以上の増加を警告するしきい値 (最後 5 平均 / 最初 5 平均)。 */
const WARN_RATIO = 1.5;

// ---------------------------------------------------------------------------
// 計測ユーティリティ
// ---------------------------------------------------------------------------

const gc = (globalThis as { gc?: () => void }).gc;
const hasGc = gc !== undefined;

/** --expose-gc があれば GC を実行する。 */
function collect(): void {
  if (gc !== undefined) gc();
}

function heapMb(): number {
  return process.memoryUsage().heapUsed / MB;
}

/** GC を挟んでから heapUsed を読む (GC が無ければそのまま)。 */
function sampleHeapMb(): number {
  collect();
  return heapMb();
}

type Trend = 'converging' | 'monotonic' | 'flat' | 'noisy';

interface Sample {
  run: number;
  heapMb: number;
}

interface AuditResult {
  name: string;
  detail: string;
  samples: Sample[];
  firstAvg: number;
  lastAvg: number;
  growthMb: number;
  growthRatio: number;
  trend: Trend;
  warned: boolean;
  verdict: 'OK' | 'LEAK?';
}

function average(values: number[]): number {
  if (values.length === 0) return 0;
  let sum = 0;
  for (const value of values) sum += value;
  return sum / values.length;
}

/**
 * 増加の形を判定する。
 * - converging: 後半の増分が前半より十分小さい (キャッシュの可能性)
 * - monotonic : 増分が正のまま減衰しない
 * - flat      : 実質的に増減なし
 * - noisy     : 増減がばらつく (GC タイミングの影響など)
 */
function classifyTrend(values: number[]): Trend {
  const deltas: number[] = [];
  for (let i = 1; i < values.length; i++) deltas.push(values[i]! - values[i - 1]!);
  if (deltas.length < 2) return 'flat';

  const mid = Math.floor(deltas.length / 2);
  const firstHalf = average(deltas.slice(0, mid));
  const secondHalf = average(deltas.slice(mid));
  const lastThree = average(deltas.slice(-3));
  const totalGrowth = values[values.length - 1]! - values[0]!;

  if (Math.abs(totalGrowth) < 0.5) return 'flat';

  // 後半の増分が前半の半分以下で、直近 3 区間も小さい -> 収束
  if (secondHalf <= Math.max(0.05, firstHalf * 0.5) && lastThree <= Math.max(0.25, secondHalf)) {
    return 'converging';
  }

  const positive = deltas.filter((delta) => delta > 0.05).length;
  if (positive >= Math.ceil(deltas.length * 0.7) && lastThree > 0.05) return 'monotonic';
  return 'noisy';
}

/**
 * 1 操作を 2000 回実行し、200 回ごとの heapUsed を記録する。
 * makeOp はウォームアップ後に使い捨てられる「1 回分の処理」を返す。
 */
function audit(name: string, detail: string, makeOp: () => () => void): AuditResult {
  collect();
  const op = makeOp();

  // ウォームアップ (JIT・遅延初期化を最初のサンプルから除外する)
  for (let i = 0; i < WARMUP_RUNS; i++) op();

  const samples: Sample[] = [{ run: 0, heapMb: sampleHeapMb() }];
  for (let run = 1; run <= TOTAL_RUNS; run++) {
    op();
    if (run % SAMPLE_EVERY === 0) samples.push({ run, heapMb: sampleHeapMb() });
  }

  const values = samples.map((sample) => sample.heapMb);
  // ベースライン (run 0) は除き、最初の 5 ステージと最後の 5 ステージを比べる
  const firstAvg = average(values.slice(1, 6));
  const lastAvg = average(values.slice(-5));
  const growthMb = lastAvg - firstAvg;
  const growthRatio = firstAvg > 0 ? lastAvg / firstAvg : lastAvg > 0 ? Infinity : 1;
  const trend = classifyTrend(values);
  const warned = growthRatio >= WARN_RATIO;
  // 50% 以上でも収束していればキャッシュ由来とみなして OK とする
  const verdict: 'OK' | 'LEAK?' = warned && trend !== 'converging' ? 'LEAK?' : 'OK';

  return { name, detail, samples, firstAvg, lastAvg, growthMb, growthRatio, trend, warned, verdict };
}

// ---------------------------------------------------------------------------
// 各操作
// ---------------------------------------------------------------------------

/** 1) 同じ Sheet を使い回して recalc する。 */
function makeRecalcOp(): () => void {
  const sheet = new Sheet('Reuse');
  for (let row = 1; row <= 10; row++) sheet.set(`A${row}`, row * 1.5);
  return () => {
    recalc('=SUM(A1:A10)*2', sheet);
  };
}

/** 2) 数式を解析して文字列に戻す。 */
function makeParseSerializeOp(): () => void {
  const formula = '=SUM(A1:A10)*2+IF(B1>0,C1,D1)';
  return () => {
    const node = parseFormula(formula);
    serializeFormula(node);
  };
}

/** 3) 毎回新しい Workbook を作り、評価器で再計算する。 */
function makeWorkbookEvalOp(): () => void {
  return () => {
    const workbook = new Workbook();
    const sheet = workbook.addSheet('Calc');
    for (let row = 1; row <= 20; row++) {
      sheet.set(`A${row}`, row);
      sheet.setFormula(`B${row}`, `=A${row}*2+1`);
      sheet.setFormula(`C${row}`, `=SUM(A1:A${row})`);
    }
    const evaluator = new WorkbookEvaluator(workbook, FUNCTIONS);
    evaluator.recalcAll();
  };
}

/** 4) 小さなブックを書き出して読み直す。 */
function makeXlsxRoundtripOp(): () => void {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Small');
  for (let row = 1; row <= 10; row++) {
    sheet.set(`A${row}`, row);
    sheet.setFormula(`B${row}`, `=A${row}*2`);
  }
  return () => {
    const buffer = writeXlsxBuffer(workbook);
    const loaded = readXlsxBuffer(buffer);
    // 読み込み結果を参照して最適化で消されないようにする
    if (loaded.sheet.cellEntries().length === 0) throw new Error('empty xlsx');
  };
}

// ---------------------------------------------------------------------------
// 出力
// ---------------------------------------------------------------------------

/** 全角文字を 2 桁として数える。 */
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

function signed(value: number, digits = 3): string {
  return `${value >= 0 ? '+' : ''}${value.toFixed(digits)}`;
}

const TREND_LABEL: Record<Trend, string> = {
  converging: '収束 (後半の増分が縮小 = キャッシュの可能性)',
  monotonic: '単調増加 (増分が減衰しない = リークの可能性)',
  flat: 'ほぼ横ばい',
  noisy: 'ばらつき (GC タイミングの影響)',
};

function printDetail(result: AuditResult): void {
  console.log('');
  console.log(`=== ${result.name} ===`);
  console.log(`  ${result.detail}`);
  console.log('');
  console.log(`  ${pad('run', 6, 'right')}  ${pad('heapUsed MB', 12, 'right')}  ${pad('Δ MB', 10, 'right')}`);
  console.log(`  ${'-'.repeat(6)}  ${'-'.repeat(12)}  ${'-'.repeat(10)}`);
  for (let i = 0; i < result.samples.length; i++) {
    const sample = result.samples[i]!;
    const prev = i === 0 ? undefined : result.samples[i - 1]!.heapMb;
    const delta = prev === undefined ? '-' : signed(sample.heapMb - prev);
    console.log(
      `  ${pad(String(sample.run), 6, 'right')}  ${pad(sample.heapMb.toFixed(3), 12, 'right')}  ${pad(delta, 10, 'right')}`,
    );
  }
  console.log('');
  console.log(
    `  最初 5 平均 ${result.firstAvg.toFixed(3)} MB / 最後 5 平均 ${result.lastAvg.toFixed(3)} MB / 差 ${signed(result.growthMb)} MB (${signed((result.growthRatio - 1) * 100, 1)}%)`,
  );
  console.log(`  傾向: ${TREND_LABEL[result.trend]}`);
  if (result.warned) {
    console.log(
      `  警告: メモリが 50% 以上増加しています (${
        result.trend === 'converging' ? 'ただし増加は収束しており、キャッシュによる正当な増加と判断できます' : '増加が収束していないためリークの疑いがあります'
      })。`,
    );
  }
  console.log(`  判定: ${result.verdict}`);
}

function printSummary(results: AuditResult[], elapsedMs: number): void {
  const headers = ['操作', '最初 5 MB', '最後 5 MB', '差 MB', '増加率', '傾向', '判定'];
  const widths = [34, 11, 11, 10, 9, 10, 7];
  const aligns: ('left' | 'right')[] = ['left', 'right', 'right', 'right', 'right', 'right', 'right'];
  const line = (cells: string[]): string =>
    cells.map((cell, i) => pad(cell, widths[i]!, aligns[i]!)).join('  ');

  console.log('');
  console.log('=== 総括 ===');
  console.log(line(headers));
  console.log(widths.map((width) => '-'.repeat(width)).join('  '));
  for (const result of results) {
    console.log(
      line([
        result.name,
        result.firstAvg.toFixed(2),
        result.lastAvg.toFixed(2),
        signed(result.growthMb, 2),
        `${signed((result.growthRatio - 1) * 100, 1)}%`,
        result.trend,
        result.verdict,
      ]),
    );
  }

  const leaked = results.filter((result) => result.verdict === 'LEAK?');
  console.log('');
  console.log(`最終判定: ${leaked.length === 0 ? 'OK' : 'LEAK?'}`);
  if (leaked.length > 0) {
    console.log(`  リークの疑い: ${leaked.map((result) => result.name).join(', ')}`);
  }
  console.log(`  gc 露出: ${hasGc ? 'あり (--expose-gc)' : 'なし (heapUsed は GC タイミングの影響を受けます)'}`);
  console.log(`  経過時間: ${(elapsedMs / 1000).toFixed(2)} 秒`);
}

// ---------------------------------------------------------------------------
// メイン
// ---------------------------------------------------------------------------

function main(): void {
  const start = performance.now();
  console.log('xlcompat メモリリーク監査');
  console.log(
    `node ${process.version} / 各操作 ${TOTAL_RUNS} 回 / ${SAMPLE_EVERY} 回ごとに heapUsed を記録 / gc: ${
      hasGc ? 'あり' : 'なし'
    }`,
  );

  const results: AuditResult[] = [
    audit('recalc (同じ Sheet を使い回し)', "recalc('=SUM(A1:A10)*2', sheet)", makeRecalcOp),
    audit('parseFormula / serializeFormula', "parseFormula -> serializeFormula", makeParseSerializeOp),
    audit('Workbook + WorkbookEvaluator', '毎回新しい Workbook を作って再計算', makeWorkbookEvalOp),
    audit('xlsx write / read', 'writeXlsxBuffer -> readXlsxBuffer (小さいブック)', makeXlsxRoundtripOp),
  ];

  for (const result of results) printDetail(result);
  const elapsedMs = performance.now() - start;
  printSummary(results, elapsedMs);
}

main();
