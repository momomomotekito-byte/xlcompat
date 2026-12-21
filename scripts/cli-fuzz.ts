#!/usr/bin/env node
/**
 * CLI ファザー。
 *
 * `node bin/xlcompat.ts <ランダムな引数>` を spawnSync で実行し、
 * クラッシュ (終了コードが 0/1 以外・シグナル終了・スタックトレース出力) と
 * ハング (10 秒タイムアウト) を探す。乱数はシード付きで再現可能。
 *
 *   node scripts/cli-fuzz.ts [seed]
 *
 * 失敗ケースは引数列を JSON で出力する。
 * 有効な入力 (CSV / XLSX) を一時ディレクトリに作り、cwd もそこに置くので
 * 実行中の書き込みがリポジトリに残ることはない。
 */

import { spawnSync } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Workbook, writeXlsx } from '../src/index.ts';

/** このスクリプトの 1 つ上がプロジェクトルート。 */
const PROJECT_ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const CLI_PATH = join(PROJECT_ROOT, 'bin', 'xlcompat.ts');

/** 実行回数 (仕様は 200 以上)。 */
const RUNS = 250;
/** 乱数シード。同じシードなら同じ実行列になる。 */
const SEED = 20261220;
/** 1 実行あたりのタイムアウト (ミリ秒)。 */
const TIMEOUT_MS = 10_000;

/** bin/xlcompat.ts の switch にあるコマンド。 */
const KNOWN_COMMANDS: readonly string[] = [
  'recalc',
  'convert',
  'eval',
  'functions',
  'sheets',
  'cells',
  'deps',
  'read',
  'inspect',
  'pivot',
  'whatif',
  'encrypt',
  'decrypt',
  'sign',
  'verify',
  'diff',
  'styles',
];

/** 値を取らないフラグ。 */
const BOOLEAN_OPTIONS: readonly string[] = ['json', 'array', 'stream'];

/** 値を取るオプション。 */
const VALUE_OPTIONS: readonly string[] = [
  'out',
  'file',
  'json',
  'array',
  'dirty',
  'stream',
  'locale',
  'password',
  'key',
  'cert',
  'values',
  'formula',
  'input',
  'row',
  'value',
  'func',
  'sheet',
];

/** オプション値や位置引数として混ぜる文字列。存在しないパスだけを使う。 */
const VALUES: readonly string[] = [
  // 存在しないパス
  'missing.xlsx',
  'no-such-file.xlsm',
  'C:\\nope\\book.ods',
  'dir/',
  'missing.csv',
  'missing.xlsb',
  'missing.xls',
  // 空文字
  '',
  // 非常に長い文字列
  'x'.repeat(300),
  `long-${'あ'.repeat(120)}.xlsx`,
  // 日本語
  '日本語のファイル名.xlsx',
  'シート名',
  '関数',
  // 特殊文字
  '--',
  '--=',
  '-',
  '-h',
  '--',
  '!!!',
  '$HOME',
  '%PATH%',
  '`whoami`',
  '$(id)',
  'a\nb',
  'a\tb',
  '\\',
  '"',
  "'",
  '😀',
  'a b c',
  // 数値・真偽値
  '0',
  '-1',
  '1e999',
  'NaN',
  'true',
  // 意味のある値
  'en-US',
  'ja-JP',
  'sum',
  'count',
  'A1',
  'Sheet1!A1',
  "Sheet1!A1",
  '1,2,3',
  '=SUM(1,2)',
  '=1/0',
  '=A1',
];

/** コマンド位置に入れる候補 (既知 + 未知 + 空)。 */
const COMMAND_CHOICES: readonly string[] = [
  ...KNOWN_COMMANDS,
  ...KNOWN_COMMANDS,
  ...KNOWN_COMMANDS,
  '',
  'nope',
  'RECALC',
  'eval ',
  '--',
  '-x',
];

/** 32bit の決定的な乱数生成器 (mulberry32)。 */
function makeRng(seed: number): () => number {
  let state = seed >>> 0;
  return (): number => {
    state = (state + 0x6d2b79f5) >>> 0;
    let t = state;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** 配列から 1 要素選ぶ。 */
function pick<T>(rng: () => number, items: readonly T[]): T {
  return items[Math.floor(rng() * items.length)] as T;
}

/** 0 以上 maxExclusive 未満の整数。 */
function intBelow(rng: () => number, maxExclusive: number): number {
  return Math.floor(rng() * maxExclusive);
}

/** 引数 0..6 個をランダム生成する。 */
function generateArgv(rng: () => number, values: readonly string[]): string[] {
  const count = intBelow(rng, 7);
  const argv: string[] = [];
  if (count > 0) argv.push(pick(rng, COMMAND_CHOICES));
  while (argv.length < count) {
    const roll = rng();
    if (roll < 0.45) {
      argv.push(`--${pick(rng, VALUE_OPTIONS)}`);
      if (argv.length < count) argv.push(pick(rng, values));
    } else if (roll < 0.65) {
      argv.push(`--${pick(rng, BOOLEAN_OPTIONS)}`);
    } else if (roll < 0.75) {
      argv.push(pick(rng, ['--help', '-h']));
    } else {
      argv.push(pick(rng, values));
    }
  }
  return argv;
}

/** stderr にスタックトレースらしき出力が含まれるか。 */
function hasStackTrace(stderr: string): boolean {
  if (/(^|\n)[ \t]*at[ \t]+\S/.test(stderr)) return true;
  if (/node:internal/.test(stderr)) return true;
  if (/(^|\n)(TypeError|ReferenceError|RangeError|AssertionError|SyntaxError):/.test(stderr)) {
    return true;
  }
  // 未捕捉例外の Node 致命出力 (Error 以外を throw した場合など、at 行が出ない形)。
  if (/(^|\n)Node\.js v\d/.test(stderr)) return true;
  if (/(^|\n)[ \t]*\^+[ \t]*(\n|$)/.test(stderr)) return true;
  if (/(^|\n)Uncaught\b/.test(stderr)) return true;
  return false;
}

/** 実行結果のうち失敗とみなす種類。 */
type FailureKind = 'crash' | 'hang';

interface Failure {
  kind: FailureKind;
  reason: string;
  argv: string[];
  status: number | null;
  signal: string | null;
  stderr: string;
  stdout: string;
}

/** stderr/stdout を 1 行に丸める (JSON 出力を読みやすくする)。 */
function clip(text: string, max = 600): string {
  const oneLine = text.replace(/\r/g, '').trim();
  return oneLine.length <= max ? oneLine : `${oneLine.slice(0, max)}…`;
}

/** 1 回実行して、失敗なら Failure を返す。 */
function runOnce(argv: string[], cwd: string): Failure | undefined {
  const result = spawnSync(process.execPath, [CLI_PATH, ...argv], {
    cwd,
    encoding: 'utf8',
    timeout: TIMEOUT_MS,
    windowsHide: true,
    maxBuffer: 32 * 1024 * 1024,
  });

  const error = result.error as (Error & { code?: string }) | undefined;
  const status = result.status;
  const signal = result.signal;
  const stderr = result.stderr ?? '';
  const stdout = result.stdout ?? '';

  const base = {
    argv,
    status,
    signal,
    stderr: clip(stderr),
    stdout: clip(stdout),
  };

  // 1. ハング: タイムアウト、またはシグナルで殺されて終了コードがない。
  if (error !== undefined && error.code === 'ETIMEDOUT') {
    return { kind: 'hang', reason: `timeout after ${TIMEOUT_MS}ms`, ...base };
  }
  if (status === null && signal !== null) {
    return { kind: 'hang', reason: `killed by ${signal}`, ...base };
  }

  // 2. 起動自体の失敗 (spawn エラー)。
  if (error !== undefined) {
    return { kind: 'crash', reason: `spawn error: ${error.message}`, ...base };
  }

  // 3. 終了コードが 0 または 1 以外。
  if (status !== 0 && status !== 1) {
    return { kind: 'crash', reason: `unexpected exit code: ${String(status)}`, ...base };
  }

  // 4. stderr にスタックトレース。
  if (hasStackTrace(stderr)) {
    return { kind: 'crash', reason: 'stack trace on stderr', ...base };
  }

  return undefined;
}

/** 一時ディレクトリに「読める」入力ファイルを作り、その絶対パスを返す。 */
function makeFixtures(dir: string): string[] {
  const csvPath = join(dir, 'data.csv');
  writeFileSync(csvPath, 'name,qty,price\napple,3,1.5\nbanana,5,0.5\napple,2,2\n', 'utf8');

  const workbook = new Workbook();
  const sheet = workbook.addSheet('Sheet1');
  sheet.set('A1', 'x');
  sheet.set('A2', 1);
  sheet.set('A3', 2);
  sheet.setFormula('A4', '=SUM(A2:A3)');
  const xlsxPath = join(dir, 'book.xlsx');
  writeXlsx(workbook, xlsxPath);

  return [csvPath, xlsxPath];
}

function main(): void {
  const seedArg = process.argv[2];
  const seed = seedArg === undefined ? SEED : Number(seedArg);
  const rng = makeRng(Number.isFinite(seed) ? seed : SEED);
  const failures: Failure[] = [];
  let runs = 0;
  let fixtureRuns = 0;

  // 実行時の書き込みがリポジトリに残らないよう、cwd と成果物は一時ディレクトリに閉じ込める。
  const workDir = mkdtempSync(join(tmpdir(), 'xlcompat-cli-fuzz-'));
  try {
    const fixtures = makeFixtures(workDir);
    const values = [...VALUES, ...fixtures];
    for (let i = 0; i < RUNS; i++) {
      const argv = generateArgv(rng, values);
      if (argv.some((arg) => fixtures.includes(arg))) fixtureRuns++;
      const failure = runOnce(argv, workDir);
      runs++;
      if (failure !== undefined) {
        failures.push(failure);
        process.stdout.write(`FAIL ${JSON.stringify(failure)}\n`);
      }
    }
  } finally {
    rmSync(workDir, { recursive: true, force: true });
  }

  const crashes = failures.filter((failure) => failure.kind === 'crash').length;
  const hangs = failures.filter((failure) => failure.kind === 'hang').length;

  process.stdout.write(`seed: ${seed}\n`);
  process.stdout.write(`fixture runs: ${fixtureRuns}\n`);
  process.stdout.write(`runs: ${runs}, crashes: ${crashes}, hangs: ${hangs}\n`);
  if (failures.length > 0) process.exitCode = 1;
}

main();
