#!/usr/bin/env node
/**
 * xlcompat CLI のコマンド×オプション全組み合わせマトリクス検証。
 *
 * 方針:
 *  - `node bin/xlcompat.ts ...` を shell なしの spawnSync('node', [...]) で実行する
 *  - 各実行について次を検証する:
 *      1. 終了コードが 0 または 1 (それ以外はクラッシュ)
 *      2. --json を付けた成功実行の出力が JSON.parse できる
 *      3. --json の場合の出力が空でない
 *      4. 10 秒でタイムアウトしない
 *      5. stderr にスタックトレースを出さない
 *  - 有効な入力 (xlsx / csv / 暗号化 xlsx / 署名済み xlsx / pem / chart XML /
 *    pivotTable XML / build 仕様 JSON) を一時ディレクトリに用意する
 *  - 全コマンドで 10〜30 通り、合計 280 通り以上を実行する
 *
 * 実行: node scripts/cli-matrix.ts
 */

import { spawnSync } from 'node:child_process';
import { generateKeyPairSync } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Workbook, encryptXlsx, signXlsx, writeXlsx } from '../src/index.ts';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const BIN = 'bin/xlcompat.ts';
const NODE = 'node';
const TMP = mkdtempSync(join(tmpdir(), 'xlcompat-cli-matrix-'));
const TIMEOUT_MS = 10_000;

/** 一時ディレクトリ内のパス。 */
function tmp(name: string): string {
  return join(TMP, name);
}

/** --json に対応しているコマンド (bin/xlcompat.ts の JSON_COMMANDS と一致)。 */
const JSON_COMMANDS = new Set([
  'eval',
  'cells',
  'sheets',
  'deps',
  'pivot',
  'styles',
  'inspect',
  'read',
  'chart',
]);

interface RunResult {
  status: number | null;
  signal: string | null;
  stdout: string;
  stderr: string;
  timedOut: boolean;
  spawnError: string | undefined;
}

/** shell を介さずに `node bin/xlcompat.ts ...` を実行する。 */
function run(args: string[]): RunResult {
  const result = spawnSync(NODE, [BIN, ...args], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: TIMEOUT_MS,
    windowsHide: true,
    maxBuffer: 32 * 1024 * 1024,
  });
  const error = result.error as (Error & { code?: string }) | undefined;
  const timedOut = error !== undefined && error.code === 'ETIMEDOUT';
  return {
    status: result.status,
    signal: result.signal,
    stdout: result.stdout ?? '',
    stderr: result.stderr ?? '',
    timedOut,
    spawnError: error === undefined || timedOut ? undefined : error.message,
  };
}

/** stderr にスタックトレースらしき出力が含まれるか。 */
function hasStackTrace(stderr: string): boolean {
  if (/(^|\n)[ \t]*at[ \t]+\S/.test(stderr)) return true;
  if (/node:internal/.test(stderr)) return true;
  if (/(^|\n)(TypeError|ReferenceError|RangeError|AssertionError|SyntaxError):/.test(stderr)) {
    return true;
  }
  if (/(^|\n)Node\.js v\d/.test(stderr)) return true;
  if (/(^|\n)[ \t]*\^+[ \t]*(\n|$)/.test(stderr)) return true;
  if (/(^|\n)Uncaught\b/.test(stderr)) return true;
  return false;
}

/** 長い出力を 1 行に丸める。 */
function clip(text: string, max = 300): string {
  const oneLine = text.replace(/\r/g, '').trim().replace(/\s+/g, ' ');
  return oneLine.length <= max ? oneLine : `${oneLine.slice(0, max)}…`;
}

/** 表示用にラベルを作る (一時パスは '.' に短縮)。 */
function label(args: string[]): string {
  if (args.length === 0) return '(no args)';
  return args
    .map((arg) => (arg.startsWith(TMP) ? `.${arg.slice(TMP.length)}` : arg))
    .join(' ');
}

/** 1 実行を検証し、失敗理由 (成功なら undefined) を返す。 */
function check(command: string, args: string[], result: RunResult): string | undefined {
  if (result.timedOut) return `timeout after ${TIMEOUT_MS}ms`;
  if (result.spawnError !== undefined) return `spawn error: ${result.spawnError}`;
  if (result.status === null) return `no exit code (signal ${result.signal ?? 'none'})`;
  if (result.status !== 0 && result.status !== 1) {
    return `unexpected exit code ${result.status}: stderr=${JSON.stringify(clip(result.stderr))}`;
  }
  if (hasStackTrace(result.stderr)) {
    return `stack trace on stderr: ${JSON.stringify(clip(result.stderr))}`;
  }

  // build は正常終了時に出力ファイルができていることを検証する。
  // (--locale が前置されてもよいよう、コマンド位置から 2 つ後ろを出力先とする)
  if (command === 'build' && result.status === 0) {
    const buildIndex = args.indexOf('build');
    const output = buildIndex >= 0 ? args[buildIndex + 2] : undefined;
    if (output === undefined) return 'build succeeded without an output path';
    try {
      const written = readFileSync(output);
      if (written.length === 0) return `build output is empty: ${output}`;
    } catch {
      return `build output was not created: ${output}`;
    }
  }

  const hasJson = args.includes('--json');
  if (result.status === 0 && hasJson && JSON_COMMANDS.has(command)) {
    // pivot --json --out は JSON をファイルに書くので、その場合はファイルを検証する。
    const outIndex = args.indexOf('--out');
    const outPath = outIndex >= 0 ? args[outIndex + 1] : undefined;
    let text = result.stdout;
    if (outPath !== undefined) {
      try {
        text = readFileSync(outPath, 'utf8');
      } catch {
        return `--out file not readable: ${outPath}`;
      }
    }
    if (text.trim() === '') return 'empty output with --json';
    try {
      JSON.parse(text);
    } catch (error) {
      return `invalid JSON with --json: ${(error as Error).message}: ${JSON.stringify(clip(text))}`;
    }
  }
  return undefined;
}

/** 監査用の 2 シート・数式・スタイル入り xlsx を作る。 */
function makeWorkbook(path: string, variant: number): void {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Sheet1');
  sheet.set('A1', 10 + variant);
  sheet.set('A2', 20);
  sheet.setFormula('A3', '=SUM(A1:A2)');
  sheet.setFormula('B1', '=A1*2');
  sheet.set('C1', 'hello');
  sheet.setFormula('C2', '=IF(A3>25,"big","small")');
  sheet.setFormat('A1', '0.00');
  sheet.setFont('A1', { bold: true, italic: true, color: 'FF0000' });
  sheet.setFill('A1', { color: 'FFFF00' });

  const data = workbook.addSheet('Data');
  data.set('A1', 5);
  data.setFormula('A2', '=Sheet1!A3+1');
  writeXlsx(workbook, path);
}

/**
 * 全コマンドの組み合わせ。各コマンド 10〜30 通り。
 * 終了コード 1 が期待される異常系も含める (クラッシュかどうかだけを判定する)。
 */
function buildMatrix(paths: {
  book: string;
  bookB: string;
  csv: string;
  note: string;
  missing: string;
  encrypted: string;
  signed: string;
  priv: string;
  pub: string;
  cert: string;
  chartXml: string;
  chartBadXml: string;
  chartJson: string;
  chartMinJson: string;
  chartBadJson: string;
  pivotXml: string;
  pivotBadXml: string;
  pivotEmptyXml: string;
  buildSpec: string;
  buildEmptySpec: string;
  buildBadSpec: string;
  missingSpec: string;
}): Record<string, string[][]> {
  const {
    book,
    bookB,
    csv,
    note,
    missing,
    encrypted,
    signed,
    priv,
    pub,
    cert,
    chartXml,
    chartBadXml,
    chartJson,
    chartMinJson,
    chartBadJson,
    pivotXml,
    pivotBadXml,
    pivotEmptyXml,
    buildSpec,
    buildEmptySpec,
    buildBadSpec,
    missingSpec,
  } = paths;
  return {
    recalc: [
      ['recalc', book],
      ['recalc', book, '--out', tmp('recalc-out.csv')],
      ['recalc', book, '--out', tmp('recalc-out.xlsx')],
      ['recalc', book, '--out', tmp('recalc-out.json')],
      ['recalc', book, '--out', tmp('recalc-out.ods')],
      ['recalc', book, '--out', tmp('recalc-out.unknown')],
      ['recalc', book, '--locale', 'ja-JP'],
      ['--locale', 'en-US', 'recalc', book],
      ['recalc', csv],
      ['recalc', book, '--json'],
      ['recalc'],
      ['recalc', missing],
      ['recalc', book, '--locale', 'fr-FR'],
      ['recalc', book, '--bogus'],
    ],
    convert: [
      ['convert', csv, tmp('conv-1.xlsx')],
      ['convert', book, tmp('conv-2.csv')],
      ['convert', book, tmp('conv-3.json')],
      ['convert', book, tmp('conv-4.html')],
      ['convert', book, tmp('conv-5.htm')],
      ['convert', book, tmp('conv-6.mhtml')],
      ['convert', book, tmp('conv-7.md')],
      ['convert', book, tmp('conv-8.tsv')],
      ['convert', book, tmp('conv-9.xml')],
      ['convert', book, tmp('conv-10.ods')],
      ['convert', book, tmp('conv-11.xls')],
      ['convert', book, tmp('conv-12.xlsb')],
      ['convert', book, tmp('conv-13.pdf')],
      ['convert', book, tmp('conv-14.xps')],
      ['convert'],
      ['convert', csv],
      ['convert', missing, tmp('conv-15.xlsx')],
      ['convert', csv, tmp('conv-16.unknown')],
    ],
    eval: [
      ['eval', '=SUM(1,2,3)'],
      ['eval', '1+1', '--json'],
      ['eval', '=SUM(1,2,3)', '--json'],
      ['eval', '=SUM(A1:A2)', '--file', book],
      ['eval', '=A1*2', '--file', book, '--json'],
      ['eval', '=DOLLAR(1234.5)', '--locale', 'ja-JP'],
      ['--locale', 'en-US', 'eval', '=DOLLAR(1234.5)'],
      ['eval', '=SUM(A1:A2)', '--array'],
      ['eval', '=SUM(A1:A2)', '--array', '--json'],
      ['eval', '=1/0', '--json'],
      ['eval', '=1/0'],
      ['eval', '=A1', '--file', csv],
      ['eval', '=IF(TRUE,"a","b")', '--json'],
      ['eval'],
      ['eval', '=1+1', '--locale', 'xx-YY'],
      ['eval', '=1', '--file', missing],
      ['eval', '=1+1', '--bogus'],
    ],
    functions: [
      ['functions'],
      ['functions', '--json'],
      ['functions', 'extra'],
      ['functions', 'a', 'b'],
      ['functions', '--locale', 'ja-JP'],
      ['--locale', 'en-US', 'functions'],
      ['functions', '--bogus'],
      ['functions', '--stream'],
      ['functions', '--help'],
      ['functions', '--json', '--locale', 'ja-JP'],
    ],
    sheets: [
      ['sheets', book],
      ['sheets', book, '--json'],
      ['sheets', csv],
      ['sheets', csv, '--json'],
      ['sheets', book, '--locale', 'ja-JP'],
      ['sheets', book, 'extra'],
      ['sheets'],
      ['sheets', missing],
      ['sheets', note],
      ['sheets', book, '--bogus'],
      ['sheets', book, '--json', '--locale', 'en-US'],
    ],
    cells: [
      ['cells', book],
      ['cells', book, '--json'],
      ['cells', book, '--sheet', 'Sheet1'],
      ['cells', book, '--sheet', 'Data', '--json'],
      ['cells', book, '--sheet', 'NoSuchSheet'],
      ['cells', csv],
      ['cells', csv, '--json'],
      ['cells'],
      ['cells', missing],
      ['cells', book, '--json', '--locale', 'ja-JP'],
      ['cells', book, '--sheet', 'Sheet1', '--json', '--locale', 'en-US'],
      ['cells', book, '--bogus'],
    ],
    deps: [
      ['deps', book],
      ['deps', book, '--json'],
      ['deps', book, '--dirty', 'A1'],
      ['deps', book, '--dirty', 'Sheet1!A1', '--json'],
      ['deps', book, '--dirty', 'B1'],
      ['deps', book, '--dirty', 'Data!A2', '--json'],
      ['deps', book, '--dirty', 'NoSuch!A1'],
      ['deps', book, '--dirty', 'NOTAREF'],
      ['deps', csv, '--json'],
      ['deps'],
      ['deps', missing],
      ['deps', book, '--bogus'],
    ],
    read: [
      ['read', book],
      ['read', book, '--json'],
      ['read', book, '--stream'],
      ['read', book, '--stream', '--json'],
      ['read', csv],
      ['read', csv, '--json'],
      ['read', book, '--stream', '--locale', 'ja-JP'],
      ['read', note],
      ['read', missing],
      ['read'],
      ['read', book, '--bogus'],
    ],
    inspect: [
      ['inspect', book, 'Sheet1', 'A1'],
      ['inspect', book, 'Sheet1', 'A1', '--json'],
      ['inspect', book, 'Sheet1', 'A3'],
      ['inspect', book, 'Data', 'A2', '--json'],
      ['inspect', book, 'Sheet1', 'A1', '--locale', 'ja-JP'],
      ['inspect', book, 'NoSuchSheet', 'A1'],
      ['inspect', book, 'Sheet1', 'NOTAREF'],
      ['inspect', book, 'Sheet1'],
      ['inspect'],
      ['inspect', csv, 'Sheet1', 'A1'],
      ['inspect', missing, 'Sheet1', 'A1'],
    ],
    pivot: [
      ['pivot', csv, '--row', 'region', '--value', 'amount'],
      ['pivot', csv, '--row', 'region', '--value', 'amount', '--json'],
      ['pivot', csv, '--row', 'region', '--value', 'amount', '--func', 'count'],
      ['pivot', csv, '--row', 'region', '--value', 'amount', '--func', 'average', '--json'],
      ['pivot', csv, '--row', 'region', '--value', 'amount', '--func', 'min'],
      ['pivot', csv, '--row', 'region', '--value', 'amount', '--func', 'max', '--json'],
      ['pivot', csv, '--row', 'product', '--value', 'qty', '--func', 'sum'],
      ['pivot', csv, '--row', 'region', '--row', 'product', '--value', 'amount'],
      ['pivot', csv, '--row', 'A', '--value', 'C', '--json'],
      ['pivot', csv, '--row', '0', '--value', '2'],
      ['pivot', csv, '--row', 'region', '--value', 'amount', '--out', tmp('pivot-out.tsv')],
      ['pivot', csv, '--row', 'region', '--value', 'amount', '--out', tmp('pivot-out.json'), '--json'],
      ['pivot', book, '--row', 'A', '--value', 'B', '--json'],
      ['pivot', csv, '--value', 'amount'],
      ['pivot', csv, '--row', 'region'],
      ['pivot', csv, '--row', 'region', '--value', 'amount', '--func', 'median'],
      ['pivot', csv, '--row', 'nope', '--value', 'amount'],
      ['pivot', missing, '--row', 'A', '--value', 'B'],
      // pivot parse: pivotTable XML -> PivotDefinition (JSON)
      ['pivot', 'parse', pivotXml],
      ['pivot', 'parse', pivotXml, '--json'],
      ['pivot', 'parse', pivotXml, '--locale', 'ja-JP'],
      ['pivot', 'parse', pivotXml, 'extra'],
      ['pivot', 'parse', pivotXml, '--bogus'],
      ['pivot', 'parse', pivotBadXml],
      ['pivot', 'parse', pivotEmptyXml],
      ['pivot', 'parse', note],
      ['pivot', 'parse'],
      ['pivot', 'parse', missing],
    ],
    build: [
      ['build', buildSpec, tmp('build-out-1.xlsx')],
      ['build', buildSpec, tmp('build-out-2.csv')],
      ['build', buildSpec, tmp('build-out-3.json')],
      ['build', buildSpec, tmp('build-out-4.ods')],
      ['build', buildSpec, tmp('build-out-5.xls')],
      ['build', buildSpec, tmp('build-out-6.html')],
      ['build', buildSpec, tmp('build-out-7.md')],
      ['build', buildSpec, tmp('build-out-8.xlsx'), '--locale', 'ja-JP'],
      ['--locale', 'en-US', 'build', buildSpec, tmp('build-out-9.xlsx')],
      ['build', buildEmptySpec, tmp('build-out-10.xlsx')],
      ['build', buildSpec, tmp('build-out-11.unknown')],
      ['build', buildSpec],
      ['build'],
      ['build', missingSpec, tmp('build-out-12.xlsx')],
      ['build', buildBadSpec, tmp('build-out-13.xlsx')],
    ],
    chart: [
      ['chart', 'parse', chartXml],
      ['chart', 'parse', chartXml, '--json'],
      ['chart', 'parse', chartXml, '--locale', 'ja-JP'],
      ['chart', 'parse', chartXml, '--json', '--locale', 'en-US'],
      ['chart', 'parse', chartBadXml],
      ['chart', 'parse'],
      ['chart', 'parse', missing],
      ['chart', 'render', chartJson],
      ['chart', 'render', chartMinJson],
      ['chart', 'render', chartJson, '--locale', 'en-US'],
      ['chart', 'render', chartBadJson],
      ['chart', 'render'],
      ['chart', 'render', missing],
      ['chart'],
      ['chart', 'bogus', chartXml],
    ],
    whatif: [
      ['whatif', book, '--formula', 'B1', '--input', 'A1', '--values', '1,2,3'],
      ['whatif', book, '--formula', 'Sheet1!B1', '--input', 'Sheet1!A1', '--values', '1,2,3'],
      ['whatif', book, '--formula', 'B1', '--input', 'A1', '--values', '1,2,3,4,5'],
      ['whatif', book, '--formula', 'A3', '--input', 'A1', '--values', '1,2'],
      ['whatif', book, '--formula', 'B1', '--input', 'A1', '--values', 'TRUE,FALSE'],
      ['whatif', book, '--formula', 'B1', '--input', 'A1', '--values', '"a","b"'],
      ['whatif', book, '--formula', 'B1', '--input', 'A1', '--values', '1', '--locale', 'ja-JP'],
      ['whatif', book, '--formula', 'B1', '--input', 'A1', '--values', '1', '--json'],
      ['whatif', book, '--formula', 'B1', '--input', 'A1'],
      ['whatif', book, '--formula', 'B1', '--values', '1'],
      ['whatif', book, '--input', 'A1', '--values', '1'],
      ['whatif', book, '--formula', 'NOPE', '--input', 'A1', '--values', '1'],
      ['whatif', missing, '--formula', 'B1', '--input', 'A1', '--values', '1'],
    ],
    encrypt: [
      ['encrypt', book, tmp('enc-1.xlsx'), '--password', 'pass1'],
      ['encrypt', book, tmp('enc-2.xlsx'), '--password', 'p@ss-日本語'],
      ['encrypt', book, tmp('enc-3.xlsx'), '--password', 'pass', '--locale', 'ja-JP'],
      ['encrypt', csv, tmp('enc-4.xlsx'), '--password', 'pass'],
      ['encrypt', book, tmp('enc-5.xlsx'), '--password', 'pass', '--json'],
      ['encrypt', book, '--password', 'pass'],
      ['encrypt', book, tmp('enc-6.xlsx')],
      ['encrypt'],
      ['encrypt', missing, tmp('enc-7.xlsx'), '--password', 'p'],
      ['encrypt', book, tmp('enc-8.xlsx'), '--password', 'pass', '--bogus'],
    ],
    decrypt: [
      ['decrypt', encrypted, tmp('dec-1.xlsx'), '--password', 'secret'],
      ['decrypt', encrypted, tmp('dec-2.xlsx'), '--password', 'secret', '--locale', 'en-US'],
      ['decrypt', encrypted, tmp('dec-3.xlsx'), '--password', 'wrong'],
      ['decrypt', book, tmp('dec-4.xlsx'), '--password', 'secret'],
      ['decrypt', encrypted, '--password', 'secret'],
      ['decrypt', encrypted, tmp('dec-5.xlsx')],
      ['decrypt'],
      ['decrypt', missing, tmp('dec-6.xlsx'), '--password', 'secret'],
      ['decrypt', encrypted, tmp('dec-7.xlsx'), '--password', 'secret', '--json'],
      ['decrypt', encrypted, tmp('dec-8.xlsx'), '--password', 'secret', '--bogus'],
    ],
    sign: [
      ['sign', book, tmp('signed-1.xlsx'), '--key', priv, '--cert', cert],
      ['sign', book, tmp('signed-2.xlsx'), '--key', priv, '--cert', cert, '--locale', 'ja-JP'],
      ['sign', book, tmp('signed-3.xlsx'), '--key', missing, '--cert', cert],
      ['sign', book, tmp('signed-4.xlsx'), '--key', priv],
      ['sign', book, tmp('signed-5.xlsx'), '--cert', cert],
      ['sign', book, '--key', priv, '--cert', cert],
      ['sign'],
      ['sign', book, tmp('signed-6.xlsx'), '--key', priv, '--cert', cert, '--json'],
      ['sign', missing, tmp('signed-7.xlsx'), '--key', priv, '--cert', cert],
      ['sign', csv, tmp('signed-8.xlsx'), '--key', priv, '--cert', cert],
    ],
    verify: [
      ['verify', signed, '--key', pub],
      ['verify', book, '--key', pub],
      ['verify', signed, '--key', priv],
      ['verify', signed],
      ['verify'],
      ['verify', missing, '--key', pub],
      ['verify', signed, '--key', pub, '--locale', 'ja-JP'],
      ['verify', signed, '--key', pub, '--json'],
      ['verify', csv, '--key', pub],
      ['verify', signed, '--key', pub, '--bogus'],
    ],
    diff: [
      ['diff', book, bookB],
      ['diff', book, book],
      ['diff', book, csv],
      ['diff', csv, csv],
      ['diff', book, '--locale', 'ja-JP'],
      ['diff', book],
      ['diff'],
      ['diff', missing, book],
      ['diff', book, bookB, '--json'],
      ['diff', book, bookB, '--bogus'],
    ],
    styles: [
      ['styles', book],
      ['styles', book, '--json'],
      ['styles', book, '--sheet', 'Sheet1'],
      ['styles', book, '--sheet', 'Sheet1', '--json'],
      ['styles', book, '--sheet', 'NoSuchSheet'],
      ['styles', csv],
      ['styles', csv, '--json'],
      ['styles', book, '--json', '--locale', 'ja-JP'],
      ['styles', missing],
      ['styles'],
      ['styles', book, '--bogus'],
    ],
    '--version': [
      ['--version'],
      ['-v'],
      ['--version', '--locale', 'ja-JP'],
      ['--locale', 'en-US', '--version'],
      ['--version', 'extra'],
      ['--version', '--json'],
      ['-v', '-h'],
      ['--version', 'recalc'],
      ['--version', '--bogus'],
      ['--locale', 'ja-JP', '-v'],
    ],
    '--help': [
      ['--help'],
      ['-h'],
      [],
      ['--locale', 'ja-JP'],
      ['--help', '--json'],
      ['--help', 'eval'],
      ['--version', '--help'],
      ['bogus', '--help'],
      ['eval', '--help'],
      ['recalc', '--help'],
      ['convert', '--help'],
      ['functions', '--help'],
      ['sheets', '--help'],
      ['cells', '--help'],
      ['deps', '--help'],
      ['read', '--help'],
      ['inspect', '--help'],
      ['pivot', '--help'],
      ['whatif', '--help'],
      ['encrypt', '--help'],
      ['decrypt', '--help'],
      ['sign', '--help'],
      ['verify', '--help'],
      ['diff', '--help'],
      ['styles', '--help'],
      ['build', '--help'],
      ['chart', '--help'],
    ],
  };
}

let runs = 0;
let fails = 0;

try {
  // -------------------------------------------------------------------------
  // 一時フィクスチャ
  // -------------------------------------------------------------------------
  const bookPath = tmp('book.xlsx');
  const bookBPath = tmp('book-b.xlsx');
  makeWorkbook(bookPath, 0);
  makeWorkbook(bookBPath, 1);

  const csvPath = tmp('data.csv');
  writeFileSync(
    csvPath,
    'region,product,amount,qty\r\nEast,Apple,10,2\r\nWest,Apple,20,3\r\nEast,Banana,5,4\r\n',
    'utf8',
  );

  const notePath = tmp('note.txt');
  writeFileSync(notePath, 'not a workbook\n', 'utf8');
  const missingPath = tmp('missing.xlsx');
  const missingSpecPath = tmp('missing-spec.json');

  // chart parse 用の最小 chart XML (タイトル・系列・凡例つき)。
  const chartXmlPath = tmp('chart.xml');
  writeFileSync(
    chartXmlPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/>
        <c:ser>
          <c:tx><c:strRef><c:f>Sheet1!$B$1</c:f></c:strRef></c:tx>
          <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f></c:numRef></c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
    <c:legend><c:legendPos val="r"/></c:legend>
  </c:chart>
</c:chartSpace>
`,
    'utf8',
  );
  const chartBadXmlPath = tmp('chart-bad.xml');
  writeFileSync(chartBadXmlPath, '<c:chart><c:plotArea></c:chart>', 'utf8');

  // chart render 用の ChartDefinition JSON (正常・最小・壊れた JSON)。
  const chartJsonPath = tmp('chart.json');
  writeFileSync(
    chartJsonPath,
    JSON.stringify({
      type: 'column',
      title: 'Sales',
      series: [
        {
          nameRef: 'Sheet1!$B$1',
          categoryRef: 'Sheet1!$A$2:$A$4',
          valueRef: 'Sheet1!$B$2:$B$4',
        },
      ],
      legend: 'right',
      axisTitles: { category: 'Month', value: 'Amount' },
      dataLabels: true,
      style: 10,
    }),
    'utf8',
  );
  const chartMinJsonPath = tmp('chart-min.json');
  writeFileSync(chartMinJsonPath, JSON.stringify({ type: 'unknown', title: null, series: [] }), 'utf8');
  const chartBadJsonPath = tmp('chart-bad.json');
  writeFileSync(chartBadJsonPath, '{"type":"column",', 'utf8');

  // pivot parse 用の最小 pivotTable XML (行・列・値フィールド)。
  const pivotXmlPath = tmp('pivot-table.xml');
  writeFileSync(
    pivotXmlPath,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" dataCaption="Values">
  <pivotFields>
    <pivotField axis="axisRow" name="Region" sortType="ascending"/>
    <pivotField axis="axisCol" name="Product"/>
    <pivotField dataField="1" name="Amount"/>
  </pivotFields>
  <rowFields><field x="0"/></rowFields>
  <colFields><field x="1"/></colFields>
  <dataFields><dataField name="Sum of Amount" subtotal="sum" fld="2"/></dataFields>
</pivotTableDefinition>
`,
    'utf8',
  );
  const pivotBadXmlPath = tmp('pivot-bad.xml');
  writeFileSync(pivotBadXmlPath, '<pivotTableDefinition><pivotFields>', 'utf8');
  const pivotEmptyXmlPath = tmp('pivot-empty.xml');
  writeFileSync(pivotEmptyXmlPath, '<pivotTableDefinition/>', 'utf8');

  // build 用の JSON 仕様 (セル・数式・書式・結合・条件付き書式・プロパティなど)。
  const buildSpecPath = tmp('build-spec.json');
  writeFileSync(
    buildSpecPath,
    JSON.stringify({
      properties: { title: 'Matrix Book', creator: 'cli-matrix' },
      activeSheet: 'Sheet1',
      names: { Total: 'Sheet1!$A$3' },
      sheets: [
        {
          name: 'Sheet1',
          freezePanes: 'A2',
          columnWidths: { 0: 20 },
          rowHeights: { 2: 30 },
          merged: ['C1:D1'],
          cells: {
            A1: { value: 10 },
            A2: { value: 20 },
            A3: { formula: '=SUM(A1:A2)' },
            B1: { value: 'hello', font: { bold: true, italic: true, color: 'FF0000' } },
            B2: { formula: '=B1&"!"', format: '0.00' },
            C1: { value: true, fill: { color: 'FFFF00' } },
            D1: { comment: { author: 'tester', text: 'note' } },
          },
          conditionalFormats: [
            {
              sqref: 'A1:A3',
              type: 'cellIs',
              operator: 'greaterThan',
              formulas: ['15'],
              priority: 1,
            },
          ],
        },
        { name: 'Data', cells: { A1: { value: 1 }, A2: { value: 2 } } },
      ],
    }),
    'utf8',
  );
  const buildEmptySpecPath = tmp('build-empty.json');
  writeFileSync(buildEmptySpecPath, '{}', 'utf8');
  const buildBadSpecPath = tmp('build-bad.json');
  writeFileSync(buildBadSpecPath, '{"sheets":[', 'utf8');

  const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const privPath = tmp('private.pem');
  const pubPath = tmp('public.pem');
  const certPath = tmp('cert.pem');
  writeFileSync(privPath, privateKey.export({ type: 'pkcs8', format: 'pem' }).toString(), 'utf8');
  writeFileSync(pubPath, publicKey.export({ type: 'spki', format: 'pem' }).toString(), 'utf8');
  writeFileSync(
    certPath,
    '-----BEGIN CERTIFICATE-----\n' +
      Buffer.from('xlcompat cli matrix certificate').toString('base64') +
      '\n-----END CERTIFICATE-----\n',
    'utf8',
  );

  // decrypt / verify 用の入力は CLI に依存せずライブラリで直接作る。
  const encryptedPath = tmp('encrypted-fixture.xlsx');
  writeFileSync(encryptedPath, encryptXlsx(readFileSync(bookPath), 'secret'));
  const signedPath = tmp('signed-fixture.xlsx');
  writeFileSync(
    signedPath,
    signXlsx(
      readFileSync(bookPath),
      readFileSync(privPath, 'utf8'),
      readFileSync(certPath, 'utf8'),
    ),
  );

  const matrix = buildMatrix({
    book: bookPath,
    bookB: bookBPath,
    csv: csvPath,
    note: notePath,
    missing: missingPath,
    encrypted: encryptedPath,
    signed: signedPath,
    priv: privPath,
    pub: pubPath,
    cert: certPath,
    chartXml: chartXmlPath,
    chartBadXml: chartBadXmlPath,
    chartJson: chartJsonPath,
    chartMinJson: chartMinJsonPath,
    chartBadJson: chartBadJsonPath,
    pivotXml: pivotXmlPath,
    pivotBadXml: pivotBadXmlPath,
    pivotEmptyXml: pivotEmptyXmlPath,
    buildSpec: buildSpecPath,
    buildEmptySpec: buildEmptySpecPath,
    buildBadSpec: buildBadSpecPath,
    missingSpec: missingSpecPath,
  });

  // 仕様 (各コマンド 10〜30 通り, 合計 280 以上) を満たしているか先に確認する。
  const total = Object.values(matrix).reduce((sum, cases) => sum + cases.length, 0);
  const violations: string[] = [];
  for (const [command, cases] of Object.entries(matrix)) {
    if (cases.length < 10 || cases.length > 30) {
      violations.push(`${command}: ${cases.length} cases (expected 10..30)`);
    }
  }
  if (total < 280) violations.push(`total ${total} cases (expected >= 280)`);
  if (violations.length > 0) {
    for (const violation of violations) {
      process.stdout.write(`FAIL matrix-size ${violation}\n`);
      fails++;
    }
  } else {
    process.stdout.write(`matrix: ${Object.keys(matrix).length} commands, ${total} cases\n`);
  }

  // -------------------------------------------------------------------------
  // 実行
  // -------------------------------------------------------------------------
  for (const [command, cases] of Object.entries(matrix)) {
    for (const args of cases) {
      runs++;
      const result = run(args);
      const reason = check(command, args, result);
      if (reason === undefined) {
        process.stdout.write(`PASS ${command} ${label(args)}\n`);
      } else {
        fails++;
        process.stdout.write(`FAIL ${command} ${label(args)}: ${reason}\n`);
      }
    }
  }
} finally {
  rmSync(TMP, { recursive: true, force: true });
}

// ---------------------------------------------------------------------------
// 集計
// ---------------------------------------------------------------------------
process.stdout.write(`runs: ${runs}, fails: ${fails}\n`);
process.exitCode = fails === 0 ? 0 : 1;
