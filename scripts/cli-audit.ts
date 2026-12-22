#!/usr/bin/env node
/**
 * xlcompat CLI の全コマンド監査。
 *
 * 方針:
 *  - 各コマンドを `node bin/xlcompat.ts ...` として子プロセスで実行する
 *  - 正常系は終了コード 0 と出力内容を確認する
 *  - 異常系は終了コード 1 と stderr のメッセージを確認する
 *  - 一時ファイルは os.tmpdir() 配下に作り、最後に必ず削除する
 *
 * 実行: node scripts/cli-audit.ts
 */

import { spawnSync } from 'node:child_process';
import { generateKeyPairSync } from 'node:crypto';
import {
  existsSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Workbook, writeXlsx } from '../src/index.ts';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const BIN = 'bin/xlcompat.ts';
const TMP = mkdtempSync(join(tmpdir(), 'xlcompat-cli-audit-'));

const COMMANDS = [
  'recalc',
  'convert',
  'eval',
  'functions',
  'sheets',
  'cells',
  'deps',
  'pivot',
  'whatif',
  'encrypt',
  'decrypt',
  'sign',
  'verify',
  'diff',
  'styles',
  '--help',
] as const;

interface AuditResult {
  command: string;
  caseName: string;
  ok: boolean;
  detail: string;
}

interface RunResult {
  status: number | null;
  stdout: string;
  stderr: string;
  error: string | undefined;
}

type Check = (result: RunResult) => true | string;

const results: AuditResult[] = [];

/** 一時ディレクトリ内のパス。 */
function tmp(name: string): string {
  return join(TMP, name);
}

/** shell を介さずに `node bin/xlcompat.ts ...` を実行する。 */
function run(args: string[]): RunResult {
  const result = spawnSync('node', [BIN, ...args], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: 120_000,
    windowsHide: true,
  });
  return {
    status: result.status,
    stdout: result.stdout ?? '',
    stderr: result.stderr ?? '',
    error: result.error === undefined ? undefined : result.error.message,
  };
}

function record(command: string, caseName: string, ok: boolean, detail = ''): void {
  results.push({ command, caseName, ok, detail });
  if (ok) {
    console.log(`PASS ${command} ${caseName}`);
  } else {
    console.log(`FAIL ${command} ${caseName}${detail === '' ? '' : ` :: ${detail}`}`);
  }
}

/** 正常系: 終了コード 0 + 追加チェック。 */
function expectOk(command: string, caseName: string, args: string[], check: Check = () => true): void {
  const result = run(args);
  if (result.status !== 0) {
    record(
      command,
      caseName,
      false,
      `exit=${String(result.status)}${result.error === undefined ? '' : ` error=${result.error}`} stderr=${JSON.stringify(result.stderr.trim())}`,
    );
    return;
  }
  const checked = check(result);
  if (checked === true) {
    record(command, caseName, true);
  } else {
    record(command, caseName, false, checked);
  }
}

/** 異常系: 終了コード 1 + 空でない stderr (+ 任意のパターン)。 */
function expectFail(
  command: string,
  caseName: string,
  args: string[],
  stderrPattern?: RegExp,
): void {
  const result = run(args);
  const stderr = result.stderr.trim();
  const ok =
    result.status === 1 &&
    stderr.length > 0 &&
    (stderrPattern === undefined || stderrPattern.test(stderr));
  record(
    command,
    caseName,
    ok,
    ok
      ? ''
      : `expected exit=1 stderr=${stderrPattern === undefined ? 'non-empty' : String(stderrPattern)}; got exit=${String(result.status)} stderr=${JSON.stringify(stderr)}`,
  );
}

/** 意味的な異常系 (例: verify の NG) 用。 */
function expectExit1(command: string, caseName: string, args: string[], check: Check): void {
  const result = run(args);
  if (result.status !== 1) {
    record(command, caseName, false, `expected exit=1; got exit=${String(result.status)} stderr=${JSON.stringify(result.stderr.trim())}`);
    return;
  }
  const checked = check(result);
  if (checked === true) record(command, caseName, true);
  else record(command, caseName, false, checked);
}

function includes(text: string, needle: string): true | string {
  return text.includes(needle) ? true : `output does not include ${JSON.stringify(needle)}: ${JSON.stringify(text.slice(0, 300))}`;
}

function fileExists(path: string): true | string {
  if (!existsSync(path)) return `file does not exist: ${path}`;
  if (statSync(path).size === 0) return `file is empty: ${path}`;
  return true;
}

/** 2 シート・数式・スタイル入りの監査用 xlsx を作る。 */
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

let failed = 0;

try {
  // -------------------------------------------------------------------------
  // 一時フィクスチャ
  // -------------------------------------------------------------------------
  const csvPath = tmp('data.csv');
  writeFileSync(
    csvPath,
    'region,product,amount,qty\r\nEast,Apple,10,2\r\nWest,Apple,20,3\r\nEast,Banana,5,4\r\n',
    'utf8',
  );

  const bookPath = tmp('book.xlsx');
  const bookBPath = tmp('book-b.xlsx');
  makeWorkbook(bookPath, 0);
  makeWorkbook(bookBPath, 1);

  const missingPath = tmp('missing.xlsx');
  const textPath = tmp('note.txt');
  writeFileSync(textPath, 'not a workbook\n', 'utf8');

  const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const keyPath = tmp('private.pem');
  const pubPath = tmp('public.pem');
  const certPath = tmp('cert.pem');
  writeFileSync(keyPath, privateKey.export({ type: 'pkcs8', format: 'pem' }).toString(), 'utf8');
  writeFileSync(pubPath, publicKey.export({ type: 'spki', format: 'pem' }).toString(), 'utf8');
  writeFileSync(
    certPath,
    '-----BEGIN CERTIFICATE-----\n' +
      Buffer.from('xlcompat cli audit certificate').toString('base64') +
      '\n-----END CERTIFICATE-----\n',
    'utf8',
  );

  const recalcOut = tmp('recalc-out.csv');
  const convertedXlsx = tmp('converted.xlsx');
  const pivotOut = tmp('pivot.tsv');
  const encryptedPath = tmp('encrypted.xlsx');
  const decryptedPath = tmp('decrypted.xlsx');
  const signedPath = tmp('signed.xlsx');

  // -------------------------------------------------------------------------
  // recalc
  // -------------------------------------------------------------------------
  expectOk('recalc', 'stdout', ['recalc', bookPath], (r) => {
    const a = includes(r.stdout, 'Sheet1!A3 = 30');
    if (a !== true) return a;
    const b = includes(r.stdout, 'Data!A2 = 31');
    if (b !== true) return b;
    return includes(r.stdout, 'Sheet1!C2 = big');
  });
  expectOk('recalc', '--out', ['recalc', bookPath, '--out', recalcOut], () => {
    const f = fileExists(recalcOut);
    if (f !== true) return f;
    return includes(readFileSync(recalcOut, 'utf8'), '30');
  });
  expectOk('recalc', '--locale ja-JP', ['recalc', bookPath, '--locale', 'ja-JP'], (r) =>
    includes(r.stdout, 'Sheet1!A3 = 30'),
  );
  expectFail('recalc', 'missing-input', ['recalc'], /input/i);
  expectFail('recalc', 'missing-file', ['recalc', missingPath]);
  expectFail('recalc', 'invalid-locale', ['recalc', bookPath, '--locale', 'fr-FR'], /locale/i);

  // -------------------------------------------------------------------------
  // convert
  // -------------------------------------------------------------------------
  expectOk('convert', 'csv-to-xlsx', ['convert', csvPath, convertedXlsx], () =>
    fileExists(convertedXlsx),
  );
  expectOk('convert', 'xlsx-to-json', ['convert', convertedXlsx, tmp('converted.json')], () => {
    const out = tmp('converted.json');
    const f = fileExists(out);
    if (f !== true) return f;
    const parsed = JSON.parse(readFileSync(out, 'utf8')) as Record<string, Record<string, unknown>>;
    return parsed.Sheet1?.A1 === 'region'
      ? true
      : `unexpected JSON: ${JSON.stringify(parsed).slice(0, 300)}`;
  });
  expectFail('convert', 'missing-input', ['convert'], /input/i);
  expectFail('convert', 'missing-output', ['convert', csvPath], /output/i);
  expectFail('convert', 'missing-file', ['convert', missingPath, tmp('x.xlsx')]);
  expectFail('convert', 'unsupported-output', ['convert', csvPath, tmp('x.unknown')], /Unsupported output/i);

  // -------------------------------------------------------------------------
  // eval
  // -------------------------------------------------------------------------
  expectOk('eval', 'formula', ['eval', '=SUM(1,2,3)'], (r) =>
    r.stdout.trim() === '6' ? true : `expected 6, got ${JSON.stringify(r.stdout.trim())}`,
  );
  expectOk('eval', '--file', ['eval', '=A1*2', '--file', bookPath], (r) =>
    r.stdout.trim() === '20' ? true : `expected 20, got ${JSON.stringify(r.stdout.trim())}`,
  );
  expectOk('eval', '--locale ja-JP', ['eval', '=DOLLAR(1234.5)', '--locale', 'ja-JP'], (r) =>
    r.stdout.trim() === '¥1,234.50'
      ? true
      : `expected ¥1,234.50, got ${JSON.stringify(r.stdout.trim())}`,
  );
  expectFail('eval', 'missing-formula', ['eval'], /formula/i);
  expectFail('eval', 'invalid-locale', ['eval', '=1+1', '--locale', 'xx-YY'], /locale/i);
  expectFail('eval', 'missing-file', ['eval', '=1', '--file', missingPath]);

  // -------------------------------------------------------------------------
  // functions (引数を取らないため、異常系はグローバルな unknown command で代替)
  // -------------------------------------------------------------------------
  expectOk('functions', 'list', ['functions'], (r) => {
    const names = r.stdout.trim().split(/\r?\n/);
    if (!names.includes('SUM')) return 'SUM is not listed';
    if (!names.includes('VLOOKUP')) return 'VLOOKUP is not listed';
    if (names.length < 100) return `too few functions: ${names.length}`;
    return true;
  });

  // -------------------------------------------------------------------------
  // sheets
  // -------------------------------------------------------------------------
  expectOk('sheets', 'list', ['sheets', bookPath], (r) => {
    const a = includes(r.stdout, 'Sheet1');
    if (a !== true) return a;
    return includes(r.stdout, 'Data');
  });
  expectFail('sheets', 'missing-input', ['sheets'], /input/i);
  expectFail('sheets', 'missing-file', ['sheets', missingPath]);

  // -------------------------------------------------------------------------
  // cells
  // -------------------------------------------------------------------------
  expectOk('cells', 'all', ['cells', bookPath], (r) => {
    const a = includes(r.stdout, 'Sheet1!A1 = 10');
    if (a !== true) return a;
    return includes(r.stdout, '=SUM(A1:A2)');
  });
  expectOk('cells', '--sheet Data', ['cells', bookPath, '--sheet', 'Data'], (r) => {
    const a = includes(r.stdout, 'Data!A1 = 5');
    if (a !== true) return a;
    return /^Sheet1!/m.test(r.stdout) ? 'Sheet1 rows should be filtered out' : true;
  });
  expectFail('cells', 'missing-input', ['cells'], /input/i);
  expectFail('cells', 'unknown-sheet', ['cells', bookPath, '--sheet', 'NoSuchSheet'], /sheet/i);
  expectFail('cells', 'missing-file', ['cells', missingPath]);

  // -------------------------------------------------------------------------
  // deps
  // -------------------------------------------------------------------------
  expectOk('deps', 'graph', ['deps', bookPath], (r) => {
    const a = includes(r.stdout, 'Sheet1!B1 -> Sheet1!A1');
    if (a !== true) return a;
    return includes(r.stdout, 'Data!A2 -> Sheet1!A3');
  });
  expectFail('deps', 'missing-input', ['deps'], /input/i);
  expectFail('deps', 'missing-file', ['deps', missingPath]);

  // -------------------------------------------------------------------------
  // pivot
  // -------------------------------------------------------------------------
  expectOk('pivot', 'sum', ['pivot', csvPath, '--row', 'region', '--value', 'amount'], (r) => {
    const a = includes(r.stdout, 'East\t15');
    if (a !== true) return a;
    return includes(r.stdout, 'West\t20');
  });
  expectOk('pivot', '--func average --out', [
    'pivot', csvPath, '--row', 'region', '--value', 'amount', '--func', 'average', '--out', pivotOut,
  ], () => {
    const f = fileExists(pivotOut);
    if (f !== true) return f;
    const text = readFileSync(pivotOut, 'utf8');
    const a = includes(text, 'East\t7.5');
    if (a !== true) return a;
    return includes(text, 'West\t20');
  });
  expectFail('pivot', 'missing-input', ['pivot'], /input/i);
  expectFail('pivot', 'missing-row', ['pivot', csvPath, '--value', 'amount'], /--row/);
  expectFail('pivot', 'missing-value', ['pivot', csvPath, '--row', 'region'], /--value/);
  expectFail('pivot', 'invalid-func', [
    'pivot', csvPath, '--row', 'region', '--value', 'amount', '--func', 'median',
  ], /--func/);
  expectFail('pivot', 'missing-file', ['pivot', missingPath, '--row', 'region', '--value', 'amount']);

  // -------------------------------------------------------------------------
  // whatif
  // -------------------------------------------------------------------------
  expectOk('whatif', 'values', [
    'whatif', bookPath, '--formula', 'B1', '--input', 'A1', '--values', '1,2,3',
  ], (r) => {
    const lines = r.stdout.trim().split(/\r?\n/);
    const expected = ['1 -> 2', '2 -> 4', '3 -> 6'];
    return JSON.stringify(lines) === JSON.stringify(expected)
      ? true
      : `expected ${JSON.stringify(expected)}, got ${JSON.stringify(lines)}`;
  });
  expectFail('whatif', 'missing-input', ['whatif'], /input/i);
  expectFail('whatif', 'missing-formula', [
    'whatif', bookPath, '--input', 'A1', '--values', '1',
  ], /--formula/);
  expectFail('whatif', 'invalid-ref', [
    'whatif', bookPath, '--formula', 'NOTAREF', '--input', 'A1', '--values', '1',
  ], /Invalid cell reference/);
  expectFail('whatif', 'missing-file', [
    'whatif', missingPath, '--formula', 'B1', '--input', 'A1', '--values', '1',
  ]);

  // -------------------------------------------------------------------------
  // encrypt
  // -------------------------------------------------------------------------
  expectOk('encrypt', 'xlsx', [
    'encrypt', bookPath, encryptedPath, '--password', 'p@ss-日本語',
  ], () => {
    const f = fileExists(encryptedPath);
    if (f !== true) return f;
    const head = readFileSync(encryptedPath).subarray(0, 8).toString('hex');
    return head === 'd0cf11e0a1b11ae1' ? true : `unexpected header: ${head}`;
  });
  expectFail('encrypt', 'missing-input', ['encrypt'], /input/i);
  expectFail('encrypt', 'missing-output', ['encrypt', bookPath], /output/i);
  expectFail('encrypt', 'missing-password', ['encrypt', bookPath, encryptedPath], /password/i);
  expectFail('encrypt', 'missing-file', ['encrypt', missingPath, tmp('x.xlsx'), '--password', 'x']);

  // -------------------------------------------------------------------------
  // decrypt
  // -------------------------------------------------------------------------
  expectOk('decrypt', 'roundtrip', [
    'decrypt', encryptedPath, decryptedPath, '--password', 'p@ss-日本語',
  ], () => {
    const f = fileExists(decryptedPath);
    if (f !== true) return f;
    return readFileSync(decryptedPath).equals(readFileSync(bookPath))
      ? true
      : 'decrypted bytes differ from the original xlsx';
  });
  expectFail('decrypt', 'missing-input', ['decrypt'], /input/i);
  expectFail('decrypt', 'missing-output', ['decrypt', encryptedPath], /output/i);
  expectFail('decrypt', 'missing-password', ['decrypt', encryptedPath, decryptedPath], /password/i);
  expectFail('decrypt', 'not-encrypted', [
    'decrypt', bookPath, tmp('plain-out.xlsx'), '--password', 'x',
  ], /encrypt/i);

  // -------------------------------------------------------------------------
  // sign
  // -------------------------------------------------------------------------
  expectOk('sign', 'xlsx', [
    'sign', bookPath, signedPath, '--key', keyPath, '--cert', certPath,
  ], () => fileExists(signedPath));
  expectFail('sign', 'missing-input', ['sign'], /input/i);
  expectFail('sign', 'missing-output', ['sign', bookPath], /output/i);
  expectFail('sign', 'missing-key', ['sign', bookPath, signedPath, '--cert', certPath], /--key/);
  expectFail('sign', 'missing-cert', ['sign', bookPath, signedPath, '--key', keyPath], /--cert/);
  expectFail('sign', 'missing-key-file', [
    'sign', bookPath, signedPath, '--key', missingPath, '--cert', certPath,
  ]);

  // -------------------------------------------------------------------------
  // verify
  // -------------------------------------------------------------------------
  expectOk('verify', 'signed', ['verify', signedPath, '--key', pubPath], (r) =>
    r.stdout.trim() === 'OK' ? true : `expected OK, got ${JSON.stringify(r.stdout.trim())}`,
  );
  expectFail('verify', 'missing-input', ['verify'], /input/i);
  expectFail('verify', 'missing-key', ['verify', signedPath], /--key/);
  expectFail('verify', 'missing-file', ['verify', missingPath, '--key', pubPath]);
  expectExit1('verify', 'unsigned-is-NG', ['verify', bookPath, '--key', pubPath], (r) =>
    r.stdout.trim() === 'NG'
      ? true
      : `expected stdout NG, got ${JSON.stringify(r.stdout.trim())}`,
  );

  // -------------------------------------------------------------------------
  // diff
  // -------------------------------------------------------------------------
  expectOk('diff', 'different-workbooks', ['diff', bookPath, bookBPath], (r) => {
    const a = includes(r.stdout, 'Sheet1!A1: 10 -> 11');
    if (a !== true) return a;
    return includes(r.stdout, 'Sheet1!A3: 30 -> 31');
  });
  expectOk('diff', 'identical-workbooks', ['diff', bookPath, bookPath], (r) =>
    r.stdout.trim() === '' ? true : `expected no output, got ${JSON.stringify(r.stdout)}`,
  );
  expectFail('diff', 'missing-a', ['diff'], /a/);
  expectFail('diff', 'missing-b', ['diff', bookPath], /b/);
  expectFail('diff', 'missing-file', ['diff', bookPath, missingPath]);

  // -------------------------------------------------------------------------
  // styles
  // -------------------------------------------------------------------------
  expectOk('styles', 'styled-xlsx', ['styles', bookPath], (r) => {
    const a = includes(r.stdout, 'Sheet1!A1:');
    if (a !== true) return a;
    const b = includes(r.stdout, 'format=0.00');
    if (b !== true) return b;
    const c = includes(r.stdout, 'bold=true');
    if (c !== true) return c;
    return includes(r.stdout, 'FF0000');
  });
  expectOk('styles', '--sheet Sheet1', ['styles', bookPath, '--sheet', 'Sheet1'], (r) =>
    r.stdout.includes('Data!') ? 'Data sheet should be filtered out' : true,
  );
  expectFail('styles', 'missing-input', ['styles'], /input/i);
  expectFail('styles', 'unknown-sheet', ['styles', bookPath, '--sheet', 'NoSuchSheet'], /sheet/i);
  expectFail('styles', 'missing-file', ['styles', missingPath]);

  // -------------------------------------------------------------------------
  // --help / グローバル
  // -------------------------------------------------------------------------
  expectOk('--help', 'usage', ['--help'], (r) => {
    const a = includes(r.stdout, 'Usage');
    if (a !== true) return a;
    for (const command of COMMANDS) {
      if (command === '--help') continue;
      if (!r.stdout.includes(command)) return `usage does not mention ${command}`;
    }
    return true;
  });
  expectOk('--help', '-h', ['-h'], (r) => includes(r.stdout, 'Usage'));
  expectFail('--help', 'unknown-command', ['bogus'], /Unknown command/);
} finally {
  rmSync(TMP, { recursive: true, force: true });
}

// ---------------------------------------------------------------------------
// 集計
// ---------------------------------------------------------------------------
console.log('\n=== SUMMARY ===');
console.log('command    PASS FAIL');
for (const command of COMMANDS) {
  const rows = results.filter((r) => r.command === command);
  const pass = rows.filter((r) => r.ok).length;
  const fail = rows.length - pass;
  console.log(`${command.padEnd(10)} ${String(pass).padStart(4)} ${String(fail).padStart(4)}`);
}
const passCount = results.filter((r) => r.ok).length;
failed = results.length - passCount;
console.log(`TOTAL      ${String(passCount).padStart(4)} ${String(failed).padStart(4)}`);

process.exitCode = failed === 0 ? 0 : 1;
