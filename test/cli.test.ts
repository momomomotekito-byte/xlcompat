import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync, spawn, spawnSync } from 'node:child_process';
import { generateKeyPairSync } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Workbook, writeXlsx } from '../src/index.ts';
import type { Sheet } from '../src/index.ts';

const root = fileURLToPath(new URL('..', import.meta.url));
const tmpDir = mkdtempSync(join(tmpdir(), 'xlcompat-cli-'));

after(() => {
  rmSync(tmpDir, { recursive: true, force: true });
});

/** node bin/xlcompat.ts ... を実行して標準出力を返す。 */
function run(args: string[]): string {
  return execFileSync('node', ['bin/xlcompat.ts', ...args], {
    cwd: root,
    encoding: 'utf8',
  });
}

/** 失敗を期待する実行。 */
function runFail(args: string[]): { status: number | null; stdout: string; stderr: string } {
  const result = spawnSync('node', ['bin/xlcompat.ts', ...args], {
    cwd: root,
    encoding: 'utf8',
  });
  return { status: result.status, stdout: result.stdout, stderr: result.stderr };
}

/** stdout の読み取り側を閉じた状態で実行し、終了コードを返す (EPIPE の再現)。 */
function runWithClosedStdout(args: string[]): Promise<number | null> {
  return new Promise((resolve) => {
    const child = spawn('node', ['bin/xlcompat.ts', ...args], {
      cwd: root,
      stdio: ['ignore', 'pipe', 'pipe'],
    });
    child.stdout.destroy();
    child.stderr.resume();
    child.on('close', (code) => resolve(code));
  });
}

/** 指定内容の xlsx を一時ディレクトリに作り、そのパスを返す。 */
function makeXlsx(name: string, configure: (sheet: Sheet) => void): string {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Sheet1');
  configure(sheet);
  const path = join(tmpDir, name);
  writeXlsx(workbook, path);
  return path;
}

/** ワークブック全体を組み立てて xlsx を作る (複数シート・スタイル用)。 */
function makeWorkbookXlsx(name: string, configure: (workbook: Workbook) => void): string {
  const workbook = new Workbook();
  configure(workbook);
  const path = join(tmpDir, name);
  writeXlsx(workbook, path);
  return path;
}

test('functions: SUM と VLOOKUP を含む', () => {
  const out = run(['functions']);
  const names = out.trim().split(/\r?\n/);
  assert.ok(names.includes('SUM'), 'SUM が一覧にない');
  assert.ok(names.includes('VLOOKUP'), 'VLOOKUP が一覧にない');
});

test('eval: =1+2 は 3', () => {
  assert.equal(run(['eval', '=1+2']).trim(), '3');
});

test('eval: --file の先頭シートを参照できる', () => {
  const path = makeXlsx('eval.xlsx', (sheet) => {
    sheet.set('A1', 10);
    sheet.set('A2', 20);
  });
  assert.equal(run(['eval', '=SUM(A1:A2)', '--file', path]).trim(), '30');
});

test('recalc: 再計算したセルを "Sheet1!A1 = 値" で出力する', () => {
  const path = makeXlsx('recalc.xlsx', (sheet) => {
    sheet.set('A1', 1);
    sheet.set('A2', 2);
    sheet.setFormula('A3', '=SUM(A1:A2)');
  });
  const out = run(['recalc', path]);
  assert.match(out, /Sheet1!A1 = 1/);
  assert.match(out, /Sheet1!A2 = 2/);
  assert.match(out, /Sheet1!A3 = 3/);
});

test('recalc --out: 再計算結果を csv に保存する', () => {
  const path = makeXlsx('recalc-out.xlsx', (sheet) => {
    sheet.set('A1', 2);
    sheet.set('A2', 3);
    sheet.setFormula('A3', '=SUM(A1:A2)');
  });
  const out = join(tmpDir, 'recalc-out.csv');
  run(['recalc', path, '--out', out]);
  assert.equal(readFileSync(out, 'utf8').split(/\r?\n/).join('\n'), '2\n3\n5');
});

test('convert: xlsx から csv へ変換', () => {
  const path = makeXlsx('convert-csv.xlsx', (sheet) => {
    sheet.set('A1', 1);
    sheet.set('B1', 2);
  });
  const out = join(tmpDir, 'convert.csv');
  run(['convert', path, out]);
  assert.equal(readFileSync(out, 'utf8'), '1,2');
});

test('convert: xlsx から json へ変換', () => {
  const path = makeXlsx('convert-json.xlsx', (sheet) => {
    sheet.set('A1', 1);
    sheet.set('B1', 'text');
  });
  const out = join(tmpDir, 'convert.json');
  run(['convert', path, out]);
  const parsed = JSON.parse(readFileSync(out, 'utf8')) as Record<string, Record<string, unknown>>;
  assert.deepEqual(parsed, { Sheet1: { A1: 1, B1: 'text' } });
});

test('不明なコマンドは終了コード 1', () => {
  const { status, stderr } = runFail(['bogus']);
  assert.equal(status, 1);
  assert.match(stderr, /Unknown command/);
});

test('入力ファイルが無い場合は終了コード 1', () => {
  const { status, stderr } = runFail(['recalc']);
  assert.equal(status, 1);
  assert.match(stderr, /input/);
});

test('--help は使い方を表示する', () => {
  const out = run(['--help']);
  assert.match(out, /Usage/);
  assert.match(out, /recalc/);
  assert.match(out, /convert/);
  assert.match(out, /eval/);
});

test('sheets: シート名を一覧表示する', () => {
  const path = makeWorkbookXlsx('sheets.xlsx', (workbook) => {
    workbook.addSheet('First');
    workbook.addSheet('Second');
  });
  assert.deepEqual(run(['sheets', path]).trim().split(/\r?\n/), ['First', 'Second']);
});

test('cells: セル値と数式を表示する', () => {
  const path = makeXlsx('cells.xlsx', (sheet) => {
    sheet.set('A1', 123);
    sheet.set('B1', 'text');
    sheet.setFormula('A2', '=SUM(A1:A1)');
  });
  const out = run(['cells', path]);
  assert.match(out, /Sheet1!A1 = 123/);
  assert.match(out, /Sheet1!B1 = text/);
  assert.match(out, /Sheet1!A2 = .*=SUM\(A1:A1\)/);
});

test('cells --sheet: 指定シートだけを表示する', () => {
  const path = makeWorkbookXlsx('cells-sheet.xlsx', (workbook) => {
    workbook.addSheet('One').set('A1', 1);
    workbook.addSheet('Two').set('A1', 2);
  });
  const out = run(['cells', path, '--sheet', 'Two']);
  assert.match(out, /Two!A1 = 2/);
  assert.doesNotMatch(out, /One!A1/);
});

test('deps: 依存先と循環参照を表示する', () => {
  const path = makeXlsx('deps.xlsx', (sheet) => {
    sheet.set('A1', 1);
    sheet.setFormula('A2', '=A1');
    sheet.setFormula('C1', '=D1');
    sheet.setFormula('D1', '=C1');
  });
  const out = run(['deps', path]);
  assert.match(out, /Sheet1!A2 -> Sheet1!A1/);
  assert.match(out, /circular reference: .*C1.*D1/);
});

test('pivot: 行フィールドごとに値を集計する', () => {
  const path = makeXlsx('pivot.xlsx', (sheet) => {
    sheet.set('A1', '地域');
    sheet.set('B1', '商品');
    sheet.set('C1', '売上');
    sheet.set('A2', '東');
    sheet.set('B2', 'A');
    sheet.set('C2', 100);
    sheet.set('A3', '東');
    sheet.set('B3', 'B');
    sheet.set('C3', 200);
    sheet.set('A4', '西');
    sheet.set('B4', 'A');
    sheet.set('C4', 150);
    sheet.set('A5', '西');
    sheet.set('B5', 'B');
    sheet.set('C5', 50);
    sheet.set('A6', '東');
    sheet.set('B6', 'A');
    sheet.set('C6', 20);
  });
  const out = run(['pivot', path, '--row', '地域', '--value', '売上', '--func', 'sum']);
  assert.match(out, /地域\t売上/);
  assert.match(out, /東\t320/);
  assert.match(out, /西\t200/);
});

test('whatif: 入力値ごとに数式セルを再計算する', () => {
  const path = makeXlsx('whatif.xlsx', (sheet) => {
    sheet.set('A1', 10);
    sheet.setFormula('B1', '=A1*2');
  });
  const out = run(['whatif', path, '--formula', 'B1', '--input', 'A1', '--values', '1,2,3']);
  assert.deepEqual(out.trim().split(/\r?\n/), ['1 -> 2', '2 -> 4', '3 -> 6']);
});

test('encrypt -> decrypt: 往復して元のセル値に戻る', () => {
  const path = makeXlsx('encrypt.xlsx', (sheet) => {
    sheet.set('A1', 7);
    sheet.set('B1', '秘密');
  });
  const encrypted = join(tmpDir, 'encrypted.bin');
  const decrypted = join(tmpDir, 'decrypted.xlsx');
  run(['encrypt', path, encrypted, '--password', 'p@ss-日本語']);
  run(['decrypt', encrypted, decrypted, '--password', 'p@ss-日本語']);
  const out = run(['recalc', decrypted]);
  assert.match(out, /Sheet1!A1 = 7/);
  assert.match(out, /Sheet1!B1 = 秘密/);
});

test('sign -> verify: 署名を検証できる (OK)', () => {
  const path = makeXlsx('sign.xlsx', (sheet) => {
    sheet.set('A1', 1);
  });
  const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const keyPath = join(tmpDir, 'private.pem');
  const pubPath = join(tmpDir, 'public.pem');
  const certPath = join(tmpDir, 'cert.pem');
  writeFileSync(keyPath, privateKey.export({ type: 'pkcs8', format: 'pem' }).toString());
  writeFileSync(pubPath, publicKey.export({ type: 'spki', format: 'pem' }).toString());
  writeFileSync(
    certPath,
    '-----BEGIN CERTIFICATE-----\n' +
      Buffer.from('xlcompat test certificate').toString('base64') +
      '\n-----END CERTIFICATE-----\n',
  );

  const signed = join(tmpDir, 'signed.xlsx');
  run(['sign', path, signed, '--key', keyPath, '--cert', certPath]);
  assert.equal(run(['verify', signed, '--key', pubPath]).trim(), 'OK');
});

test('verify: 未署名は NG で終了コード 1', () => {
  const path = makeXlsx('unsigned.xlsx', (sheet) => {
    sheet.set('A1', 1);
  });
  const { publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const pubPath = join(tmpDir, 'verify-public.pem');
  writeFileSync(pubPath, publicKey.export({ type: 'spki', format: 'pem' }).toString());

  const { status, stdout } = runFail(['verify', path, '--key', pubPath]);
  assert.equal(status, 1);
  assert.equal(stdout.trim(), 'NG');
});

test('diff: セル値の差分だけを検出する', () => {
  const a = makeXlsx('diff-a.xlsx', (sheet) => {
    sheet.set('A1', 1);
    sheet.set('B1', 'same');
  });
  const b = makeXlsx('diff-b.xlsx', (sheet) => {
    sheet.set('A1', 2);
    sheet.set('B1', 'same');
    sheet.set('C1', 9);
  });
  const out = run(['diff', a, b]);
  assert.match(out, /Sheet1!A1: 1 -> 2/);
  assert.match(out, /Sheet1!C1: \(only in b\) 9/);
  assert.doesNotMatch(out, /Sheet1!B1/);
});

test('styles: 書式コード・太字・色を表示する', () => {
  const path = makeWorkbookXlsx('styles.xlsx', (workbook) => {
    const sheet = workbook.addSheet('Sheet1');
    sheet.set('A1', 1234.5);
    sheet.setFormat('A1', '#,##0.00');
    sheet.setFont('A1', { bold: true, color: 'FF0000' });
    sheet.setFill('A1', { color: 'FFFF00' });
  });
  const out = run(['styles', path]);
  assert.match(out, /Sheet1!A1:/);
  assert.match(out, /format=#,##0\.00/);
  assert.match(out, /bold=true/);
  assert.match(out, /FF0000/);
});

test('eval --locale ja-JP は DOLLAR を ¥ にする', () => {
  assert.equal(run(['eval', '=DOLLAR(1234.5)', '--locale', 'ja-JP']).trim(), '¥1,234.50');
  assert.equal(run(['eval', '=DOLLAR(1234.5)', '--locale', 'en-US']).trim(), '$1,234.50');
});

test('eval --array: 配列を 2 次元 JSON で出力する', () => {
  assert.deepEqual(JSON.parse(run(['eval', '=SEQUENCE(2,3)', '--array'])), [
    [1, 2, 3],
    [4, 5, 6],
  ]);
});

test('eval --json: スカラーとエラーを JSON で出力する', () => {
  assert.equal(run(['eval', '=1+2', '--json']).trim(), '3');
  assert.deepEqual(JSON.parse(run(['eval', '=1/0', '--json'])), { error: '#DIV/0!' });
});

test('convert: xlsx から mhtml へ変換', () => {
  const path = makeXlsx('convert-mhtml.xlsx', (sheet) => {
    sheet.set('A1', 'hello');
  });
  const out = join(tmpDir, 'convert.mhtml');
  run(['convert', path, out]);
  const text = readFileSync(out, 'utf8');
  assert.match(text, /MIME-Version: 1\.0/);
  assert.match(text, /multipart\/related/);
  assert.match(text, /hello/);
});

test('deps --dirty: 変更セルに依存するセルだけを計算順で表示する', () => {
  const path = makeXlsx('deps-dirty.xlsx', (sheet) => {
    sheet.set('A1', 1);
    sheet.set('E1', 5);
    sheet.setFormula('B1', '=A1');
    sheet.setFormula('C1', '=B1');
    sheet.setFormula('D1', '=C1');
    sheet.setFormula('F1', '=E1');
  });
  const lines = run(['deps', path, '--dirty', 'A1']).trim().split(/\r?\n/);
  assert.deepEqual(lines, ['Sheet1!B1', 'Sheet1!C1', 'Sheet1!D1']);
  assert.deepEqual(JSON.parse(run(['deps', path, '--dirty', 'Sheet1!A1', '--json'])), [
    'Sheet1!B1',
    'Sheet1!C1',
    'Sheet1!D1',
  ]);
});

test('read --stream: ストリーミングで読んだセル数を表示する', () => {
  const path = makeXlsx('read-stream.xlsx', (sheet) => {
    sheet.set('A1', 1);
    sheet.set('B1', 'two');
    sheet.set('A2', true);
  });
  assert.equal(run(['read', path, '--stream']).trim(), 'streamed cells: 3');
  assert.deepEqual(JSON.parse(run(['read', path, '--stream', '--json'])), {
    cells: 3,
    stream: true,
  });
});

test('inspect: 値・数式・書式・フォント色をまとめて表示する', () => {
  const path = makeWorkbookXlsx('inspect.xlsx', (workbook) => {
    const sheet = workbook.addSheet('Sheet1');
    sheet.set('A1', 1234.5);
    sheet.setFormat('A1', '#,##0.00');
    sheet.setFont('A1', { bold: true, italic: true, color: 'FF0000' });
    sheet.setFill('A1', { color: 'FFFF00' });
    sheet.set('B1', 2);
    sheet.setFormula('C1', '=B1*2');
  });
  const out = run(['inspect', path, 'Sheet1', 'A1']);
  assert.match(out, /Sheet1!A1/);
  assert.match(out, /value: 1234\.5/);
  assert.match(out, /format: #,##0\.00/);
  assert.match(out, /bold: true/);
  assert.match(out, /italic: true/);
  assert.match(out, /fontColor: (?:FF)?FF0000/);
  assert.match(out, /fillColor: (?:FF)?FFFF00/);
  assert.match(run(['inspect', path, 'Sheet1', 'C1']), /formula: =B1\*2/);

  const json = JSON.parse(run(['inspect', path, 'Sheet1', 'A1', '--json'])) as Record<
    string,
    unknown
  >;
  assert.equal(json.value, 1234.5);
  assert.equal(json.bold, true);
  assert.match(String(json.fontColor), /FF0000$/);
});

test('--json: sheets / cells / deps / pivot / styles', () => {
  const path = makeWorkbookXlsx('json-commands.xlsx', (workbook) => {
    const sheet = workbook.addSheet('Data');
    sheet.set('A1', 'cat');
    sheet.set('B1', 'amount');
    sheet.set('A2', 'x');
    sheet.set('B2', 10);
    sheet.set('A3', 'x');
    sheet.set('B3', 5);
    sheet.set('A4', 'y');
    sheet.set('B4', 7);
    sheet.setFormula('C2', '=B2*2');
    sheet.setFormat('B2', '0.00');
    sheet.setFont('B2', { bold: true, color: '00FF00' });
  });

  assert.deepEqual(JSON.parse(run(['sheets', path, '--json'])), ['Data']);

  const cells = JSON.parse(run(['cells', path, '--json'])) as {
    sheet: string;
    ref: string;
    value: unknown;
    formula: string | null;
  }[];
  const b2 = cells.find((cell) => cell.ref === 'B2');
  assert.equal(b2?.sheet, 'Data');
  assert.equal(b2?.value, 10);
  assert.equal(cells.find((cell) => cell.ref === 'C2')?.formula, '=B2*2');

  const deps = JSON.parse(run(['deps', path, '--json'])) as {
    precedents: Record<string, string[]>;
    circular: string[][];
  };
  assert.deepEqual(deps.precedents['Data!C2'], ['Data!B2']);
  assert.deepEqual(deps.circular, []);

  const pivot = JSON.parse(
    run(['pivot', path, '--row', 'cat', '--value', 'amount', '--json']),
  ) as unknown[][];
  assert.deepEqual(pivot[0], ['cat', 'amount']);
  assert.deepEqual(
    pivot.slice(1).sort((a, b) => String(a[0]).localeCompare(String(b[0]))),
    [
      ['x', 15],
      ['y', 7],
    ],
  );

  const styles = JSON.parse(run(['styles', path, '--json'])) as {
    sheet: string;
    ref: string;
    format: string;
    bold: boolean;
    fontColor: string;
  }[];
  const styledB2 = styles.find((style) => style.ref === 'B2');
  assert.equal(styledB2?.format, '0.00');
  assert.equal(styledB2?.bold, true);
  assert.match(String(styledB2?.fontColor), /00FF00$/);
});

test('グローバル --locale はコマンドの先頭でも受け付ける', () => {
  assert.equal(run(['--locale', 'ja-JP', 'eval', '=DOLLAR(1234.5)']).trim(), '¥1,234.50');
  assert.equal(run(['--locale', 'en-US', 'eval', '=DOLLAR(1234.5)']).trim(), '$1,234.50');
});

test('--help は全コマンドを載せている', () => {
  const out = run(['--help']);
  for (const command of [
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
  ]) {
    assert.match(out, new RegExp(command), `${command} が --help にない`);
  }
});

test('functions: stdout が閉じても EPIPE で落ちない (終了コード 0)', async () => {
  assert.equal(await runWithClosedStdout(['functions']), 0);
});

test('--version / -v は package.json の version を表示する', () => {
  const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8')) as { version: string };
  assert.equal(run(['--version']).trim(), pkg.version);
  assert.equal(run(['-v']).trim(), pkg.version);
});

test('コマンド別ヘルプ: eval --help / convert --help', () => {
  const evalHelp = run(['eval', '--help']);
  assert.match(evalHelp, /Evaluate/);
  assert.match(evalHelp, /--array/);
  assert.doesNotMatch(evalHelp, /Excel-compatible calculation engine CLI/);

  const convertHelp = run(['convert', '--help']);
  assert.match(convertHelp, /convert/);
  assert.match(convertHelp, /Input:/);
});

test('未知のオプションは終了コード 1', () => {
  for (const args of [
    ['eval', '=1+2', '--foo'],
    ['functions', '--foo'],
  ]) {
    const { status, stderr } = runFail(args);
    assert.equal(status, 1, `${args.join(' ')} が失敗しない`);
    assert.match(stderr, /Unknown option: --foo/);
    assert.match(stderr, /^error: /);
  }
});

test('--json 未対応コマンドで --json を付けると終了コード 1', () => {
  for (const command of [
    'recalc',
    'functions',
    'convert',
    'encrypt',
    'decrypt',
    'sign',
    'verify',
    'diff',
    'whatif',
  ]) {
    const { status, stderr } = runFail([command, '--json']);
    assert.equal(status, 1, `${command} --json が失敗しない`);
    assert.match(stderr, /--json is not supported/, `${command} のメッセージが違う`);
    assert.match(stderr, /^error: /);
  }
});
