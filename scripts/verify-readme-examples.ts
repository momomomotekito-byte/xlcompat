/**
 * Verify that every code example in README.md actually runs.
 *
 *   node scripts/verify-readme-examples.ts
 *
 * TypeScript fences are executed in a temporary directory. Blocks after the
 * shared prelude get the prelude inserted in front of them. Bash fences that
 * invoke the CLI are executed against dummy workbooks created in the same
 * temporary directory.
 *
 * The exported verifyReadmeExamples() is reused by test/readme-examples.test.ts.
 */
import { spawnSync } from 'node:child_process';
import { generateKeyPairSync } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import * as xl from '../src/index.ts';

const scriptDir = dirname(fileURLToPath(import.meta.url));
const projectRoot = resolve(scriptDir, '..');

export interface VerifyResult {
  /** TypeScript blocks, excluding skipped ones. */
  blocks: number;
  pass: number;
  fail: number;
  skip: number;
  /** CLI commands checked. */
  cli: number;
  cliPass: number;
  cliFail: number;
  failures: string[];
  log: string[];
}

interface Fence {
  lang: string;
  code: string;
  line: number;
  offset: number;
}

interface TsBlock extends Fence {
  seq: number;
}

const FENCE_RE = /```([^\n`]*)\n([\s\S]*?)```/g;

function extractFences(readme: string): Fence[] {
  const fences: Fence[] = [];
  for (const match of readme.matchAll(FENCE_RE)) {
    const offset = match.index ?? 0;
    fences.push({
      lang: (match[1] ?? '').trim().toLowerCase(),
      code: match[2] ?? '',
      line: readme.slice(0, offset).split('\n').length,
      offset,
    });
  }
  return fences;
}

/** Split top-level import declarations away from the executable body. */
function splitImports(code: string): { imports: string[]; body: string } {
  const importRe = /^[ \t]*import\b[\s\S]*?from[ \t]*['"][^'"]+['"];?[ \t]*$/gm;
  const imports: string[] = [];
  for (const match of code.matchAll(importRe)) imports.push(match[0].trim());
  return { imports, body: code.replace(importRe, '') };
}

/** Drop comments and blank lines to decide whether a block has runtime code. */
function hasRuntimeCode(code: string): boolean {
  return code
    .replace(/\/\*[\s\S]*?\*\//g, '')
    .split('\n')
    .map((line) => line.replace(/\/\/.*$/, '').trim())
    .filter((line) => line.length > 0).length > 0;
}

function shellSplit(command: string): string[] {
  const args: string[] = [];
  const re = /"([^"]*)"|'([^']*)'|(\S+)/g;
  for (const match of command.matchAll(re)) {
    args.push(match[1] ?? match[2] ?? match[3] ?? '');
  }
  return args;
}

function makeFixtures(dir: string): void {
  const workbook = new xl.Workbook();
  const sheet = workbook.addSheet('Sheet1');
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.setFormula('A3', '=A1+A2');
  sheet.setFormula('B2', '=A3+1');
  sheet.setFormula('B5', '=A3*2');
  sheet.setFormat('A1', '0.00');
  const data = workbook.addSheet('Data');
  data.set('A1', 'Region');
  data.set('B1', 'Amount');
  data.set('A2', 'East');
  data.set('B2', 100);

  xl.writeXlsx(workbook, join(dir, 'book.xlsx'));
  xl.writeXls(workbook, join(dir, 'book.xls'));
  xl.writeXlsb(workbook, join(dir, 'book.xlsb'));
  xl.writeOds(workbook, join(dir, 'book.ods'));
  xl.writeXlsx(workbook, join(dir, 'in.xlsx'));
  xl.writeXlsx(workbook, join(dir, 'big.xlsx'));

  const csv = 'a,b\n1,2\n';
  writeFileSync(join(dir, 'data.csv'), csv, 'utf8');
  writeFileSync(join(dir, 'in.csv'), csv, 'utf8');

  for (const name of ['a.xlsx', 'b.xlsx']) {
    const wb = new xl.Workbook();
    const sh = wb.addSheet('Sheet1');
    sh.set('A1', name === 'a.xlsx' ? 1 : 2);
    sh.set('B1', 10);
    xl.writeXlsx(wb, join(dir, name));
  }

  const sales = new xl.Workbook();
  const salesSheet = sales.addSheet('Sheet1');
  salesSheet.set('A1', 'Region');
  salesSheet.set('B1', 'Product');
  salesSheet.set('C1', 'Amount');
  salesSheet.set('A2', 'East');
  salesSheet.set('B2', 'Apple');
  salesSheet.set('C2', 100);
  salesSheet.set('A3', 'West');
  salesSheet.set('B3', 'Banana');
  salesSheet.set('C3', 200);
  salesSheet.set('A4', 'East');
  salesSheet.set('B4', 'Cherry');
  salesSheet.set('C4', 50);
  xl.writeXlsx(sales, join(dir, 'sales.xlsx'));

  const model = new xl.Workbook();
  const modelSheet = model.addSheet('Sheet1');
  modelSheet.set('A1', 1);
  modelSheet.set('A2', 2);
  modelSheet.setFormula('B2', '=A1+A2');
  xl.writeXlsx(model, join(dir, 'model.xlsx'));

  writeFileSync(
    join(dir, 'spec.json'),
    JSON.stringify({ sheets: [{ name: 'Sheet1', cells: { A1: { value: 1 }, A2: { value: 2 } } }] }),
    'utf8',
  );

  const pivotXml =
    '<pivotTableDefinition name="Pivot1" dataCaption="Values"><pivotFields count="2">' +
    '<pivotField axis="axisRow" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>' +
    '<rowFields count="1"><field x="0"/></rowFields><dataFields count="1">' +
    '<dataField name="Sum of Amount" fld="1" subtotal="sum"/></dataFields></pivotTableDefinition>';
  writeFileSync(join(dir, 'pivotTable.xml'), pivotXml, 'utf8');

  const chartXml = xl.renderChart({
    type: 'column',
    title: 'T',
    series: [{ nameRef: 'Sheet1!$B$1', categoryRef: 'Sheet1!$A$2:$A$3', valueRef: 'Sheet1!$B$2:$B$3' }],
  });
  writeFileSync(join(dir, 'chart1.xml'), chartXml, 'utf8');

  const { privateKey, publicKey } = generateKeyPairSync('rsa', {
    modulusLength: 2048,
    privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
    publicKeyEncoding: { type: 'spki', format: 'pem' },
  });
  writeFileSync(join(dir, 'private.pem'), privateKey, 'utf8');
  writeFileSync(join(dir, 'public.pem'), publicKey, 'utf8');
  writeFileSync(
    join(dir, 'cert.pem'),
    '-----BEGIN CERTIFICATE-----\nMIIB\n-----END CERTIFICATE-----\n',
    'utf8',
  );

  // Pre-encrypted workbook used by the decrypt example.
  const encrypted = xl.encryptXlsx(readFileSync(join(dir, 'in.xlsx')), 'secret');
  writeFileSync(join(dir, 'secret.xlsx'), encrypted);
}

interface RunOutcome {
  ok: boolean;
  output: string;
}

function runCli(dir: string, binPath: string, line: string): RunOutcome {
  const redirect = line.match(/\s*>\s*(\S+)\s*$/);
  const command = redirect ? line.slice(0, redirect.index) : line;
  const args = shellSplit(command.trim());
  const result = spawnSync(process.execPath, [binPath, ...args], {
    cwd: dir,
    encoding: 'utf8',
    timeout: 120_000,
  });
  if (result.status === 0 && redirect) {
    writeFileSync(join(dir, redirect[1] ?? 'out.txt'), result.stdout ?? '', 'utf8');
  }
  const output = `${result.stdout ?? ''}${result.stderr ?? ''}`.trim();
  return { ok: result.status === 0, output };
}

export function verifyReadmeExamples(options: { keepTemp?: boolean } = {}): VerifyResult {
  const readmePath = join(projectRoot, 'README.md');
  const readme = readFileSync(readmePath, 'utf8');
  const srcUrl = pathToFileURL(join(projectRoot, 'src', 'index.ts')).href;
  const runtimeNames = Object.keys(xl);
  const fences = extractFences(readme);

  const tsBlocks: TsBlock[] = [];
  for (const fence of fences) {
    if (fence.lang === 'ts' || fence.lang === 'typescript') {
      tsBlocks.push({ ...fence, seq: tsBlocks.length + 1 });
    }
  }

  const preludeMarker = readme.indexOf('The examples assume this prelude');
  const prelude = tsBlocks.find(
    (block) => block.offset > preludeMarker && block.code.includes('const s = new Sheet'),
  );
  const preludeParts = prelude ? splitImports(prelude.code) : { imports: [], body: '' };

  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-readme-'));
  const result: VerifyResult = {
    blocks: 0,
    pass: 0,
    fail: 0,
    skip: 0,
    cli: 0,
    cliPass: 0,
    cliFail: 0,
    failures: [],
    log: [],
  };

  try {
    writeFileSync(join(dir, 'package.json'), JSON.stringify({ type: 'module' }), 'utf8');
    makeFixtures(dir);

    for (const block of tsBlocks) {
      const label = `block #${block.seq} (line ${block.line})`;
      if (block === prelude) {
        result.skip++;
        result.log.push(`SKIP ${label}: shared prelude, not executed on its own`);
        continue;
      }

      const { imports, body } = splitImports(block.code);
      if (!hasRuntimeCode(body)) {
        result.skip++;
        result.log.push(`SKIP ${label}: imports/declarations only, no runtime code`);
        continue;
      }

      const keptImports = imports.filter((stmt) => !/from ['"]xlcompat['"]/.test(stmt));
      const preludeBody = block.offset > preludeMarker ? preludeParts.body : '';
      const header = [
        ...keptImports,
        `import * as __xl from '${srcUrl}';`,
        `const { ${runtimeNames.join(', ')} } = __xl;`,
      ].join('\n');
      const wrapped = [
        '(async () => {',
        body,
        '})().catch((error) => { console.error(error); process.exit(1); });',
      ].join('\n');

      const file = join(dir, `block-${block.seq}.ts`);
      writeFileSync(file, `${header}\n\n${preludeBody}\n\n${wrapped}\n`, 'utf8');

      const run = spawnSync(process.execPath, [file], {
        cwd: dir,
        encoding: 'utf8',
        timeout: 120_000,
      });
      result.blocks++;
      if (run.status === 0) {
        result.pass++;
        result.log.push(`PASS ${label}`);
      } else {
        result.fail++;
        const error = `${run.stderr ?? ''}${run.stdout ?? ''}`.trim().split('\n').slice(0, 6).join(' | ');
        result.failures.push(`block #${block.seq}: ${error}`);
        result.log.push(`FAIL ${label}: ${error}`);
      }
    }

    // CLI examples.
    const binPath = join(projectRoot, 'bin', 'xlcompat.ts');
    for (const fence of fences) {
      if (fence.lang !== 'bash' && fence.lang !== 'sh' && fence.lang !== 'shell') continue;
      for (const rawLine of fence.code.split(/\r?\n/)) {
        const line = rawLine.trim();
        if (!line || line.startsWith('#')) continue;
        if (!(line.startsWith('xlcompat ') || line.startsWith('node bin/xlcompat.ts'))) continue;
        if (/[<>[\]|]/.test(line.replace(/"[^"]*"/g, '').replace(/>\s*\S+$/, ''))) {
          // Invocation placeholders such as `xlcompat [--locale ...] <command>`.
          if (!line.includes(' > ')) {
            result.log.push(`SKIP CLI (line ${fence.line}): ${line}`);
            continue;
          }
        }
        const command = line.startsWith('node bin/xlcompat.ts')
          ? line.slice('node bin/xlcompat.ts'.length).trim()
          : line.slice('xlcompat'.length).trim();
        if (!command || command.includes('[--locale')) {
          result.log.push(`SKIP CLI (line ${fence.line}): ${line}`);
          continue;
        }
        result.cli++;
        const outcome = runCli(dir, binPath, command);
        if (outcome.ok) {
          result.cliPass++;
          result.log.push(`PASS CLI: ${line}`);
        } else {
          result.cliFail++;
          const error = outcome.output.split('\n').slice(0, 4).join(' | ');
          result.failures.push(`cli: ${line}: ${error}`);
          result.log.push(`FAIL CLI: ${line}: ${error}`);
        }
      }
    }
  } finally {
    if (!options.keepTemp) rmSync(dir, { recursive: true, force: true });
  }

  return result;
}

const isMain =
  process.argv[1] !== undefined && resolve(process.argv[1]) === fileURLToPath(import.meta.url);

if (isMain) {
  const result = verifyReadmeExamples();
  for (const line of result.log) console.log(line);
  console.log(
    `blocks: ${result.blocks}, pass: ${result.pass}, fail: ${result.fail}, skip: ${result.skip}`,
  );
  console.log(`cli: ${result.cli}, pass: ${result.cliPass}, fail: ${result.cliFail}`);
  process.exitCode = result.fail === 0 && result.cliFail === 0 ? 0 : 1;
}
