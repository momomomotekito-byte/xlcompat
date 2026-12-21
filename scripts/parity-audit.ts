/**
 * API <-> CLI パリティ監査。
 *
 * 1. `src/index.ts` の実行時 export を列挙する。
 * 2. `bin/xlcompat.ts` をテキストとして読み、コマンド名とオプション名を抽出する。
 * 3. マッピング表に沿って API 機能が CLI から到達可能かを判定する。
 * 4. `COVERED <feature> -> <cli>` / `GAP <feature>` を出力し、
 *    最後に `covered: N, gaps: M` を出して GAP があれば終了コード 1。
 *
 * このスクリプトは bin を読むだけで書き換えない。
 */

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import * as xl from '../src/index.ts';

const scriptDir = dirname(fileURLToPath(import.meta.url));
const projectRoot = join(scriptDir, '..');
const binPath = join(projectRoot, 'bin', 'xlcompat.ts');
const binSource = readFileSync(binPath, 'utf8');

/** src/index.ts が実行時に公開している名前。 */
const apiExports: ReadonlySet<string> = new Set(Object.keys(xl));

interface CliSurface {
  commands: ReadonlySet<string>;
  options: ReadonlySet<string>;
  source: string;
}

/** main() の switch (command) からコマンド名を抽出する。 */
function extractCommands(source: string): Set<string> {
  const commands = new Set<string>();
  const start = source.indexOf('switch (command)');
  if (start < 0) throw new Error('bin/xlcompat.ts: switch (command) が見つかりません');
  const rest = source.slice(start);
  const end = rest.indexOf('default:');
  const block = end < 0 ? rest : rest.slice(0, end);
  for (const match of block.matchAll(/case\s+'([^']+)'\s*:/g)) {
    const name = match[1];
    if (name !== undefined) commands.add(name);
  }
  return commands;
}

/** opt(args, 'name') / hasOpt(args, 'name') / parseArgs(argv, ['name']) / argv.includes('--name') からオプション名を抽出する。 */
function extractOptions(source: string): Set<string> {
  const options = new Set<string>();
  for (const match of source.matchAll(/\b(?:opt|optAll|hasOpt)\(\s*args\s*,\s*'([^']+)'/g)) {
    const name = match[1];
    if (name !== undefined) options.add(name);
  }
  // parseArgs(argv, ['json', 'stream', ...])
  for (const match of source.matchAll(/parseArgs\(\s*argv\s*,\s*\[([^\]]*)\]/g)) {
    for (const opt of match[1]!.matchAll(/'([^']+)'/g)) {
      const name = opt[1];
      if (name !== undefined) options.add(name);
    }
  }
  for (const match of source.matchAll(/argv\.includes\(\s*'--([^']+)'\s*\)/g)) {
    const name = match[1];
    if (name !== undefined) options.add(name);
  }
  return options;
}

const surface: CliSurface = {
  commands: extractCommands(binSource),
  options: extractOptions(binSource),
  source: binSource,
};

interface Feature {
  name: string;
  api: string[];
  /** 到達経路の候補。どれか 1 つ満たせば COVERED。 */
  routes: string[];
}

const features: Feature[] = [];

/** 同じ feature は 1 行に統合し、到達経路を足し合わせる。 */
function add(feature: string, api: string[], routes: string[]): void {
  const existing = features.find((f) => f.name === feature);
  if (existing === undefined) {
    features.push({ name: feature, api: [...api], routes: [...routes] });
    return;
  }
  for (const name of api) if (!existing.api.includes(name)) existing.api.push(name);
  for (const route of routes) if (!existing.routes.includes(route)) existing.routes.push(route);
}

// --- マッピング表 (仕様どおり) ---

// 読み込み系 -> どの入力コマンドからでも読める
add('readXlsx', ['readXlsx'], ['convert', 'recalc', 'cells', 'sheets']);
add('readOds', ['readOds'], ['convert', 'recalc', 'cells', 'sheets']);
add('readXlsb', ['readXlsb'], ['convert', 'recalc', 'cells', 'sheets']);
add('readXls', ['readXls'], ['convert', 'recalc', 'cells', 'sheets']);

// 書き込み系 -> convert か recalc --out
add('writeXlsx', ['writeXlsx'], ['convert', 'recalc --out']);
add('writeOds', ['writeOds'], ['convert', 'recalc --out']);
add('writeXlsb', ['writeXlsb'], ['convert', 'recalc --out']);
add('writeXls', ['writeXls'], ['convert', 'recalc --out']);

add('recalc', ['recalc'], ['recalc']);
add('recalcWorkbook', ['recalcWorkbook'], ['recalc']);
add('evaluate', ['evaluate'], ['eval']);
add('recalc', ['recalc'], ['eval']);

add('FUNCTIONS', ['FUNCTIONS'], ['functions']);
add('buildDependencyGraph', ['buildDependencyGraph'], ['deps']);
add('findCircularReferences', ['findCircularReferences'], ['deps']);
add('planRecalc', ['planRecalc'], ['deps --dirty']);
add('dirtyCells', ['dirtyCells'], ['deps --dirty']);
add('computePivot', ['computePivot'], ['pivot']);
add('whatIf', ['whatIf'], ['whatif']);
add('encryptXlsx', ['encryptXlsx'], ['encrypt']);
add('decryptXlsx', ['decryptXlsx'], ['decrypt']);
add('signXlsx', ['signXlsx'], ['sign']);
add('verifyXlsxSignature', ['verifyXlsxSignature'], ['verify']);

add('toHtml', ['toHtml'], ['convert']);
add('toJson', ['toJson'], ['convert']);
add('toMarkdown', ['toMarkdown'], ['convert']);
add('toTsv', ['toTsv'], ['convert']);
add('toSpreadsheetML', ['toSpreadsheetML'], ['convert']);
add('toMhtml', ['toMhtml'], ['convert']);
add('sheetToPdf', ['sheetToPdf'], ['convert']);
add('sheetToPdfJa', ['sheetToPdfJa'], ['convert']);
add('sheetToXps', ['sheetToXps'], ['convert']);

add('readStyles', ['readStyles'], ['styles']);
add('readStyledXlsx', ['readStyledXlsx'], ['styles']);
add('readXlsxStream', ['readXlsxStream'], ['read --stream']);
add('parseCsv', ['parseCsv'], ['convert text:csv']);
add('toCsv', ['toCsv'], ['convert text:csv']);

// 低レベル API は chart / pivot コマンドのサブコマンドから使える
add('parseChart', ['parseChart'], ['chart']);
add('renderChart', ['renderChart'], ['chart']);
add('parsePivotTable', ['parsePivotTable'], ['pivot']);

add('setLocale', ['setLocale'], ['--locale']);
add('getLocale', ['getLocale'], ['--locale']);

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** 1 つの到達経路 ("deps --dirty" など) が現在の CLI で満たせるか。 */
function routeExists(route: string, cli: CliSurface): boolean {
  for (const token of route.split(/\s+/)) {
    if (token.startsWith('--')) {
      if (!cli.options.has(token.slice(2))) return false;
    } else if (token.startsWith('text:')) {
      const word = token.slice('text:'.length);
      if (!new RegExp(`\\b${escapeRegExp(word)}\\b`).test(cli.source)) return false;
    } else if (!cli.commands.has(token)) {
      return false;
    }
  }
  return true;
}

/** feature が CLI から到達可能か (API が export されていることも前提)。 */
function isCovered(feature: Feature, cli: CliSurface): boolean {
  if (!feature.api.every((name) => apiExports.has(name))) return false;
  return feature.routes.some((route) => routeExists(route, cli));
}

/** 表示用ラベル ("convert text:csv" -> "convert csv")。 */
function routeLabel(route: string): string {
  return route
    .split(/\s+/)
    .map((token) => (token.startsWith('text:') ? token.slice('text:'.length) : token))
    .join(' ');
}

let covered = 0;
let gaps = 0;

for (const feature of features) {
  if (isCovered(feature, surface)) {
    covered++;
    process.stdout.write(`COVERED ${feature.name} -> ${feature.routes.map(routeLabel).join(' / ')}\n`);
  } else {
    gaps++;
    process.stdout.write(`GAP ${feature.name}\n`);
  }
}

process.stdout.write(`covered: ${covered}, gaps: ${gaps}\n`);
if (gaps > 0) process.exitCode = 1;
