#!/usr/bin/env node
/**
 * xlcompat CLI のヘルプ完全性監査。
 *
 * bin/xlcompat.ts をテキストとして解析し、次を突き合わせる:
 *  - switch (command) の case (実装済みコマンド)
 *  - 各コマンドの parseArgs(argv, [...]) が許可するオプション
 *  - COMMAND_HELP のキー (コマンド別ヘルプ)
 *  - USAGE (全体ヘルプ) に書かれたコマンド名・オプション名
 *
 * さらに `node bin/xlcompat.ts <command> --help` を実際に実行し、
 * 終了コード 0 と出力が空でないことを確認する。
 *
 * 出力: "OK <command>" / "MISSING <command> <item>"、最後に
 * "commands: N, missing: M"。M が 0 でなければ exit 1。
 *
 * 実行: node scripts/help-audit.ts
 */

import { spawnSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const BIN = 'bin/xlcompat.ts';
const SOURCE_PATH = resolve(ROOT, BIN);

/** switch の case から得たコマンドと、そのハンドラー関数名。 */
interface CommandInfo {
  name: string;
  handler: string;
  options: string[];
}

interface RunResult {
  status: number | null;
  stdout: string;
  stderr: string;
}

interface Finding {
  command: string;
  item: string;
}

/** 対応する括弧までを返す (start は開き括弧の位置)。 */
function balanced(text: string, start: number): string {
  let depth = 0;
  for (let i = start; i < text.length; i++) {
    const ch = text[i];
    if (ch === '{') depth++;
    else if (ch === '}') {
      depth--;
      if (depth === 0) return text.slice(start + 1, i);
    }
  }
  return text.slice(start + 1);
}

const source = readFileSync(SOURCE_PATH, 'utf8');

// --- 1. switch (command) の case とハンドラー -------------------------------
const switchStart = source.indexOf('switch (command)');
const switchBody =
  switchStart < 0 ? '' : balanced(source, source.indexOf('{', switchStart));

const commands: CommandInfo[] = [];
for (const match of switchBody.matchAll(/case '([^']+)':\s*\n\s*([A-Za-z_$][\w$]*)\(rest\);/g)) {
  commands.push({ name: match[1] as string, handler: match[2] as string, options: [] });
}
commands.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));

// --- 2. 各ハンドラーの parseArgs が許可するオプション ------------------------
function handlerOptions(handler: string): string[] {
  const start = source.indexOf(`function ${handler}(`);
  if (start < 0) return [];
  const next = source.indexOf('\nfunction ', start + 1);
  const body = source.slice(start, next < 0 ? source.length : next);
  const options: string[] = [];
  for (const match of body.matchAll(/parseArgs\(argv,\s*\[([^\]]*)\]\)/g)) {
    for (const raw of (match[1] as string).split(',')) {
      const name = raw.trim().replace(/^['"]|['"]$/g, '');
      if (name !== '' && !options.includes(name)) options.push(name);
    }
  }
  return options;
}

for (const command of commands) command.options = handlerOptions(command.handler);

// --- 3. COMMAND_HELP のキーと本文 -------------------------------------------
const helpStart = source.indexOf('const COMMAND_HELP');
const helpBodyStart = helpStart < 0 ? -1 : source.indexOf('{', helpStart);
const helpBodyEnd = helpBodyStart < 0 ? -1 : source.indexOf('\n};', helpBodyStart);
// 末尾エントリも同じ形で拾えるよう、末尾に改行を補う。
const helpBody =
  helpBodyStart < 0 || helpBodyEnd < 0 ? '' : `${source.slice(helpBodyStart, helpBodyEnd)}\n`;

const commandHelp = new Map<string, string>();
for (const match of helpBody.matchAll(/^  ([A-Za-z][\w-]*): `([\s\S]*?)`,\n/gm)) {
  commandHelp.set(match[1] as string, match[2] as string);
}
const commandHelpKeys = [...commandHelp.keys()];

// --- 4. USAGE (全体ヘルプ) ---------------------------------------------------
const usageMarker = 'const USAGE = `';
const usageStart = source.indexOf(usageMarker);
const usageEnd = usageStart < 0 ? -1 : source.indexOf('`;', usageStart + usageMarker.length);
const usage =
  usageStart < 0 || usageEnd < 0 ? '' : source.slice(usageStart + usageMarker.length, usageEnd);

const usageCommands = new Set<string>();
for (const match of usage.matchAll(/^  xlcompat ([a-z][\w-]*)/gm)) {
  usageCommands.add(match[1] as string);
}
const usageOptions = new Set<string>();
for (const match of usage.matchAll(/--[a-z][a-z0-9-]*/g)) {
  usageOptions.add(match[0] as string);
}

// --- 5. 検証 ----------------------------------------------------------------
const findings: Finding[] = [];
const seen = new Set<string>();

function addFinding(command: string, item: string): void {
  const key = `${command}\u0000${item}`;
  if (seen.has(key)) return;
  seen.add(key);
  findings.push({ command, item });
}

const commandNames = commands.map((command) => command.name);
const implemented = new Set(commandNames);

// 5-1. 実装済みコマンドが全体ヘルプ・コマンド別ヘルプを持つか
for (const command of commands) {
  if (!usageCommands.has(command.name)) addFinding(command.name, 'global --help entry');
  if (!commandHelp.has(command.name)) addFinding(command.name, 'COMMAND_HELP entry');
}

// 5-2. 許可オプションがコマンド別ヘルプに載っているか
const GLOBAL_OPTIONS = new Set(['locale', 'help']);
for (const command of commands) {
  const help = commandHelp.get(command.name) ?? '';
  for (const option of command.options) {
    if (!help.includes(`--${option}`)) addFinding(command.name, `--${option} in command help`);
  }
  // 逆方向: ヘルプにだけ載っていて実装されていないオプション
  for (const match of help.matchAll(/--[a-z][a-z0-9-]*/g)) {
    const option = (match[0] as string).slice(2);
    if (!command.options.includes(option) && !GLOBAL_OPTIONS.has(option)) {
      addFinding(command.name, `--${option} (help only, not implemented)`);
    }
  }
}

// 5-3. ヘルプにだけ載っていて実装されていないコマンド
for (const name of [...usageCommands, ...commandHelpKeys]) {
  if (!implemented.has(name)) addFinding(name, 'implementation (help only)');
}

// 5-4. グローバル要素が全体ヘルプで説明されているか
for (const element of ['--help', '--version', '--json', '--locale']) {
  if (!usageOptions.has(element)) addFinding('global', `${element} description`);
}

// 5-5. 実際に --help を実行して終了コード 0・非空出力を確認
function runHelp(args: string[]): RunResult {
  const result = spawnSync('node', [BIN, ...args], {
    cwd: ROOT,
    encoding: 'utf8',
    timeout: 120_000,
  });
  return {
    status: result.status,
    stdout: result.stdout ?? '',
    stderr: result.stderr ?? '',
  };
}

const globalHelp = runHelp(['--help']);
if (globalHelp.status !== 0) addFinding('global', `--help exited with ${globalHelp.status}`);
if (globalHelp.stdout.trim() === '') addFinding('global', '--help printed no output');

for (const command of commands) {
  const result = runHelp([command.name, '--help']);
  if (result.status !== 0) addFinding(command.name, `--help exited with ${result.status}`);
  if (result.stdout.trim() === '') addFinding(command.name, '--help printed no output');
}

// --- 6. 出力 ----------------------------------------------------------------
for (const name of commandNames) {
  const items = findings.filter((finding) => finding.command === name);
  if (items.length === 0) {
    process.stdout.write(`OK ${name}\n`);
  } else {
    for (const finding of items) process.stdout.write(`MISSING ${name} ${finding.item}\n`);
  }
}
for (const finding of findings) {
  if (!implemented.has(finding.command)) {
    process.stdout.write(`MISSING ${finding.command} ${finding.item}\n`);
  }
}

process.stdout.write(`commands: ${commandNames.length}, missing: ${findings.length}\n`);
if (findings.length > 0) process.exitCode = 1;
