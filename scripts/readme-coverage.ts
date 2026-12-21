/**
 * README.md がすべての公開 API と CLI コマンドを説明しているかを検証する。
 *
 *   node scripts/readme-coverage.ts
 */
import { readFileSync } from 'node:fs';
import * as xl from '../src/index.ts';

const readme = readFileSync('README.md', 'utf8');

const exports = Object.keys(xl).sort();
const missingExports = exports.filter((name) => !readme.includes(name));

// CLI コマンド (bin/xlcompat.ts の switch の case と突き合わせ)
const bin = readFileSync('bin/xlcompat.ts', 'utf8');
const commands = new Set<string>();
for (const m of bin.matchAll(/case '([a-z]+)':/g)) commands.add(m[1]!);
const missingCommands = [...commands].sort().filter((c) => !readme.includes(c));

console.log(`exports: ${exports.length}, missing in README: ${missingExports.length}`);
if (missingExports.length) console.log('  ' + missingExports.join(' '));
console.log(`cli commands: ${commands.size}, missing in README: ${missingCommands.length}`);
if (missingCommands.length) console.log('  ' + missingCommands.join(' '));

const japanese = readme.match(/[\u3040-\u30FF\u4E00-\u9FFF]/g);
console.log(`japanese chars in README: ${japanese ? japanese.length : 0}`);
console.log(`README lines: ${readme.split('\n').length}`);

if (missingExports.length || missingCommands.length || japanese) process.exitCode = 1;
