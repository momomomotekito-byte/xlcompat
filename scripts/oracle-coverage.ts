/**
 * 各関数が「Excel オラクル」のデータセットで使われているかを調べる。
 *
 *   node scripts/oracle-coverage.ts
 */
import { readdirSync, readFileSync } from 'node:fs';
import { FUNCTIONS } from '../src/index.ts';

const parts: string[] = [];
for (const f of readdirSync('oracle')) {
  if (!f.startsWith('results') || !f.endsWith('.json')) continue;
  parts.push(readFileSync(`oracle/${f}`, 'utf8'));
}
const corpus = parts.join('\n').toUpperCase();

const uncovered: string[] = [];
for (const name of [...FUNCTIONS.keys()].sort()) {
  if (!corpus.includes(name.toUpperCase())) uncovered.push(name);
}

console.log(`functions: ${FUNCTIONS.size}`);
console.log(`not in oracle: ${uncovered.length}`);
console.log(uncovered.join(' '));
