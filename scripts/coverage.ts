/**
 * 各関数がテストまたはオラクルで使われているかを調べる。
 *
 *   node scripts/coverage.ts
 */
import { readdirSync, readFileSync } from 'node:fs';
import { FUNCTIONS } from '../src/index.ts';

const sources: string[] = [];
for (const dir of ['test', 'oracle']) {
  for (const f of readdirSync(dir)) {
    if (!f.endsWith('.ts') && !f.endsWith('.json') && !f.endsWith('.ps1')) continue;
    if (f.startsWith('analyze') || f.startsWith('bruteforce') || f.startsWith('search-hypotheses') || f.startsWith('verify')) continue;
    sources.push(readFileSync(`${dir}/${f}`, 'utf8'));
  }
}
const corpus = sources.join('\n').toUpperCase();

const uncovered: string[] = [];
for (const name of [...FUNCTIONS.keys()].sort()) {
  if (!corpus.includes(name.toUpperCase())) uncovered.push(name);
}

console.log(`functions: ${FUNCTIONS.size}`);
console.log(`uncovered: ${uncovered.length}`);
console.log(uncovered.join(' '));
