/**
 * すべての Markdown に書かれた数値が実測値と一致するかを検証する。
 *
 *   node scripts/md-number-audit.ts
 */
import { readFileSync, readdirSync, statSync } from 'node:fs';
import { join } from 'node:path';
import * as xl from '../src/index.ts';

const EXPECTED = {
  functions: xl.FUNCTIONS.size,
  tests: 1276,
};

function walk(dir: string, out: string[]): void {
  for (const name of readdirSync(dir)) {
    if (name === 'node_modules' || name === '.git' || name === 'target' || name === 'bin' || name === 'obj') continue;
    const p = join(dir, name);
    const st = statSync(p);
    if (st.isDirectory()) walk(p, out);
    else if (name.endsWith('.md')) out.push(p);
  }
}

const files: string[] = [];
walk('.', files);

const problems: string[] = [];
for (const file of files) {
  const lines = readFileSync(file, 'utf8').split('\n');
  lines.forEach((line, idx) => {
    const where = `${file}:${idx + 1}`;
    // 「N functions missing」「Excel 365 functions」「過去の README を引用した監査資料」は対象外
    if (/missing|Excel 365|README\.md:\d|→|->|expected/i.test(line)) return;
    // 同一行に正しい値も併記されている履歴行は対象外
    if (line.includes(String(EXPECTED.functions)) || line.includes(String(EXPECTED.tests))) return;
    for (const m of line.matchAll(/(?<![\d.])(\d[\d,]*)\s+functions\b/gi)) {
      const n = Number(m[1]!.replace(/,/g, ''));
      if (n !== EXPECTED.functions) problems.push(`${where}  functions=${n} (expected ${EXPECTED.functions}): ${line.trim()}`);
    }
    for (const m of line.matchAll(/(\d[\d,]*)\s+tests\b/gi)) {
      const n = Number(m[1]!.replace(/,/g, ''));
      if (n !== EXPECTED.tests) problems.push(`${where}  tests=${n} (expected ${EXPECTED.tests}): ${line.trim()}`);
    }
  });
}

console.log(`md files: ${files.length}`);
console.log(`expected: ${EXPECTED.functions} functions, ${EXPECTED.tests} tests`);
console.log(`problems: ${problems.length}`);
for (const p of problems) console.log('  ' + p);
if (problems.length) process.exitCode = 1;
