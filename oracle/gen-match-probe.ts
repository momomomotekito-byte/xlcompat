/**
 * MATCH の挙動を解明するためのプローブケースを生成する。
 *   node oracle/gen-match-probe.ts --out oracle/cases.match.json
 */
import { writeFileSync } from 'node:fs';

interface Case {
  cells: Record<string, number | string | boolean>;
  formula: string;
}

const patterns: (number | string | boolean | null)[][] = [
  [1, 2, 3],
  [3, 2, 1],
  [1, 'y', 3],
  ['y', 2, 3],
  [null, 2, 3],
  [1, null, 3],
  [1, 2, null],
  [true, 2, 3],
  [1, true, 3],
  [null, null, null],
  ['a', 'b', 'c'],
  [2, 1, 3],
];

const lookups: { expr: string; cell: number | string | boolean | null }[] = [
  { expr: '2.5', cell: null },
  { expr: '0', cell: null },
  { expr: '"y"', cell: null },
  { expr: 'TRUE', cell: null },
  { expr: 'B1', cell: null }, // 未設定の空セル
  { expr: '""', cell: null },
];

const cases: Case[] = [];
const refs = ['A1', 'A2', 'A3'];

for (const pattern of patterns) {
  for (const lookup of lookups) {
    for (const type of [1, 0, -1]) {
      const cells: Record<string, number | string | boolean> = {};
      pattern.forEach((v, i) => {
        if (v !== null) cells[refs[i]!] = v;
      });
      cases.push({
        cells,
        formula: `=MATCH(${lookup.expr},A1:A3,${type})`,
      });
    }
  }
}

// VLOOKUP 近似一致のプローブ
const tables: (number | string | boolean | null)[][] = [
  [1, 10], [3, 30], [2, 20],
  [1, 10], [null, 20], [3, 30],
  [null, 10], [2, 20], [3, 30],
  ['a', 1], [2, 2], [3, 3],
];
// 3 行ずつ区切って A1:B3 に置く
for (let t = 0; t < tables.length; t += 3) {
  const block = tables.slice(t, t + 3);
  for (const x of ['2.5', '0', '"a"', 'TRUE', '""']) {
    const cells: Record<string, number | string | boolean> = {};
    block.forEach((row, r) => {
      const [k, v] = row;
      if (k !== null && k !== undefined) cells[`A${r + 1}`] = k;
      if (v !== null && v !== undefined) cells[`B${r + 1}`] = v;
    });
    cases.push({ cells, formula: `=VLOOKUP(${x},A1:B3,2,TRUE)` });
  }
}

const out = JSON.stringify(cases, null, 2);
const idx = process.argv.indexOf('--out');
if (idx >= 0) {
  writeFileSync(process.argv[idx + 1]!, out, 'utf8');
  console.error(`Wrote ${cases.length} probe cases`);
} else {
  console.log(out);
}
