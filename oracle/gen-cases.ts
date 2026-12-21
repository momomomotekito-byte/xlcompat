/**
 * ランダムな数式ケースを生成する。
 * シード固定で再現可能。
 *
 *   node oracle/gen-cases.ts [count] [seed] > oracle/cases.generated.json
 */

import { writeFileSync } from 'node:fs';
import { parseFormula } from '../src/index.ts';

function mulberry32(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a |= 0;
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const count = Number(process.argv[2] ?? 300);
const seed = Number(process.argv[3] ?? 42);
const rng = mulberry32(seed);

const pick = <T>(arr: readonly T[]): T => arr[Math.floor(rng() * arr.length)]!;

const NUMBERS = ['0', '1', '-1', '2', '2.5', '-2.5', '0.1', '0.2', '10', '3', '1234.5', '0.5'];
const STRINGS = ['"abc"', '"1"', '"2"', '""', '"a b"', '"TRUE"'];
const BOOLS = ['TRUE', 'FALSE'];
const REFS = ['A1', 'A2', 'A3', 'B1', 'B2', 'B3'];
const BINOPS = ['+', '-', '*', '/', '^', '&', '=', '<>', '<', '>', '<=', '>='];

function atom(): string {
  const r = rng();
  if (r < 0.35) return pick(NUMBERS);
  if (r < 0.5) return pick(STRINGS);
  if (r < 0.6) return pick(BOOLS);
  return pick(REFS);
}

const FN_ARITY: Record<string, number> = {
  SUM: 2, AVERAGE: 2, MIN: 2, MAX: 2, ABS: 1, INT: 1, SQRT: 1,
  ROUND: 2, MOD: 2, POWER: 2, IF: 3, AND: 2, OR: 2,
  LEN: 1, LEFT: 2, MID: 3, UPPER: 1, TRIM: 1, CONCATENATE: 2,
};

function expr(depth: number): string {
  if (depth <= 0) return atom();
  const r = rng();
  if (r < 0.45) return `${expr(depth - 1)} ${pick(BINOPS)} ${expr(depth - 1)}`;
  if (r < 0.55) return `(${expr(depth - 1)})`;
  if (r < 0.62) return `-${expr(depth - 1)}`;
  if (r < 0.68) return `${expr(depth - 1)}%`;

  // 特殊形式 (関数・範囲引数を含むもの)
  const specials: ((d: number) => string)[] = [
    () => `VLOOKUP(${atom()},A1:B3,${1 + Math.floor(rng() * 3)},${pick(['TRUE', 'FALSE'])})`,
    () => `INDEX(B1:B3,${1 + Math.floor(rng() * 3)})`,
    () => `MATCH(${atom()},A1:A3,${pick(['0', '1', '-1'])})`,
    (d) => `TEXT(${expr(d)},${pick(['"0.00"', '"#,##0"', '"0%"', '"0.0"'])})`,
    () => `SUMIF(A1:A3,${pick(['">0"', '"<5"', '"x"', '"*"', '"10"'])},B1:B3)`,
    () => `COUNTIF(A1:A3,${pick(['">0"', '"<5"', '"x"', '"*"', '"10"'])})`,
    () => `XLOOKUP(${atom()},A1:A3,B1:B3)`,
    () => `MEDIAN(A1:A3)`,
    () => `STDEV.S(A1:A3)`,
    () => `LARGE(A1:A3,${1 + Math.floor(rng() * 3)})`,
    () => `SUMPRODUCT(A1:A3,B1:B3)`,
    () => `CORREL(A1:A3,B1:B3)`,
    () => `LOG10(ABS(${atom()}))`,
    () => `PROPER(${pick(['"hello world"', '"a-b"', '"don\'t"'])})`,
    () => `NPV(0.1,A1:A3)`,
    () => `PMT(0.05,10,A1)`,
    () => `EDATE(A1,1)`,
    () => `NETWORKDAYS(A1,B1)`,
  ];
  return pick(specials)(depth - 1);

  // 汎用関数
  const names = Object.keys(FN_ARITY);
  const name = pick(names);
  const arity = FN_ARITY[name]!;
  const args: string[] = [];
  for (let i = 0; i < arity; i++) args.push(expr(depth - 1));
  return `${name}(${args.join(',')})`;
}

interface Case {
  cells: Record<string, number | string>;
  formula: string;
}

const CELL_REFS = ['A1', 'A2', 'A3', 'B1', 'B2', 'B3'];
const cases: Case[] = [];
const seen = new Set<string>();

let attempts = 0;
while (cases.length < count && attempts < count * 20) {
  attempts++;
  const cells: Record<string, number | string> = {};
  for (const ref of CELL_REFS) {
    const r = rng();
    if (r < 0.55) {
      cells[ref] = Math.round((rng() * 40 - 20) * 100) / 100;
    } else if (r < 0.9) {
      cells[ref] = pick(['x', 'y', 'z', 'abc', '1', '2', '']);
    }
    // それ以外は空セル (未設定)
  }
  const formula = `=${expr(2)}`;

  // パーサが通るものだけ採用（構文の妥当性フィルタ）
  try {
    parseFormula(formula);
  } catch {
    continue;
  }
  if (seen.has(formula)) continue;
  seen.add(formula);
  cases.push({ cells, formula });
}

const out = JSON.stringify(cases, null, 2);
if (process.argv.includes('--out')) {
  const idx = process.argv.indexOf('--out');
  const path = process.argv[idx + 1]!;
  writeFileSync(path, out, 'utf8');
  console.error(`Wrote ${cases.length} cases to ${path}`);
} else {
  console.log(out);
}
