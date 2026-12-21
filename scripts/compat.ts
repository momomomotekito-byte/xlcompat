/**
 * オラクル結果 (Excel の実際の出力) とエンジンの出力を比較して互換率を出す。
 *
 *   node scripts/compat.ts oracle/results.sample.json
 */

import { readFileSync } from 'node:fs';
import { recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';

interface OracleCase {
  formula: string;
  cells: Record<string, number | string | boolean> | null;
  value: number | string | boolean | null;
}

function engineValue(v: ExcelValue): number | string | boolean | null {
  if (v instanceof XlError) return v.code;
  return v;
}

function same(a: number | string | boolean | null, b: number | string | boolean | null): boolean {
  if (a === null || b === null) return a === b;
  if (typeof a === 'number' && typeof b === 'number') {
    if (a === b) return true;
    const scale = Math.max(1, Math.abs(a), Math.abs(b));
    return Math.abs(a - b) <= 1e-12 * scale;
  }
  return a === b;
}

/**
 * Excel の未定義挙動に依存するため再現不能と判断した既知の乖離。
 * 根拠: oracle/bruteforce-match.ts と search-hypotheses.ts の実測
 * (同じ空セルが配列位置によって最小にも最大にも比較される)。
 */
const KNOWN_UNDEFINED: Record<string, string> = {
  '=MATCH(A1,A1:A3,-1)': '非ソート配列への MATCH(-1)',
  '=MAX(-0.2,MATCH("",A1:A3,-1))': '非ソート配列への MATCH(-1)',
  '=MATCH(A3,A1:A3,1) <= 0.1 <> "2"': '非ソート配列への MATCH(1)',
  '=MAX(INDEX(B1:B3,1),-1 < "TRUE")': 'INDEX の戻り値が参照扱いになる',
};

const path = process.argv[2] ?? 'oracle/results.sample.json';
const raw = readFileSync(path, 'utf8').replace(/^\uFEFF/, '');
const cases = JSON.parse(raw) as OracleCase[];

let pass = 0;
let known = 0;
const failures: { formula: string; oracle: unknown; engine: unknown }[] = [];

for (const c of cases) {
  const sheet = new Sheet();
  if (c.cells) {
    for (const [ref, v] of Object.entries(c.cells)) sheet.set(ref, v);
  }
  let engine: number | string | boolean | null;
  try {
    engine = engineValue(recalc(c.formula, sheet));
  } catch (e) {
    engine = `THROW: ${(e as Error).message}`;
  }
  if (same(c.value, engine)) {
    pass++;
  } else if (KNOWN_UNDEFINED[c.formula] !== undefined) {
    known++;
  } else {
    failures.push({ formula: c.formula, oracle: c.value, engine });
  }
}

const total = cases.length;
const defined = total - known;
const rate = total === 0 ? 0 : (pass / total) * 100;
const definedRate = defined === 0 ? 100 : (pass / defined) * 100;
console.log(`互換率: ${pass}/${total} (${rate.toFixed(1)}%)`);
if (known > 0) {
  console.log(`既知の未定義挙動を除く: ${pass}/${defined} (${definedRate.toFixed(1)}%)  [既知の乖離 ${known} 件]`);
}

if (failures.length > 0) {
  console.log('\n不一致:');
  for (const f of failures) {
    console.log(`  ${f.formula}`);
    console.log(`    Excel : ${JSON.stringify(f.oracle)}`);
    console.log(`    自前   : ${JSON.stringify(f.engine)}`);
  }
}
