/**
 * newfuncs 系データセットの不一致を分類する。
 * 分類に当てはまらないもの (= 実バグ候補) を一覧表示する。
 *
 *   node scripts/classify-mismatches.ts
 */
import { readFileSync, readdirSync } from 'node:fs';
import { recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';

interface OracleCase { formula: string; cells: Record<string, number | string | boolean> | null; value: number | string | boolean | null; }

function engineValue(v: ExcelValue): number | string | boolean | null {
  return v instanceof XlError ? v.code : v;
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

/** 不一致の分類規則 (根拠: docs/known-divergences.md) */
function classify(formula: string): { category: string; reason: string } {
  const f = formula.toUpperCase();
  if (/\b(REGEXTEST|REGEXEXTRACT|REGEXREPLACE)\b/.test(f)) {
    return { category: 'excel-version', reason: 'REGEX 系は新しい Excel 365 関数で、オラクルの Excel には無い (#NAME?)' };
  }
  if (/\b(JIS|DBCS|DOLLAR|YEN|LENB|LEFTB|RIGHTB|MIDB|FINDB|SEARCHB|REPLACEB|INFO)\b/.test(f)) {
    return { category: 'locale', reason: '関数名・通貨記号・DBCS 解釈は Excel のロケール依存' };
  }
  if (/\b(BESSEL[IJKYZ]|IMPOWER|IMSQRT|IMCSC|IMCSCH|IMSEC|IMSECH|IMSINH|IMTAN|IMCOS|IMCOSH|IMCOT|IMLOG2|XIRR|XNPV|RATE|IRR|NORM\.[A-Z.]+|NORMS[DI].*|GAUSS|PHI|LOGNORM[DI].*|CONFIDENCE\.[NT]|BETA\.DIST|CHISQ\.DIST|F\.DIST|T\.DIST)\b/.test(f)) {
    return { category: 'excel-precision', reason: 'Excel 自身の近似誤差、または反復計算の打ち切り差 (xlcompat の方が正確な場合も含む)' };
  }
  if (/\b(SHEET|SHEETS)\(/.test(f)) {
    return { category: 'harness', reason: 'ワークブックのシート構成に依存 (差分テストは単一シートで評価する)' };
  }
  if (/=(DROP|TRANSPOSE)\(/.test(f)) {
    return { category: 'harness', reason: '単一セルへのスピル読み取りのアーティファクト (INDEX/SUM で包むと正しい値になることを実測)' };
  }
  if (/\bFORECAST\.ETS\.STAT\b/.test(f)) {
    return { category: 'algorithm', reason: 'Holt-Winters の最適化パラメータが Excel と異なる' };
  }
  return { category: 'UNCLASSIFIED', reason: '' };
}

const files = readdirSync('oracle')
  .filter((f) => f.startsWith('results.newfuncs') && f.endsWith('.json'))
  .sort();

const counts = new Map<string, number>();
const details = new Map<string, string[]>();

for (const file of files) {
  const cases = JSON.parse(readFileSync(`oracle/${file}`, 'utf8').replace(/^\uFEFF/, '')) as OracleCase[];
  for (const c of cases) {
    const sheet = new Sheet();
    if (c.cells) for (const [ref, v] of Object.entries(c.cells)) sheet.set(ref, v);
    let engine: number | string | boolean | null;
    try {
      engine = engineValue(recalc(c.formula, sheet));
    } catch (e) {
      engine = `THROW: ${(e as Error).message}`;
    }
    if (same(c.value, engine)) continue;
    const { category, reason } = classify(c.formula);
    counts.set(category, (counts.get(category) ?? 0) + 1);
    if (!details.has(category)) details.set(category, []);
    details.get(category)!.push(
      `| \`${c.formula}\` | ${JSON.stringify(c.value)} | ${JSON.stringify(engine)} | ${reason} |`,
    );
  }
}

console.log('不一致の分類:');
for (const [k, v] of [...counts.entries()].sort((a, b) => b[1] - a[1])) console.log(`  ${k.padEnd(16)} ${v}`);

console.log('');
for (const [category, rows] of [...details.entries()].sort()) {
  console.log(`## ${category}`);
  console.log('| 式 | Excel | xlcompat | 理由 |');
  console.log('|---|---|---|---|');
  for (const r of rows) console.log(r);
  console.log('');
}
