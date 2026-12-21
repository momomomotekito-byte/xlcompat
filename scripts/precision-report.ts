/**
 * excel-precision に分類される不一致の詳細を出す。
 *
 *   node scripts/precision-report.ts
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

const PRECISION_RE = /\b(BESSEL[IJKYZ]|IMPOWER|IMSQRT|IMCSC|IMCSCH|IMSEC|IMSECH|IMSINH|IMTAN|IMCOS|IMCOSH|IMCOT|IMLOG2|XIRR|XNPV|RATE|IRR|NORM\.[A-Z.]+|NORMS[DI].*|GAUSS|PHI|LOGNORM[DI].*|CONFIDENCE\.[NT]|BETA\.DIST|CHISQ\.DIST|F\.DIST|T\.DIST)\b/;

const files = readdirSync('oracle').filter((f) => f.startsWith('results.newfuncs') && f.endsWith('.json')).sort();
for (const file of files) {
  const cases = JSON.parse(readFileSync(`oracle/${file}`, 'utf8').replace(/^\uFEFF/, '')) as OracleCase[];
  for (const c of cases) {
    const sheet = new Sheet();
    if (c.cells) for (const [ref, v] of Object.entries(c.cells)) sheet.set(ref, v);
    const engine = engineValue(recalc(c.formula, sheet));
    if (same(c.value, engine)) continue;
    if (!PRECISION_RE.test(c.formula.toUpperCase())) continue;
    const ex = typeof c.value === 'number' ? c.value : null;
    const en = typeof engine === 'number' ? engine : null;
    const diff = ex !== null && en !== null ? Math.abs(ex - en) : null;
    const rel = diff !== null ? diff / Math.max(1e-300, Math.abs(ex)) : null;
    console.log(
      c.formula.padEnd(34),
      `excel=${JSON.stringify(c.value).padEnd(22)} engine=${JSON.stringify(engine).padEnd(22)}`,
      diff === null ? '' : `abs=${diff.toExponential(2)} rel=${rel!.toExponential(2)}`,
    );
  }
}
