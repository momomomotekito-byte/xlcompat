/**
 * 型フィルタ付きで、探索アルゴリズムの候補 (二分探索 / 線形) を比較する。
 *
 *   node oracle/search-hypotheses.ts oracle/results.match.json
 */
import { readFileSync } from 'node:fs';

interface OracleCase {
  formula: string;
  cells: Record<string, number | string | boolean> | null;
  value: number | string | boolean | null;
}
type V = number | string | boolean | null;

const data = JSON.parse(readFileSync(process.argv[2] ?? 'oracle/results.match.json', 'utf8').replace(/^\uFEFF/, '')) as OracleCase[];

function rank(a: V, b: V): number {
  const r = (v: V) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 0);
  if (r(a) !== r(b)) return r(a) - r(b);
  if (typeof a === 'number' && typeof b === 'number') return a === b ? 0 : a < b ? -1 : 1;
  if (typeof a === 'string' && typeof b === 'string') {
    const x = a.toUpperCase(), y = b.toUpperCase();
    return x === y ? 0 : x < y ? -1 : 1;
  }
  if (typeof a === 'boolean' && typeof b === 'boolean') return a === b ? 0 : a ? 1 : -1;
  return 0;
}

type Mode = 'binary' | 'lastAny' | 'firstGE' | 'lastLE';

function search(vals: V[], lookup: V, type: number, mode: Mode): number {
  if (type === 0) return vals.findIndex((v) => rank(v, lookup) === 0);
  if (mode === 'binary') {
    let lo = 0, hi = vals.length - 1, res = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const c = rank(vals[mid]!, lookup);
      if (type > 0) { if (c <= 0) { res = mid; lo = mid + 1; } else hi = mid - 1; }
      else { if (c >= 0) { res = mid; lo = mid + 1; } else hi = mid - 1; }
    }
    return res;
  }
  if (mode === 'lastAny') {
    let res = -1;
    vals.forEach((v, i) => {
      const c = rank(v, lookup);
      if (type > 0 ? c <= 0 : c >= 0) res = i;
    });
    return res;
  }
  if (mode === 'firstGE') {
    for (let i = 0; i < vals.length; i++) if (rank(vals[i]!, lookup) >= 0) return i;
    return -1;
  }
  // lastLE
  let res = -1;
  for (let i = 0; i < vals.length; i++) if (rank(vals[i]!, lookup) <= 0) res = i;
  return res;
}

function cellValues(cells: Record<string, number | string | boolean> | null): V[] {
  const c = cells ?? {};
  return ['A1', 'A2', 'A3'].map((r) => (r in c ? c[r]! : null));
}

function parseLookup(expr: string): V {
  if (expr === 'B1') return 0; // 空セルは 0
  if (expr === '""') return '';
  if (expr === 'TRUE') return true;
  if (expr === 'FALSE') return false;
  if (expr.startsWith('"')) return expr.slice(1, -1);
  return Number(expr);
}

for (const type of [1, -1]) {
  const cases = data.filter((c) => /^=MATCH\(.*,A1:A3,-?\d+\)$/.test(c.formula) && c.formula.endsWith(`,${type})`));
  console.log(`\n== MATCH type=${type} (${cases.length}) ==`);
  const modes: Mode[] = type > 0 ? ['binary', 'lastAny', 'lastLE'] : ['binary', 'lastAny', 'firstGE'];
  for (const mode of modes) {
    let ok = 0;
    const fails: string[] = [];
    for (const c of cases) {
      const m = /^=MATCH\((.*),A1:A3,(-?\d+)\)$/.exec(c.formula)!;
      const lookup = parseLookup(m[1]!);
      const raw = cellValues(c.cells);
      const lt = typeof lookup;
      const pairs: { v: V; i: number }[] = [];
      raw.forEach((k, i) => { if (typeof k === lt) pairs.push({ v: k, i }); });
      const pos = search(pairs.map((p) => p.v), lookup, type, mode);
      const predicted = pos < 0 ? '#N/A' : pairs[pos]!.i + 1;
      if (predicted === c.value) ok++;
      else fails.push(`${c.formula} ${JSON.stringify(c.cells)} excel=${JSON.stringify(c.value)} pred=${JSON.stringify(predicted)}`);
    }
    console.log(`  ${mode.padEnd(8)} ${ok}/${cases.length}`);
    for (const f of fails.slice(0, 3)) console.log('     ' + f);
  }
}
