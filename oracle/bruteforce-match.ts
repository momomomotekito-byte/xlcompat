/**
 * MATCH の近似一致を、二分探索のパラメータ空間の総当たりで解明する。
 *
 *   node oracle/bruteforce-match.ts oracle/results.match.json oracle/results.match2.json
 */
import { readFileSync } from 'node:fs';

interface OracleCase {
  formula: string;
  cells: Record<string, number | string | boolean> | null;
  value: number | string | boolean | null;
}
type V = number | string | boolean | null;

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

const all: OracleCase[] = [];
for (const path of process.argv.slice(2)) {
  all.push(...(JSON.parse(readFileSync(path, 'utf8').replace(/^\uFEFF/, '')) as OracleCase[]));
}

function cellValues(cells: Record<string, number | string | boolean> | null): V[] {
  const c = cells ?? {};
  return ['A1', 'A2', 'A3'].map((r) => (r in c ? c[r]! : null));
}

function parseLookup(expr: string): V {
  if (expr === 'B1') return 0;
  if (expr === '""') return '';
  if (expr === 'TRUE') return true;
  if (expr === 'FALSE') return false;
  if (expr.startsWith('"')) return expr.slice(1, -1);
  return Number(expr);
}

interface Case {
  lookup: V;
  keys: V[];
  excel: V;
}

const byType = new Map<number, Case[]>();
for (const c of all) {
  const m = /^=MATCH\((.*),A1:A(-?\d+),(-?\d+)\)$/.exec(c.formula);
  if (!m) continue;
  const type = Number(m[3]);
  if (!byType.has(type)) byType.set(type, []);
  byType.get(type)!.push({ lookup: parseLookup(m[1]!), keys: cellValues(c.cells), excel: c.value });
}

type MidMode = 'floor' | 'ceil';
type Cond = 'gt' | 'ge' | 'lt' | 'le';

function run(cases: Case[], midMode: MidMode, cond: Cond, dir: 'left' | 'right'): number {
  let ok = 0;
  for (const c of cases) {
    const lt = typeof c.lookup;
    const pairs: { v: V; i: number }[] = [];
    c.keys.forEach((k, i) => { if (typeof k === lt) pairs.push({ v: k, i }); });
    const vals = pairs.map((p) => p.v);

    let lo = 0, hi = vals.length - 1, res = -1;
    while (lo <= hi) {
      const mid = midMode === 'floor' ? (lo + hi) >> 1 : (lo + hi + 1) >> 1;
      const cmp = rank(vals[mid]!, c.lookup);
      const test =
        cond === 'gt' ? cmp > 0 :
        cond === 'ge' ? cmp >= 0 :
        cond === 'lt' ? cmp < 0 : cmp <= 0;
      if (test) {
        res = mid;
        if (dir === 'left') hi = mid - 1; else lo = mid + 1;
      } else {
        if (dir === 'left') lo = mid + 1; else hi = mid - 1;
      }
    }
    const predicted = res < 0 ? '#N/A' : pairs[res]!.i + 1;
    if (predicted === c.excel) ok++;
  }
  return ok;
}

for (const [type, cases] of [...byType.entries()].sort((a, b) => a[0] - b[0])) {
  console.log(`\n== type=${type} (${cases.length} cases) ==`);
  const winners: string[] = [];
  for (const midMode of ['floor', 'ceil'] as MidMode[]) {
    for (const cond of ['gt', 'ge', 'lt', 'le'] as Cond[]) {
      for (const dir of ['left', 'right'] as const) {
        const ok = run(cases, midMode, cond, dir);
        if (ok === cases.length) winners.push(`mid=${midMode} cond=${cond} dir=${dir}`);
        else if (ok >= cases.length * 0.9) console.log(`  ${midMode}/${cond}/${dir}: ${ok}/${cases.length}`);
      }
    }
  }
  console.log(winners.length ? `  完全一致: ${winners.join(' | ')}` : '  完全一致なし');
}
