/**
 * 仮説「空セルは後ろの最初の非空セルの値を継承する (後ろに非空がなければ無視)」を
 * 全 MATCH オラクルデータで検証する。
 *
 *   node oracle/verify-inherit.ts oracle/results.match*.json
 */
import { readFileSync } from 'node:fs';

interface OracleCase { formula: string; cells: Record<string, number | string | boolean> | null; value: number | string | boolean | null; }
type V = number | string | boolean | null;

const all: OracleCase[] = [];
for (const p of process.argv.slice(2)) all.push(...(JSON.parse(readFileSync(p, 'utf8').replace(/^\uFEFF/, '')) as OracleCase[]));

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

function binary(vals: V[], lookup: V): number {
  let lo = 0, hi = vals.length - 1, res = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const c = rank(vals[mid]!, lookup);
    if (c <= 0) { res = mid; lo = mid + 1; } else hi = mid - 1;
  }
  return res;
}

function binaryDesc(vals: V[], lookup: V): number {
  let lo = 0, hi = vals.length - 1, res = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const c = rank(vals[mid]!, lookup);
    if (c >= 0) { res = mid; lo = mid + 1; } else hi = mid - 1;
  }
  return res;
}

/** 空セルを後ろの最初の非空セルの値にする (後ろに非空がなければ null のまま)。 */
function inheritEmpty(keys: V[]): V[] {
  const out = [...keys];
  for (let i = keys.length - 1; i >= 0; i--) {
    if (out[i] === null) {
      let j = i + 1;
      while (j < out.length && out[j] === null) j++;
      if (j < out.length) out[i] = out[j]!;
    }
  }
  return out;
}

function solve(keysRaw: V[], lookup: V, type: number): number {
  const keys = inheritEmpty(keysRaw);
  const lt = typeof lookup;
  const pairs: { v: V; i: number }[] = [];
  keys.forEach((k, i) => { if (typeof k === lt) pairs.push({ v: k, i }); });
  const vals = pairs.map((p) => p.v);

  let pos: number;
  if (type === 0) {
    pos = vals.findIndex((v) => rank(v, lookup) === 0);
  } else if (type > 0) {
    pos = binary(vals, lookup);
  } else {
    pos = vals.findIndex((v) => rank(v, lookup) === 0);
    if (pos < 0) pos = binaryDesc(vals, lookup);
  }
  return pos < 0 ? -1 : pairs[pos]!.i + 1;
}

const counts = new Map<number, { ok: number; total: number }>();
const fails: string[] = [];
for (const c of all) {
  const m = /^=MATCH\((.*),A1:A(-?\d+),(-?\d+)\)$/.exec(c.formula);
  if (!m) continue;
  const lookup: V = m[1] === 'B1' ? 0 : m[1] === '""' ? '' : m[1] === 'TRUE' ? true : m[1] === 'FALSE' ? false : m[1]!.startsWith('"') ? m[1]!.slice(1, -1) : Number(m[1]);
  const cells = c.cells ?? {};
  const keys: V[] = ['A1', 'A2', 'A3'].map((r) => (r in cells ? cells[r]! : null));
  const type = Number(m[3]);
  const predicted = solve(keys, lookup, type);
  const shown = predicted < 0 ? '#N/A' : predicted;
  if (!counts.has(type)) counts.set(type, { ok: 0, total: 0 });
  const e = counts.get(type)!;
  e.total++;
  if (shown === c.value) e.ok++;
  else fails.push(`${c.formula} ${JSON.stringify(c.cells)} excel=${JSON.stringify(c.value)} pred=${JSON.stringify(shown)}`);
}

let ok = 0, total = 0;
for (const [type, e] of [...counts.entries()].sort((a, b) => a[0] - b[0])) {
  console.log(`type=${type}: ${e.ok}/${e.total}`);
  ok += e.ok;
  total += e.total;
}
console.log(`TOTAL: ${ok}/${total} (${((ok / total) * 100).toFixed(1)}%)`);
for (const f of fails.slice(0, 15)) console.log('  ' + f);
