/**
 * 仮説「完全一致を先に探し (type=1 は最後、type=-1 は最初)、なければ二分探索」を
 * 全 MATCH オラクルデータで検証する。
 *
 *   node oracle/verify-exactfirst.ts oracle/results.match*.json
 */
import { readFileSync } from 'node:fs';

interface OracleCase { formula: string; cells: Record<string, number | string | boolean> | null; value: number | string | boolean | null; }
type V = number | string | boolean | null;

const all: OracleCase[] = [];
for (const p of process.argv.slice(2)) {
  if (p.startsWith('--')) continue;
  all.push(...(JSON.parse(readFileSync(p, 'utf8').replace(/^\uFEFF/, '')) as OracleCase[]));
}

function rank(a: V, b: V): number {
  const r = (v: V) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 0);
  if (r(a) !== r(b)) return r(a) - r(b);
  if (typeof a === 'number' && typeof b === 'number') return a === b ? 0 : a < b ? -1 : 1;
  if (typeof a === 'string' && typeof b === 'string') { const x = a.toUpperCase(), y = b.toUpperCase(); return x === y ? 0 : x < y ? -1 : 1; }
  if (typeof a === 'boolean' && typeof b === 'boolean') return a === b ? 0 : a ? 1 : -1;
  return 0;
}

function binary(vals: V[], lookup: V, type: number): number {
  let lo = 0, hi = vals.length - 1, res = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const c = rank(vals[mid]!, lookup);
    if (type > 0) { if (c <= 0) { res = mid; lo = mid + 1; } else hi = mid - 1; }
    else { if (c >= 0) { res = mid; lo = mid + 1; } else hi = mid - 1; }
  }
  return res;
}

function solve(keys: V[], lookup: V, type: number): number {
  const lt = typeof lookup;
  const pairs: { v: V; i: number }[] = [];
  keys.forEach((k, i) => { if (typeof k === lt) pairs.push({ v: k, i }); });
  const vals = pairs.map((p) => p.v);

  // 完全一致の探し方は type ごとに異なる可能性がある
  const useExact = !process.argv.includes('--no-exact');
  let exact = -1;
  if (useExact && type === 0) {
    exact = vals.findIndex((v) => rank(v, lookup) === 0); // 最初 (match5 で確認済み)
  } else if (useExact && process.argv.includes('--exact-all')) {
    exact = vals.findIndex((v) => rank(v, lookup) === 0); // 検証用: type=1 にも適用
  } else if (useExact && type < 0) {
    exact = vals.findIndex((v) => rank(v, lookup) === 0); // 最初
  }
  if (exact >= 0) return pairs[exact]!.i + 1;

  if (type === 0) return -1;
  const pos = binary(vals, lookup, type);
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
  const idx = solve(keys, lookup, type);
  const predicted = idx < 0 ? '#N/A' : idx;
  if (!counts.has(type)) counts.set(type, { ok: 0, total: 0 });
  const e = counts.get(type)!;
  e.total++;
  if (predicted === c.value) e.ok++;
  else fails.push(`${c.formula} ${JSON.stringify(c.cells)} excel=${JSON.stringify(c.value)} pred=${JSON.stringify(predicted)}`);
}

let ok = 0, total = 0;
for (const [type, e] of [...counts.entries()].sort((a, b) => a[0] - b[0])) {
  console.log(`type=${type}: ${e.ok}/${e.total}`);
  ok += e.ok;
  total += e.total;
}
console.log(`TOTAL: ${ok}/${total} (${((ok / total) * 100).toFixed(1)}%)`);
for (const f of fails.slice(0, 20)) console.log('  ' + f);
