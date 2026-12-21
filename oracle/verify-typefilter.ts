/**
 * 仮説「MATCH/VLOOKUP は lookup と同じ型の要素だけを対象に検索する」を
 * プローブ結果と突き合わせて検証する。
 *
 *   node oracle/verify-typefilter.ts oracle/results.match.json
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

function binary(vals: V[], lookup: V, type: number): number {
  let lo = 0, hi = vals.length - 1, res = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const c = rank(vals[mid]!, lookup);
    if (type > 0) {
      if (c <= 0) { res = mid; lo = mid + 1; } else hi = mid - 1;
    } else {
      if (c >= 0) { res = mid; lo = mid + 1; } else hi = mid - 1;
    }
  }
  return res;
}

/** 型フィルタ付きの位置探索 (0 始まり)。見つからなければ -1 */
function typeFilteredIndex(keys: V[], lookup: V, type: number): number {
  // 空の lookup は数値 0 として扱われる (type=-1 では末尾が返る)
  if (lookup === null) lookup = 0;
  const lt = typeof lookup;
  const pairs: { v: V; i: number }[] = [];
  keys.forEach((k, i) => {
    if (typeof k === lt) pairs.push({ v: k, i });
  });
  const vals = pairs.map((p) => p.v);
  let idx: number;
  if (type === 0) {
    idx = vals.findIndex((v) => rank(v, lookup) === 0);
  } else {
    idx = binary(vals, lookup, type);
  }
  return idx < 0 ? -1 : pairs[idx]!.i;
}

function cellValues(cells: Record<string, number | string | boolean> | null): V[] {
  const c = cells ?? {};
  return ['A1', 'A2', 'A3'].map((r) => (r in c ? c[r]! : null));
}

function parseLookup(expr: string): V {
  if (expr === 'B1') return null;
  if (expr === '""') return '';
  if (expr === 'TRUE') return true;
  if (expr === 'FALSE') return false;
  if (expr.startsWith('"')) return expr.slice(1, -1);
  return Number(expr);
}

let matchOk = 0;
let matchTotal = 0;
const matchFails: string[] = [];
for (const c of data) {
  const m = /^=MATCH\((.*),A1:A3,(-?\d+)\)$/.exec(c.formula);
  if (!m) continue;
  matchTotal++;
  const lookup = parseLookup(m[1]!);
  const type = Number(m[2]);
  const idx = typeFilteredIndex(cellValues(c.cells), lookup, type);
  const predicted = idx < 0 ? '#N/A' : idx + 1;
  if (predicted === c.value) matchOk++;
  else matchFails.push(`${c.formula} cells=${JSON.stringify(c.cells)} excel=${JSON.stringify(c.value)} predicted=${JSON.stringify(predicted)}`);
}
console.log(`MATCH: ${matchOk}/${matchTotal} (${((matchOk / matchTotal) * 100).toFixed(1)}%)`);
for (const f of matchFails.slice(0, 15)) console.log('  ' + f);

let vOk = 0;
let vTotal = 0;
const vFails: string[] = [];
for (const c of data) {
  const m = /^=VLOOKUP\((.*),A1:B3,2,TRUE\)$/.exec(c.formula);
  if (!m) continue;
  vTotal++;
  const lookup = parseLookup(m[1]!);
  const cells = c.cells ?? {};
  const keys: V[] = ['A1', 'A2', 'A3'].map((r) => (r in cells ? cells[r]! : null));
  const idx = typeFilteredIndex(keys, lookup, 1);
  const predicted = idx < 0 ? '#N/A' : (cells[`B${idx + 1}`] ?? null);
  if (predicted === c.value) vOk++;
  else vFails.push(`${c.formula} cells=${JSON.stringify(c.cells)} excel=${JSON.stringify(c.value)} predicted=${JSON.stringify(predicted)}`);
}
console.log(`VLOOKUP: ${vOk}/${vTotal} (${vTotal ? ((vOk / vTotal) * 100).toFixed(1) : 0}%)`);
for (const f of vFails.slice(0, 15)) console.log('  ' + f);
