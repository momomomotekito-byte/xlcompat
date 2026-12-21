/**
 * MATCH の総当たり探索（空セルの比較規則を含む）。
 *
 *   node oracle/bruteforce-match2.ts oracle/results.match.json oracle/results.match2.json ...
 */
import { readFileSync } from 'node:fs';

interface OracleCase {
  formula: string;
  cells: Record<string, number | string | boolean> | null;
  value: number | string | boolean | null;
}
type V = number | string | boolean | null;

const all: OracleCase[] = [];
for (const p of process.argv.slice(2)) {
  all.push(...(JSON.parse(readFileSync(p, 'utf8').replace(/^\uFEFF/, '')) as OracleCase[]));
}

function rankCompare(a: V, b: V): number {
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

type NullRule = 'zero' | 'otherType' | 'lookupType' | 'eqLookup' | 'max' | 'min' | 'ascOrder' | 'prev' | 'negPrev';

let currentKeys: V[] = [];
let lastCmp = 0;

function cmp(a: V, b: V, lookup: V, rule: NullRule, cmpMode: 'rank' | 'text'): number {
  if (rule === 'prev' || rule === 'negPrev') {
    if (a === null || b === null) {
      const base = lastCmp === 0 ? 1 : lastCmp;
      return rule === 'prev' ? base : -base;
    }
  }
  if (a === null && b === null) return 0;
  if (rule === 'ascOrder') {
    // 配列が昇順に見えるなら空を最大、降順なら最小として扱う
    const first = currentKeys[0] ?? null;
    const last = currentKeys[currentKeys.length - 1] ?? null;
    const asc = rankCompare(first, last) <= 0;
    if (a === null) return asc ? 1 : -1;
    if (b === null) return asc ? -1 : 1;
  }
  if (rule === 'max') {
    if (a === null) return 1;
    if (b === null) return -1;
  }
  if (rule === 'min') {
    if (a === null) return -1;
    if (b === null) return 1;
  }
  const resolve = (other: V): V => {
    switch (rule) {
      case 'zero': return 0;
      case 'otherType': return typeof other === 'number' ? 0 : typeof other === 'string' ? '' : typeof other === 'boolean' ? false : 0;
      case 'lookupType': return typeof lookup === 'number' ? 0 : typeof lookup === 'string' ? '' : typeof lookup === 'boolean' ? false : 0;
      case 'eqLookup': return lookup;
      default: return 0;
    }
  };
  const na = a === null ? resolve(b) : a;
  const nb = b === null ? resolve(na) : b;
  if (cmpMode === 'text') {
    const x = String(na).toUpperCase();
    const y = String(nb).toUpperCase();
    return x === y ? 0 : x < y ? -1 : 1;
  }
  return rankCompare(na, nb);
}

interface Params {
  nullRule: NullRule;
  filter: boolean;
  mid: 'floor' | 'ceil';
  cond: 'gt' | 'ge' | 'lt' | 'le';
  dir: 'left' | 'right';
  cmpMode: 'rank' | 'text';
  algo: 'binary' | 'first' | 'last';
}

function search(vals: V[], lookup: V, p: Params): number {
  currentKeys = vals;
  lastCmp = 0;
  if (p.algo === 'first' || p.algo === 'last') {
    let res = -1;
    for (let i = 0; i < vals.length; i++) {
      const c = cmp(vals[i]!, lookup, lookup, p.nullRule, p.cmpMode);
      const test = p.cond === 'gt' ? c > 0 : p.cond === 'ge' ? c >= 0 : p.cond === 'lt' ? c < 0 : c <= 0;
      if (test) {
        if (p.algo === 'first') return i;
        res = i;
      }
    }
    return res;
  }
  let lo = 0, hi = vals.length - 1, res = -1;
  while (lo <= hi) {
    const mid = p.mid === 'floor' ? (lo + hi) >> 1 : (lo + hi + 1) >> 1;
    const c = cmp(vals[mid]!, lookup, lookup, p.nullRule, p.cmpMode);
    lastCmp = c;
    const test = p.cond === 'gt' ? c > 0 : p.cond === 'ge' ? c >= 0 : p.cond === 'lt' ? c < 0 : c <= 0;
    if (test) {
      res = mid;
      if (p.dir === 'left') hi = mid - 1; else lo = mid + 1;
    } else {
      if (p.dir === 'left') lo = mid + 1; else hi = mid - 1;
    }
  }
  return res;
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

const cases: { type: number; lookup: V; keys: V[]; excel: V }[] = [];
for (const c of all) {
  const m = /^=MATCH\((.*),A1:A(-?\d+),(-?\d+)\)$/.exec(c.formula);
  if (!m) continue;
  cases.push({ type: Number(m[3]), lookup: parseLookup(m[1]!), keys: cellValues(c.cells), excel: c.value });
}

const NULL_RULES: NullRule[] = ['zero', 'otherType', 'lookupType', 'eqLookup', 'max', 'min', 'ascOrder'];
const MIDS = ['floor', 'ceil'] as const;
const CONDS = ['gt', 'ge', 'lt', 'le'] as const;
const DIRS = ['left', 'right'] as const;

for (const type of [1, -1]) {
  const subset = cases.filter((c) => c.type === type);
  let best = { score: 0, params: null as Params | null };
  const perfect: Params[] = [];
  for (const nullRule of NULL_RULES)
    for (const filter of [true, false])
      for (const mid of MIDS)
        for (const cond of CONDS)
          for (const dir of DIRS)
            for (const cmpMode of ['rank', 'text'] as const)
              for (const algo of ['binary', 'first', 'last'] as const) {
              const p: Params = { nullRule, filter, mid, cond, dir, cmpMode, algo };
            let ok = 0;
            for (const c of subset) {
              const lt = typeof c.lookup;
              const pairs = c.keys.map((v, i) => ({ v, i })).filter((x) => !p.filter || typeof x.v === lt);
              const pos = search(pairs.map((x) => x.v), c.lookup, p);
              const predicted = pos < 0 ? '#N/A' : pairs[pos]!.i + 1;
              if (predicted === c.excel) ok++;
            }
            if (ok > best.score) best = { score: ok, params: p };
            if (ok === subset.length) perfect.push(p);
          }
  console.log(`type=${type}: ${subset.length} cases, best=${best.score}`);
  if (best.params) console.log(`  best: ${JSON.stringify(best.params)}`);
  console.log(perfect.length ? `  完全一致: ${perfect.map((p) => JSON.stringify(p)).join(' | ')}` : '  完全一致なし');
}
