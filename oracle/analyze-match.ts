/**
 * MATCH のプローブ結果 (Excel の実出力) と、いくつかの候補アルゴリズムを
 * 比較して、どの仮説が Excel の挙動を再現するかを推定する。
 *
 *   node oracle/analyze-match.ts oracle/results.match.json
 */
import { readFileSync } from 'node:fs';

interface OracleCase {
  formula: string;
  cells: Record<string, number | string | boolean> | null;
  value: number | string | boolean | null;
}

type V = number | string | boolean | null;

const data = JSON.parse(readFileSync(process.argv[2] ?? 'oracle/results.match.json', 'utf8').replace(/^\uFEFF/, '')) as OracleCase[];

function cellValues(cells: Record<string, number | string | boolean> | null): V[] {
  const c = cells ?? {};
  return ['A1', 'A2', 'A3'].map((r) => (r in c ? c[r]! : null));
}

function parseLookup(expr: string): V {
  if (expr === 'B1') return null; // 未設定セル
  if (expr === '""') return '';
  if (expr === 'TRUE') return true;
  if (expr === 'FALSE') return false;
  if (expr.startsWith('"')) return expr.slice(1, -1);
  return Number(expr);
}

// ---- 比較関数のバリエーション ----

type Cmp = (a: V, b: V) => number;

const rank: Cmp = (a, b) => {
  const r = (v: V) => (typeof v === 'number' || v === null ? 0 : typeof v === 'string' ? 1 : 2);
  if (r(a) !== r(b)) return r(a) - r(b);
  if (r(a) === 0) {
    const x = a === null ? 0 : (a as number);
    const y = b === null ? 0 : (b as number);
    return x === y ? 0 : x < y ? -1 : 1;
  }
  if (r(a) === 1) {
    const x = String(a ?? '').toUpperCase();
    const y = String(b ?? '').toUpperCase();
    return x === y ? 0 : x < y ? -1 : 1;
  }
  const x = a === null ? false : (a as boolean);
  const y = b === null ? false : (b as boolean);
  return x === y ? 0 : x ? 1 : -1;
};

/** テキストを 0 として比較 */
const textAsZero: Cmp = (a, b) => {
  const norm = (v: V): V =>
    typeof v === 'string' ? (v.trim() !== '' && Number.isFinite(Number(v)) ? Number(v) : 0) : v;
  return rank(norm(a), norm(b));
};

/** 空セルを lookup の型に合わせる */
const nullAsLookup: Cmp = (a, b) => {
  const norm = (v: V): V => {
    if (v !== null) return v;
    if (typeof b === 'number') return 0;
    if (typeof b === 'string') return '';
    if (typeof b === 'boolean') return false;
    return null;
  };
  return rank(norm(a), b);
};

// ---- アルゴリズムのバリエーション ----

type Algo = (keys: V[], lookup: V, type: number, cmp: Cmp) => number;

const binary: Algo = (keys, lookup, type, cmp) => {
  let lo = 0;
  let hi = keys.length - 1;
  let res = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const c = cmp(keys[mid]!, lookup);
    if (type >= 0) {
      if (c <= 0) { res = mid; lo = mid + 1; } else hi = mid - 1;
    } else {
      if (c >= 0) { res = mid; lo = mid + 1; } else hi = mid - 1;
    }
  }
  return res;
};

const linearLastLE: Algo = (keys, lookup, type, cmp) => {
  let res = -1;
  for (let i = 0; i < keys.length; i++) {
    const c = cmp(keys[i]!, lookup);
    if (type >= 0 ? c <= 0 : c >= 0) res = i;
    else break;
  }
  return res;
};

const linearLastAny: Algo = (keys, lookup, type, cmp) => {
  let res = -1;
  for (let i = 0; i < keys.length; i++) {
    const c = cmp(keys[i]!, lookup);
    if (type >= 0 ? c <= 0 : c >= 0) res = i;
  }
  return res;
};

const hypotheses: { name: string; cmp: Cmp; algo: Algo }[] = [
  { name: 'binary + rank', cmp: rank, algo: binary },
  { name: 'binary + textAsZero', cmp: textAsZero, algo: binary },
  { name: 'binary + nullAsLookup', cmp: nullAsLookup, algo: binary },
  { name: 'linearLastLE + rank', cmp: rank, algo: linearLastLE },
  { name: 'linearLastAny + rank', cmp: rank, algo: linearLastAny },
  { name: 'linearLastAny + textAsZero', cmp: textAsZero, algo: linearLastAny },
];

for (const type of [1, 0, -1]) {
  const cases = data.filter((c) => c.formula.startsWith('=MATCH(') && c.formula.endsWith(`,${type})`));
  console.log(`\n== MATCH type=${type} (${cases.length} cases) ==`);
  for (const h of hypotheses) {
    let ok = 0;
    for (const c of cases) {
      const m = /^=MATCH\((.*),A1:A3,(-?\d+)\)$/.exec(c.formula);
      if (!m) continue;
      const lookup = parseLookup(m[1]!);
      const keys = cellValues(c.cells);
      let predicted: number | string;
      if (type === 0) {
        // 完全一致は線形探索 (型変換の仮説も試す)
        let found = -1;
        for (let i = 0; i < keys.length; i++) if (h.cmp(keys[i]!, lookup) === 0) { found = i; break; }
        predicted = found < 0 ? '#N/A' : found + 1;
      } else {
        const idx = h.algo(keys, lookup, type, h.cmp);
        predicted = idx < 0 ? '#N/A' : idx + 1;
      }
      if (predicted === c.value) ok++;
    }
    console.log(`  ${h.name.padEnd(28)} ${ok}/${cases.length}`);
  }
}

// VLOOKUP 近似一致
const vcases = data.filter((c) => c.formula.startsWith('=VLOOKUP('));
console.log(`\n== VLOOKUP approx (${vcases.length} cases) ==`);
for (const h of hypotheses) {
  let ok = 0;
  for (const c of vcases) {
    const m = /^=VLOOKUP\((.*),A1:B3,2,TRUE\)$/.exec(c.formula);
    if (!m) continue;
    const lookup = parseLookup(m[1]!);
    const cells = c.cells ?? {};
    const keys: V[] = ['A1', 'A2', 'A3'].map((r) => (r in cells ? cells[r]! : null));
    const idx = h.algo(keys, lookup, 1, h.cmp);
    const predicted = idx < 0 ? '#N/A' : (cells[`B${idx + 1}`] ?? null);
    if (predicted === c.value) ok++;
  }
  console.log(`  ${h.name.padEnd(28)} ${ok}/${vcases.length}`);
}
