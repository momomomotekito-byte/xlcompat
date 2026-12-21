/**
 * 動的配列関数。
 *
 * これらは ExcelValue[][] (範囲) を返す。呼び出し側のコンテキストで
 * 2 次元配列として扱われる。
 */

import { isRange, firstOf, compare, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toNumber } from '../value.ts';
import type { ExcelValue } from '../value.ts';
import { XlError } from '../value.ts';

function asMatrix(v: ArgValue | undefined): ExcelValue[][] | XlError {
  if (v === undefined) return ERR.VALUE();
  if (isRange(v)) return v;
  return [[v as ExcelValue]];
}

function intArg(v: ArgValue | undefined, def: number): number | XlError {
  if (v === undefined) return def;
  const n = toNumber(firstOf(v));
  if (isError(n)) return n;
  return Math.trunc(n);
}

function boolArg(v: ArgValue | undefined, def: boolean): boolean | XlError {
  if (v === undefined) return def;
  const x = firstOf(v);
  if (x instanceof XlError) return x;
  if (typeof x === 'boolean') return x;
  const n = toNumber(x);
  if (isError(n)) return n;
  return n !== 0;
}

export const SEQUENCE: FunctionImpl = (args) => {
  const rows = intArg(args[0], 1);
  if (isError(rows)) return rows;
  const cols = intArg(args[1], 1);
  if (isError(cols)) return cols;
  const start = args[2] === undefined ? 1 : toNumber(firstOf(args[2]));
  if (isError(start)) return start;
  const step = args[3] === undefined ? 1 : toNumber(firstOf(args[3]));
  if (isError(step)) return step;
  if (rows < 1 || cols < 1) return ERR.VALUE();

  const out: ExcelValue[][] = [];
  let n = start;
  for (let r = 0; r < rows; r++) {
    const row: ExcelValue[] = [];
    for (let c = 0; c < cols; c++) {
      row.push(n);
      n += step;
    }
    out.push(row);
  }
  return out;
};

function rowKey(row: ExcelValue[]): string {
  return JSON.stringify(row.map((v) => (v instanceof XlError ? `E:${v.code}` : v)));
}

export const UNIQUE: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const byCol = boolArg(args[1], false);
  if (isError(byCol)) return byCol;
  const exactlyOnce = boolArg(args[2], false);
  if (isError(exactlyOnce)) return exactlyOnce;

  if (byCol) {
    const width = Math.max(0, ...m.map((r) => r.length));
    const cols: ExcelValue[][] = [];
    for (let c = 0; c < width; c++) cols.push(m.map((row) => row[c] ?? null));
    const counts = new Map<string, number>();
    for (const col of cols) counts.set(rowKey(col), (counts.get(rowKey(col)) ?? 0) + 1);
    const kept = cols.filter((col) => {
      const n = counts.get(rowKey(col)) ?? 0;
      return exactlyOnce ? n === 1 : n >= 1 && counts.get(rowKey(col)) !== -1;
    });
    const seen = new Set<string>();
    const uniq = kept.filter((col) => {
      const k = rowKey(col);
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    });
    // 列ベクトルを元の行数に戻す
    const height = m.length;
    const out: ExcelValue[][] = [];
    for (let r = 0; r < height; r++) out.push(uniq.map((col) => col[r] ?? null));
    return out;
  }

  const counts = new Map<string, number>();
  for (const row of m) counts.set(rowKey(row), (counts.get(rowKey(row)) ?? 0) + 1);
  const seen = new Set<string>();
  const out: ExcelValue[][] = [];
  for (const row of m) {
    const k = rowKey(row);
    if (seen.has(k)) continue;
    if (exactlyOnce && (counts.get(k) ?? 0) !== 1) {
      seen.add(k);
      continue;
    }
    seen.add(k);
    out.push(row);
  }
  return out;
};

function sortMatrix(m: ExcelValue[][], byCol: boolean, keyIndex: number, order: number): ExcelValue[][] {
  const keyed = m.map((row, i) => ({ row, i, key: byCol ? (m[0]?.[i] ?? null) : (row[keyIndex] ?? null) }));
  keyed.sort((a, b) => {
    const ka = a.key;
    const kb = b.key;
    // 空セルは常に最後
    const ea = ka === null;
    const eb = kb === null;
    if (ea || eb) return ea && eb ? a.i - b.i : ea ? 1 : -1;
    const c = compare(ka, kb);
    return (c === 0 ? a.i - b.i : c) * order;
  });
  const sorted = keyed.map((k) => k.row);
  if (!byCol) return sorted;
  // 列方向のソートは転置して戻す
  const height = sorted.length;
  const width = Math.max(0, ...sorted.map((r) => r.length));
  const out: ExcelValue[][] = [];
  for (let r = 0; r < height; r++) {
    const row: ExcelValue[] = [];
    for (let c = 0; c < width; c++) row.push(sorted[c]?.[r] ?? null);
    out.push(row);
  }
  return out;
}

export const SORT: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const sortIndex = intArg(args[1], 1);
  if (isError(sortIndex)) return sortIndex;
  const order = intArg(args[2], 1);
  if (isError(order)) return order;
  const byCol = boolArg(args[3], false);
  if (isError(byCol)) return byCol;
  if (order !== 1 && order !== -1) return ERR.VALUE();
  return sortMatrix(m, byCol, Math.max(0, sortIndex - 1), order);
};

export const SORTBY: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const keys: { values: ExcelValue[]; order: number }[] = [];
  for (let i = 1; i + 0 < args.length; i += 2) {
    const by = asMatrix(args[i]);
    if (isError(by)) return by;
    const order = intArg(args[i + 1], 1);
    if (isError(order)) return order;
    keys.push({ values: by.map((r) => r[0] ?? null), order });
  }
  const idx = m.map((_, i) => i);
  idx.sort((a, b) => {
    for (const k of keys) {
      const ka = k.values[a] ?? null;
      const kb = k.values[b] ?? null;
      const ea = ka === null;
      const eb = kb === null;
      if (ea || eb) {
        if (ea && eb) continue;
        return ea ? 1 : -1;
      }
      const c = compare(ka, kb) * k.order;
      if (c !== 0) return c;
    }
    return a - b;
  });
  return idx.map((i) => m[i]!);
};

export const FILTER: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  if (args[1] === undefined) return ERR.VALUE();
  const inc = asMatrix(args[1]);
  if (isError(inc)) return inc;

  const height = m.length;
  const width = Math.max(0, ...m.map((r) => r.length));
  const incH = inc.length;
  const incW = Math.max(0, ...inc.map((r) => r.length));

  const truthy = (v: ExcelValue): boolean => v !== null && v !== false && v !== 0 && v !== '';

  // 行フィルタ (include が 1 列 or 行列と同じ高さ)
  const out: ExcelValue[][] = [];
  if (incW === 1 && incH === height) {
    for (let r = 0; r < height; r++) {
      if (truthy(inc[r]?.[0] ?? null)) out.push(m[r]!);
    }
  } else if (incH === 1 && incW === width) {
    const keepCols: number[] = [];
    for (let c = 0; c < width; c++) if (truthy(inc[0]?.[c] ?? null)) keepCols.push(c);
    for (const row of m) out.push(keepCols.map((c) => row[c] ?? null));
  } else if (incH === height && incW === width) {
    for (let r = 0; r < height; r++) {
      const row: ExcelValue[] = [];
      for (let c = 0; c < width; c++) {
        if (truthy(inc[r]?.[c] ?? null)) row.push(m[r]![c] ?? null);
      }
      if (row.length > 0) out.push(row);
    }
  } else {
    return ERR.VALUE();
  }

  if (out.length === 0) return args[2] === undefined ? ERR.NA() : firstOf(args[2]!);
  return out;
};

export const TRANSPOSE: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const height = m.length;
  const width = Math.max(0, ...m.map((r) => r.length));
  const out: ExcelValue[][] = [];
  for (let c = 0; c < width; c++) {
    const row: ExcelValue[] = [];
    for (let r = 0; r < height; r++) row.push(m[r]?.[c] ?? null);
    out.push(row);
  }
  return out;
};

export const HSTACK: FunctionImpl = (args) => {
  const matrices = args.map(asMatrix);
  const first = matrices[0];
  if (first === undefined || isError(first)) return first ?? ERR.VALUE();
  const height = Math.max(...matrices.map((m) => (isError(m) ? 0 : m.length)));
  const out: ExcelValue[][] = [];
  for (let r = 0; r < height; r++) {
    const row: ExcelValue[] = [];
    for (const m of matrices) {
      if (isError(m)) return m;
      for (const cell of m[r] ?? []) row.push(cell);
    }
    out.push(row);
  }
  return out;
};

export const VSTACK: FunctionImpl = (args) => {
  const matrices = args.map(asMatrix);
  const out: ExcelValue[][] = [];
  for (const m of matrices) {
    if (isError(m)) return m;
    for (const row of m) out.push(row);
  }
  return out;
};

export const TOCOL: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const out: ExcelValue[] = [];
  for (const row of m) for (const cell of row) out.push(cell);
  return out.map((v) => [v]);
};

export const TOROW: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const out: ExcelValue[] = [];
  for (const row of m) for (const cell of row) out.push(cell);
  return [out];
};

export const TAKE: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const rows = intArg(args[1], m.length);
  if (isError(rows)) return rows;
  const cols = intArg(args[2], Math.max(0, ...m.map((r) => r.length)));
  if (isError(cols)) return cols;
  const taken = rows >= 0 ? m.slice(0, rows) : m.slice(rows);
  return taken.map((row) => (cols >= 0 ? row.slice(0, cols) : row.slice(cols)));
};

export const DROP: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const rows = intArg(args[1], 0);
  if (isError(rows)) return rows;
  const cols = intArg(args[2], 0);
  if (isError(cols)) return cols;
  const dropped = rows >= 0 ? m.slice(rows) : m.slice(0, rows);
  return dropped.map((row) => (cols >= 0 ? row.slice(cols) : row.slice(0, cols)));
};

export const CHOOSEROWS: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const out: ExcelValue[][] = [];
  for (let i = 1; i < args.length; i++) {
    const idx = intArg(args[i], 1);
    if (isError(idx)) return idx;
    const row = idx > 0 ? m[idx - 1] : m[m.length + idx];
    if (!row) return ERR.VALUE();
    out.push(row);
  }
  return out;
};

export const CHOOSECOLS: FunctionImpl = (args) => {
  const m = asMatrix(args[0]);
  if (isError(m)) return m;
  const width = Math.max(0, ...m.map((r) => r.length));
  const picks: number[] = [];
  for (let i = 1; i < args.length; i++) {
    const idx = intArg(args[i], 1);
    if (isError(idx)) return idx;
    const c = idx > 0 ? idx - 1 : width + idx;
    if (c < 0 || c >= width) return ERR.VALUE();
    picks.push(c);
  }
  return m.map((row) => picks.map((c) => row[c] ?? null));
};

export const ARRAY_FUNCTIONS: Record<string, FunctionImpl> = {
  SEQUENCE, UNIQUE, SORT, SORTBY, FILTER, TRANSPOSE,
  HSTACK, VSTACK, TOCOL, TOROW, TAKE, DROP, CHOOSEROWS, CHOOSECOLS,
};
