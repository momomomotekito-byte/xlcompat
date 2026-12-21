/**
 * 数式の参照解析 (precedents / dependents) と循環参照検出。
 *
 * - extractRefs: パース済み AST からセル・範囲・名前の参照を再帰的に収集
 * - buildDependencyGraph: セル一覧から依存グラフ (順方向・逆方向) を構築
 * - findCircularReferences: 依存グラフの強連結成分 (SCC) から循環を検出
 *
 * キーは "SHEET!A1" 形式。シート名は大文字化せず、セル参照だけを大文字化する。
 */

import { parseFormula, type Node } from './parser.ts';

/** セル参照。sheet が null なら呼び出し元のシートを意味する。 */
export interface CellRef {
  sheet: string | null;
  ref: string;
}

/** 参照の種類。 */
export type RefKind = 'cell' | 'range' | 'name';

/** 数式から抽出された 1 参照。 */
export interface ExtractedRef {
  kind: RefKind;
  sheet: string | null;
  ref: string;
}

/** 1 セルの数式とその参照一覧。 */
export interface FormulaRefs {
  cell: CellRef;
  refs: ExtractedRef[];
}

/** 依存グラフ。 */
export interface DependencyGraph {
  /** "Sheet1!A1" -> 参照先の一覧 */
  precedents: Map<string, string[]>;
  /** "Sheet1!B2" -> これに依存するセル一覧 */
  dependents: Map<string, string[]>;
  /** "Sheet1!A1" -> 数式から抽出した生の参照一覧 */
  allRefs: Map<string, ExtractedRef[]>;
}

/** $ を除去して大文字化する ("$a$1" -> "A1")。 */
function normalizeRef(ref: string): string {
  return ref.replace(/\$/g, '').toUpperCase();
}

/** セルキーを作る ("Sheet1", "A1") -> "Sheet1!A1"。 */
function cellKey(sheet: string, ref: string): string {
  return `${sheet}!${ref}`;
}

/** 列名 -> 列番号 ("A" -> 1, "AB" -> 28)。 */
function columnToNumber(col: string): number {
  let n = 0;
  for (const ch of col) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n;
}

/** 列番号 -> 列名 (1 -> "A", 28 -> "AB")。 */
function numberToColumn(n: number): string {
  let s = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

const CELL_RE = /^([A-Z]+)([0-9]+)$/;

/**
 * 範囲 "A1:B3" を個々のセル参照に展開する。
 * 順序は行優先 (A1, B1, A2, B2, A3, B3)。逆順の範囲も正規化する。
 */
function expandRange(range: string): string[] {
  const parts = range.split(':');
  const first = parts[0] ?? '';
  const second = parts[1] ?? parts[0] ?? '';
  const m1 = CELL_RE.exec(first);
  const m2 = CELL_RE.exec(second);
  if (!m1 || !m2) return [];

  const c1 = columnToNumber(m1[1]!);
  const c2 = columnToNumber(m2[1]!);
  const r1 = Number(m1[2]);
  const r2 = Number(m2[2]);

  const colStart = Math.min(c1, c2);
  const colEnd = Math.max(c1, c2);
  const rowStart = Math.min(r1, r2);
  const rowEnd = Math.max(r1, r2);

  // 巨大な範囲 (A1:XFD1048576 など) でメモリを使い果たさないための上限
  const MAX_CELLS = 100_000;
  if ((colEnd - colStart + 1) * (rowEnd - rowStart + 1) > MAX_CELLS) return [];

  const out: string[] = [];
  for (let row = rowStart; row <= rowEnd; row++) {
    for (let col = colStart; col <= colEnd; col++) {
      out.push(`${numberToColumn(col)}${row}`);
    }
  }
  return out;
}

function walkRefs(node: Node, defaultSheet: string | undefined, out: ExtractedRef[]): void {
  switch (node.kind) {
    case 'ref':
      out.push({ kind: 'cell', sheet: node.sheet ?? defaultSheet ?? null, ref: normalizeRef(node.ref) });
      break;
    case 'range':
      out.push({
        kind: 'range',
        sheet: node.sheet ?? defaultSheet ?? null,
        ref: `${normalizeRef(node.from)}:${normalizeRef(node.to)}`,
      });
      break;
    case 'name': {
      const upper = node.name.toUpperCase();
      if (upper !== 'TRUE' && upper !== 'FALSE') {
        out.push({ kind: 'name', sheet: null, ref: node.name });
      }
      break;
    }
    case 'func':
      for (const arg of node.args) walkRefs(arg, defaultSheet, out);
      break;
    case 'unary':
    case 'percent':
      walkRefs(node.expr, defaultSheet, out);
      break;
    case 'binary':
      walkRefs(node.left, defaultSheet, out);
      walkRefs(node.right, defaultSheet, out);
      break;
    default:
      // number / string / boolean / error / missing は参照を含まない
      break;
  }
}

/**
 * AST から参照を再帰的に抽出する。
 * sheet は参照側のシート指定を優先し、無ければ defaultSheet、それも無ければ null。
 */
export function extractRefs(node: Node, defaultSheet?: string): ExtractedRef[] {
  const out: ExtractedRef[] = [];
  walkRefs(node, defaultSheet, out);
  return out;
}

/**
 * セル一覧から依存グラフを構築する。
 * - 範囲は個々のセルに展開する
 * - 名前付き範囲は allRefs に残すが precedents には含めない
 */
export function buildDependencyGraph(
  cells: { sheet: string; ref: string; formula: string }[],
): DependencyGraph {
  const precedents = new Map<string, string[]>();
  const dependents = new Map<string, string[]>();
  const allRefs = new Map<string, ExtractedRef[]>();

  for (const cell of cells) {
    const key = cellKey(cell.sheet, normalizeRef(cell.ref));
    const node = parseFormula(cell.formula);
    const refs = extractRefs(node, cell.sheet);
    allRefs.set(key, refs);

    const targets: string[] = [];
    for (const r of refs) {
      if (r.kind === 'cell') {
        targets.push(cellKey(r.sheet ?? cell.sheet, r.ref));
      } else if (r.kind === 'range') {
        const sheet = r.sheet ?? cell.sheet;
        for (const ref of expandRange(r.ref)) {
          targets.push(cellKey(sheet, ref));
        }
      }
      // name は展開できないため precedents には含めない
    }

    const unique = [...new Set(targets)];
    precedents.set(key, unique);

    for (const target of unique) {
      let list = dependents.get(target);
      if (!list) {
        list = [];
        dependents.set(target, list);
      }
      if (!list.includes(key)) list.push(key);
    }
  }

  return { precedents, dependents, allRefs };
}

/**
 * 依存グラフの強連結成分 (SCC) のうち、サイクルを含むもの (自己参照を含む) を返す。
 * 各成分内のノードと成分自体はソートして決定的な順序にする。
 */
export function findCircularReferences(
  graph: Pick<DependencyGraph, 'precedents' | 'dependents'>,
): string[][] {
  // 隣接リスト (依存先方向) を構築
  const adj = new Map<string, string[]>();
  const ensure = (n: string): string[] => {
    let list = adj.get(n);
    if (!list) {
      list = [];
      adj.set(n, list);
    }
    return list;
  };

  for (const [from, tos] of graph.precedents) {
    const list = ensure(from);
    for (const to of tos) {
      ensure(to);
      if (!list.includes(to)) list.push(to);
    }
  }
  for (const [from, tos] of graph.dependents) {
    ensure(from);
    for (const to of tos) ensure(to);
  }

  const nodes = [...adj.keys()];

  // 1 回目の DFS: 終了順 (postorder) を得る
  const visited = new Set<string>();
  const order: string[] = [];
  for (const start of nodes) {
    if (visited.has(start)) continue;
    visited.add(start);
    const stack: { node: string; index: number }[] = [{ node: start, index: 0 }];
    while (stack.length > 0) {
      const top = stack[stack.length - 1]!;
      const neighbors = adj.get(top.node) ?? [];
      if (top.index < neighbors.length) {
        const next = neighbors[top.index]!;
        top.index++;
        if (!visited.has(next)) {
          visited.add(next);
          stack.push({ node: next, index: 0 });
        }
      } else {
        order.push(top.node);
        stack.pop();
      }
    }
  }

  // 逆グラフ
  const radj = new Map<string, string[]>();
  for (const [from, tos] of adj) {
    for (const to of tos) {
      let list = radj.get(to);
      if (!list) {
        list = [];
        radj.set(to, list);
      }
      list.push(from);
    }
  }

  // 2 回目の DFS: 終了順の逆順で逆グラフをたどり SCC を集める
  const assigned = new Set<string>();
  const components: string[][] = [];
  for (let i = order.length - 1; i >= 0; i--) {
    const start = order[i]!;
    if (assigned.has(start)) continue;
    const component: string[] = [];
    const stack: string[] = [start];
    assigned.add(start);
    while (stack.length > 0) {
      const n = stack.pop()!;
      component.push(n);
      for (const prev of radj.get(n) ?? []) {
        if (!assigned.has(prev)) {
          assigned.add(prev);
          stack.push(prev);
        }
      }
    }
    components.push(component);
  }

  const cycles = components.filter((component) => {
    if (component.length > 1) return true;
    const only = component[0]!;
    return (adj.get(only) ?? []).includes(only);
  });

  for (const component of cycles) component.sort();
  cycles.sort((a, b) => a.join('\u0000').localeCompare(b.join('\u0000')));
  return cycles;
}
