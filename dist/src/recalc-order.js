/**
 * 依存関係を考慮した再計算順序の決定。
 *
 * - planRecalc: 依存グラフを構築し、循環 (強連結成分) を除外して
 *   トポロジカルソート (Kahn 法) した計算順を返す。揮発性関数を含むセルも検出する。
 * - dirtyCells: 変更されたセルに依存するセルを推移的に集め、計算順で返す。
 *
 * キーは "SHEET!A1" 形式 (deps.ts と同じ規約: シート名は保持、セル参照は大文字化)。
 */
import { parseFormula } from './parser.js';
import { buildDependencyGraph, findCircularReferences } from './deps.js';
/** 毎回再計算が必要になる関数名。 */
const VOLATILE_FUNCTIONS = new Set([
    'RAND',
    'RANDBETWEEN',
    'NOW',
    'TODAY',
    'OFFSET',
    'INDIRECT',
    'CELL',
    'INFO',
]);
/** $ を除去して大文字化する ("$a$1" -> "A1")。 */
function normalizeRef(ref) {
    return ref.replace(/\$/g, '').toUpperCase();
}
/** セルキーを作る ("Sheet1", "A1") -> "Sheet1!A1"。 */
function cellKey(sheet, ref) {
    return `${sheet}!${normalizeRef(ref)}`;
}
/** AST を再帰的に走査して関数呼び出し名を集める。 */
function collectFunctionNames(node, out) {
    switch (node.kind) {
        case 'func':
            out.add(node.name.toUpperCase());
            for (const arg of node.args)
                collectFunctionNames(arg, out);
            break;
        case 'apply':
            collectFunctionNames(node.callee, out);
            for (const arg of node.args)
                collectFunctionNames(arg, out);
            break;
        case 'unary':
        case 'percent':
            collectFunctionNames(node.expr, out);
            break;
        case 'binary':
            collectFunctionNames(node.left, out);
            collectFunctionNames(node.right, out);
            break;
        default:
            // number / string / boolean / error / ref / range / name / structured / missing
            break;
    }
}
/** 式に揮発性関数の呼び出しが含まれるか。 */
function isVolatileFormula(formula) {
    const names = new Set();
    collectFunctionNames(parseFormula(formula), names);
    for (const name of names) {
        if (VOLATILE_FUNCTIONS.has(name))
            return true;
    }
    return false;
}
/**
 * plan に依存グラフを結びつける内部ストア。
 * 公開インターフェースを汚さずに dirtyCells へ依存情報を渡す。
 */
const dependentsByPlan = new WeakMap();
/**
 * セル一覧から再計算プランを決定する。
 * 循環セルは order から除外し circular に入れる。揮発性セルは依存関係を守りつつ
 * 可能な限り order の末尾に置く (同じ条件なら入力順)。
 */
export function planRecalc(cells) {
    const graph = buildDependencyGraph(cells);
    const circular = findCircularReferences(graph);
    const circularSet = new Set();
    for (const component of circular) {
        for (const cell of component)
            circularSet.add(cell);
    }
    // 入力順を保ったままセルキーを重複除去し、揮発性セルを判定する
    const keys = [];
    const position = new Map();
    const volatileSet = new Set();
    for (const cell of cells) {
        const key = cellKey(cell.sheet, cell.ref);
        if (position.has(key))
            continue;
        position.set(key, keys.length);
        keys.push(key);
        if (isVolatileFormula(cell.formula))
            volatileSet.add(key);
    }
    const nodeSet = new Set(keys);
    // Kahn 法用の隣接リスト (依存先 -> 依存元) と入次数
    const indegree = new Map();
    const next = new Map();
    for (const key of keys)
        indegree.set(key, 0);
    for (const key of keys) {
        if (circularSet.has(key))
            continue;
        const precedents = graph.precedents.get(key) ?? [];
        const seen = new Set();
        for (const p of precedents) {
            if (!nodeSet.has(p) || circularSet.has(p) || seen.has(p))
                continue;
            seen.add(p);
            indegree.set(key, (indegree.get(key) ?? 0) + 1);
            let list = next.get(p);
            if (!list) {
                list = [];
                next.set(p, list);
            }
            list.push(key);
        }
    }
    // 準備完了ノードの優先順: 非揮発性を先、同一なら入力順
    const compare = (a, b) => {
        const va = volatileSet.has(a) ? 1 : 0;
        const vb = volatileSet.has(b) ? 1 : 0;
        if (va !== vb)
            return va - vb;
        return (position.get(a) ?? 0) - (position.get(b) ?? 0);
    };
    const ready = [];
    for (const key of keys) {
        if (circularSet.has(key))
            continue;
        if ((indegree.get(key) ?? 0) === 0)
            ready.push(key);
    }
    ready.sort(compare);
    const order = [];
    while (ready.length > 0) {
        const key = ready.shift();
        order.push(key);
        for (const dependent of next.get(key) ?? []) {
            const remaining = (indegree.get(dependent) ?? 0) - 1;
            indegree.set(dependent, remaining);
            if (remaining === 0) {
                // ソート済みの ready に優先順を保って挿入する
                let lo = 0;
                let hi = ready.length;
                while (lo < hi) {
                    const mid = (lo + hi) >> 1;
                    if (compare(ready[mid], dependent) <= 0)
                        lo = mid + 1;
                    else
                        hi = mid;
                }
                ready.splice(lo, 0, dependent);
            }
        }
    }
    const volatile = keys.filter((key) => volatileSet.has(key) && !circularSet.has(key));
    const plan = { order, circular, volatile };
    dependentsByPlan.set(plan, graph.dependents);
    return plan;
}
/**
 * changed のセルに依存するセルを推移的に集め、order の順で返す。
 * changed 自身は (別の changed に依存していない限り) 再計算対象には含めない。
 */
export function dirtyCells(plan, changed) {
    const dependents = dependentsByPlan.get(plan);
    if (!dependents) {
        // 依存情報が無い plan (外部で組み立てられた等) では安全側に全再計算を返す
        const changedSet = new Set(changed);
        return plan.order.filter((key) => !changedSet.has(key));
    }
    const dirty = new Set();
    const visited = new Set(changed);
    const queue = [...changed];
    while (queue.length > 0) {
        const current = queue.shift();
        for (const dependent of dependents.get(current) ?? []) {
            if (visited.has(dependent))
                continue;
            visited.add(dependent);
            dirty.add(dependent);
            queue.push(dependent);
        }
    }
    return plan.order.filter((key) => dirty.has(key));
}
