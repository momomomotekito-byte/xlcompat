/**
 * 式の評価器。
 *
 * スプレッドシート全体の再計算グラフは持たず、「1 つのセルを評価する」
 * 純粋な関数として実装する。循環参照は呼び出し側で検出する。
 */
import { parseFormula } from './parser.js';
import { parseRef, formatRef, normalizeRef } from './sheet.js';
import { Workbook } from './workbook.js';
import { resolveTableSelection } from './table.js';
import { ERR, isError, parseErrorLiteral, toNumber, toText, XlError } from './value.js';
/** 参照を返す関数 (Excel の INDEX/OFFSET/INDIRECT/CHOOSE) */
const REFERENCE_FUNCTIONS = new Set(['INDEX', 'OFFSET', 'INDIRECT', 'CHOOSE']);
function resolveSheet(name, ctx) {
    if (name === undefined)
        return ctx.sheet;
    return ctx.workbook?.getSheet(name);
}
/** Excel の範囲 (行 1..1048576, 列 A..XFD) に収まっているか */
function inBounds(ref) {
    try {
        const { col, row } = parseRef(ref);
        return col >= 0 && col <= 16383 && row >= 0 && row <= 1048575;
    }
    catch {
        return false;
    }
}
/**
 * LET(name1, value1, ..., calculation)
 * 引数を左から評価してローカルに束縛し、最後の式を評価する。
 */
function evalLet(args, ctx) {
    if (args.length < 3 || args.length % 2 === 0)
        return ERR.VALUE();
    const locals = new Map(ctx.locals ?? []);
    const localLambdas = new Map(ctx.localLambdas ?? []);
    const scope = { ...ctx, locals, localLambdas };
    for (let i = 0; i + 1 < args.length - 1; i += 2) {
        const nameNode = args[i];
        if (nameNode.kind !== 'name')
            return ERR.VALUE();
        const valueNode = args[i + 1];
        const key = nameNode.name.toUpperCase();
        // LAMBDA は関数値として束縛する (値に変換できないため)
        if (valueNode.kind === 'func' && valueNode.name === 'LAMBDA') {
            localLambdas.set(key, valueNode.args);
        }
        else {
            locals.set(key, evaluate(valueNode, scope));
        }
    }
    return evaluate(args[args.length - 1], scope);
}
// ---------------------------------------------------------------------------
// LAMBDA と高階関数
// ---------------------------------------------------------------------------
/** LAMBDA(param1, ..., body) を引数に適用する */
function evalLambda(params, argValues, ctx) {
    if (params.length < 1)
        return ERR.VALUE();
    const nParams = params.length - 1;
    if (argValues.length !== nParams)
        return ERR.VALUE();
    const locals = new Map(ctx.locals ?? []);
    for (let i = 0; i < nParams; i++) {
        const p = params[i];
        if (p.kind !== 'name')
            return ERR.VALUE();
        locals.set(p.name.toUpperCase(), argValues[i]);
    }
    return evaluate(params[params.length - 1], { ...ctx, locals });
}
function asMatrix(v) {
    return isRange(v) ? v : [v];
}
function scalarOf(v) {
    if (!isRange(v))
        return v;
    return v[0]?.[0] ?? null;
}
function lambdaParams(node) {
    if (!node || node.kind !== 'func' || node.name !== 'LAMBDA')
        return ERR.VALUE();
    return node.args;
}
function evalMap(args, ctx) {
    if (args.length < 2)
        return ERR.VALUE();
    const arr = asMatrix(evaluate(args[0], ctx));
    const params = lambdaParams(args[1]);
    if (isError(params))
        return params;
    const out = [];
    for (const row of arr) {
        out.push(row.map((cell) => scalarOf(evalLambda(params, [cell], ctx))));
    }
    return out;
}
function evalReduce(args, ctx) {
    if (args.length < 3)
        return ERR.VALUE();
    let acc = evaluate(args[0], ctx);
    const arr = asMatrix(evaluate(args[1], ctx));
    const params = lambdaParams(args[2]);
    if (isError(params))
        return params;
    for (const row of arr) {
        for (const cell of row) {
            acc = evalLambda(params, [scalarOf(acc), cell], ctx);
            if (isRange(acc))
                acc = scalarOf(acc);
            if (isError(acc))
                return acc;
        }
    }
    return acc;
}
function evalScan(args, ctx) {
    if (args.length < 3)
        return ERR.VALUE();
    let acc = evaluate(args[0], ctx);
    const arr = asMatrix(evaluate(args[1], ctx));
    const params = lambdaParams(args[2]);
    if (isError(params))
        return params;
    const out = [];
    for (const row of arr) {
        const outRow = [];
        for (const cell of row) {
            acc = evalLambda(params, [scalarOf(acc), cell], ctx);
            if (isRange(acc))
                acc = scalarOf(acc);
            if (isError(acc))
                return acc;
            outRow.push(acc);
        }
        out.push(outRow);
    }
    return out;
}
function evalByRow(args, ctx) {
    if (args.length < 2)
        return ERR.VALUE();
    const arr = asMatrix(evaluate(args[0], ctx));
    const params = lambdaParams(args[1]);
    if (isError(params))
        return params;
    // 行は 1 行の範囲として渡す (SUM などが範囲として扱えるように)
    return arr.map((row) => [scalarOf(evalLambda(params, [[row]], ctx))]);
}
function evalByCol(args, ctx) {
    if (args.length < 2)
        return ERR.VALUE();
    const arr = asMatrix(evaluate(args[0], ctx));
    const params = lambdaParams(args[1]);
    if (isError(params))
        return params;
    const width = maxRowLen(arr);
    const cols = [];
    for (let c = 0; c < width; c++) {
        const col = arr.map((row) => [row[c] ?? null]);
        cols.push(scalarOf(evalLambda(params, [col], ctx)));
    }
    return [cols];
}
function evalMakeArray(args, ctx) {
    if (args.length < 3)
        return ERR.VALUE();
    const rows = toNumber(firstOf(evaluate(args[0], ctx)));
    if (isError(rows))
        return rows;
    const cols = toNumber(firstOf(evaluate(args[1], ctx)));
    if (isError(cols))
        return cols;
    const params = lambdaParams(args[2]);
    if (isError(params))
        return params;
    const out = [];
    for (let r = 1; r <= rows; r++) {
        const row = [];
        for (let c = 1; c <= cols; c++)
            row.push(scalarOf(evalLambda(params, [r, c], ctx)));
        out.push(row);
    }
    return out;
}
const LAZY_FUNCTIONS = new Map([
    ['MAP', evalMap],
    ['REDUCE', evalReduce],
    ['SCAN', evalScan],
    ['BYROW', evalByRow],
    ['BYCOL', evalByCol],
    ['MAKEARRAY', evalMakeArray],
    ['INDIRECT', evalIndirect],
    ['FORMULATEXT', evalFormulaText],
    ['GETPIVOTDATA', () => ERR.REF()],
    ['OFFSET', evalOffset],
    ['SHEET', evalSheet],
    ['SHEETS', evalSheets],
]);
/** SHEET([value]): 現在のシート番号 (1 始まり) */
function evalSheet(_args, ctx) {
    if (!ctx.workbook)
        return 1;
    const names = ctx.workbook.sheetNames();
    const idx = names.findIndex((n) => n.toUpperCase() === ctx.sheet.name.toUpperCase());
    return idx < 0 ? 1 : idx + 1;
}
/** SHEETS([reference]): ブック内のシート数 */
function evalSheets(args, ctx) {
    if (args[0] !== undefined)
        return 1; // 参照の指すシート数は近似
    return ctx.workbook ? ctx.workbook.sheetNames().length : 1;
}
/** OFFSET(reference, rows, cols, [height], [width]): 参照を移動した範囲を返す */
function evalOffset(args, ctx) {
    const refNode = args[0];
    if (!refNode || (refNode.kind !== 'ref' && refNode.kind !== 'range'))
        return ERR.VALUE();
    const from = refNode.kind === 'ref' ? refNode.ref : refNode.from;
    const to = refNode.kind === 'ref' ? refNode.ref : refNode.to;
    const a = parseRef(from);
    const b = parseRef(to);
    const r0 = Math.min(a.row, b.row), r1 = Math.max(a.row, b.row);
    const c0 = Math.min(a.col, b.col), c1 = Math.max(a.col, b.col);
    const rows = toNumber(firstOf(evaluate(args[1] ?? { kind: 'missing' }, ctx)));
    if (isError(rows))
        return rows;
    const cols = toNumber(firstOf(evaluate(args[2] ?? { kind: 'missing' }, ctx)));
    if (isError(cols))
        return cols;
    const height = args[3] === undefined ? r1 - r0 + 1 : toNumber(firstOf(evaluate(args[3], ctx)));
    if (isError(height))
        return height;
    const width = args[4] === undefined ? c1 - c0 + 1 : toNumber(firstOf(evaluate(args[4], ctx)));
    if (isError(width))
        return width;
    const nr0 = r0 + Math.trunc(rows);
    const nc0 = c0 + Math.trunc(cols);
    const nr1 = nr0 + Math.trunc(height) - 1;
    const nc1 = nc0 + Math.trunc(width) - 1;
    if (nr0 < 0 || nc0 < 0 || nr1 < nr0 || nc1 < nc0)
        return ERR.REF();
    if (nr0 === nr1 && nc0 === nc1)
        return ctx.sheet.get(formatRef(nc0, nr0));
    return ctx.sheet.getRange(formatRef(nc0, nr0), formatRef(nc1, nr1));
}
/** INDIRECT(ref_text, [a1]): 文字列を参照として評価する */
function evalIndirect(args, ctx) {
    const textVal = firstOf(evaluate(args[0] ?? { kind: 'missing' }, ctx));
    if (textVal instanceof XlError)
        return textVal;
    const text = toText(textVal).trim();
    if (text === '')
        return ERR.REF();
    // a1 モード (既定)。R1C1 は未対応。
    if (args[1] !== undefined) {
        const a1Arg = firstOf(evaluate(args[1], ctx));
        if (!(a1Arg instanceof XlError)) {
            const isA1 = typeof a1Arg === 'boolean' ? a1Arg : toNumber(a1Arg) !== 0;
            if (!isA1)
                return ERR.REF();
        }
    }
    let sheet = ctx.sheet;
    let refText = text;
    const bang = text.lastIndexOf('!');
    if (bang >= 0) {
        const sheetName = text.slice(0, bang).replace(/^'+|'+$/g, '');
        sheet = ctx.workbook?.getSheet(sheetName) ?? ctx.sheet;
        refText = text.slice(bang + 1);
    }
    if (refText.includes(':')) {
        const [from, to] = refText.split(':');
        if (!from || !to)
            return ERR.REF();
        return sheet.getRange(from, to);
    }
    return sheet.get(refText);
}
/** FORMULATEXT(reference): 参照先セルの式を文字列で返す */
function evalFormulaText(args, ctx) {
    const arg = args[0];
    if (!arg)
        return ERR.NA();
    if (arg.kind === 'ref') {
        const f = ctx.sheet.getFormula(arg.ref);
        return f === undefined ? ERR.NA() : f;
    }
    if (arg.kind === 'range') {
        const f = ctx.sheet.getFormula(arg.from);
        return f === undefined ? ERR.NA() : f;
    }
    return ERR.NA();
}
export function isRange(v) {
    return Array.isArray(v);
}
/** 範囲を 1 次元に平坦化 */
export function flatten(v) {
    if (!isRange(v))
        return [v];
    const out = [];
    for (const row of v)
        for (const cell of row)
            out.push(cell);
    return out;
}
/** 範囲の左上のセル（暗黙的な交差の簡易版） */
export function firstOf(v) {
    if (!isRange(v))
        return v;
    return v[0]?.[0] ?? null;
}
export function evaluate(node, ctx) {
    switch (node.kind) {
        case 'number':
            return node.value;
        case 'string':
            return node.value;
        case 'boolean':
            return node.value;
        case 'error':
            return parseErrorLiteral(node.code) ?? ERR.NAME();
        case 'missing':
            return null;
        case 'ref': {
            if (node.book !== undefined) {
                const v = ctx.workbook?.getExternalValue(node.book, node.sheet, node.ref);
                return v === undefined ? ERR.REF() : v;
            }
            if (!inBounds(node.ref))
                return ERR.REF();
            const sheet = resolveSheet(node.sheet, ctx);
            return sheet ? sheet.get(node.ref) : ERR.REF();
        }
        case 'range': {
            if (node.book !== undefined)
                return ERR.REF(); // 外部ブックの範囲は未対応
            if (!inBounds(node.from) || !inBounds(node.to))
                return ERR.REF();
            const sheet = resolveSheet(node.sheet, ctx);
            return sheet ? sheet.getRange(node.from, node.to) : ERR.REF();
        }
        case 'structured': {
            const def = ctx.workbook?.getTable(node.table);
            if (!def)
                return ERR.NAME();
            const target = resolveTableSelection(def, node.selector);
            if (!target)
                return ERR.REF();
            const sheet = ctx.workbook?.getSheet(def.sheet);
            return sheet ? sheet.getRange(target.from, target.to) : ERR.REF();
        }
        case 'array':
            // 各要素はスカラー化する (要素が範囲になることは通常ない)
            return node.rows.map((row) => row.map((cell) => firstOf(evaluate(cell, ctx))));
        case 'spill': {
            // 簡易実装: 参照範囲をそのまま返す。単一セルなら 1x1 の範囲。
            const v = evaluate(node.ref, ctx);
            return isRange(v) ? v : [[v]];
        }
        case 'implicit':
            // 簡易実装: 範囲の左上を返す
            return firstOf(evaluate(node.expr, ctx));
        case 'name': {
            const up = node.name.toUpperCase();
            if (up === 'TRUE')
                return true;
            if (up === 'FALSE')
                return false;
            const local = ctx.locals?.get(up);
            if (local !== undefined)
                return local;
            const target = ctx.workbook?.getName(node.name);
            if (target !== undefined)
                return evaluate(parseFormula(target), ctx);
            return ERR.NAME();
        }
        case 'func': {
            if (node.name === 'LET')
                return evalLet(node.args, ctx);
            const lazy = LAZY_FUNCTIONS.get(node.name);
            if (lazy)
                return lazy(node.args, ctx);
            const fn = ctx.functions.get(node.name);
            if (!fn) {
                // LET で束縛された LAMBDA の呼び出し
                const params = ctx.localLambdas?.get(node.name.toUpperCase());
                if (params) {
                    const argValues = node.args.map((a) => evaluate(a, ctx));
                    return evalLambda(params, argValues, ctx);
                }
                return ERR.NAME();
            }
            const args = node.args.map((arg) => evaluate(arg, ctx));
            const meta = node.args.map((arg) => ({
                fromRef: arg.kind === 'ref' ||
                    arg.kind === 'range' ||
                    arg.kind === 'name' ||
                    (arg.kind === 'func' && REFERENCE_FUNCTIONS.has(arg.name)),
                ref: arg.kind === 'ref' ? arg.ref : arg.kind === 'range' ? arg.from : undefined,
            }));
            return fn(args, meta);
        }
        case 'apply': {
            const argValues = node.args.map((a) => evaluate(a, ctx));
            if (node.callee.kind === 'func' && node.callee.name === 'LAMBDA') {
                return evalLambda(node.callee.args, argValues, ctx);
            }
            if (node.callee.kind === 'name') {
                const params = ctx.localLambdas?.get(node.callee.name.toUpperCase());
                if (params)
                    return evalLambda(params, argValues, ctx);
            }
            return ERR.VALUE();
        }
        case 'unary': {
            const v = firstOf(evaluate(node.expr, ctx));
            if (isError(v))
                return v;
            if (node.op === '+')
                return v;
            const n = toNumber(v);
            return isError(n) ? n : -n;
        }
        case 'percent': {
            const v = firstOf(evaluate(node.expr, ctx));
            if (isError(v))
                return v;
            const n = toNumber(v);
            return isError(n) ? n : n / 100;
        }
        case 'binary': {
            // 左深のチェーンを反復で評価する (長い数式でのスタックオーバーフロー防止)
            const chain = [];
            let n = node;
            while (n.kind === 'binary') {
                chain.push(n);
                n = n.left;
            }
            let acc = evaluate(n, ctx);
            for (let i = chain.length - 1; i >= 0; i--) {
                const b = chain[i];
                if (b.kind !== 'binary')
                    break;
                acc = evalBinary(b.op, acc, evaluate(b.right, ctx));
            }
            return acc;
        }
    }
}
function evalBinary(op, leftArg, rightArg) {
    // 配列演算: 範囲が絡む演算は要素ごとに計算する (ブロードキャスト)
    if (isRange(leftArg) || isRange(rightArg)) {
        return broadcast(op, leftArg, rightArg);
    }
    const left = leftArg;
    const right = rightArg;
    switch (op) {
        case '&':
            if (isError(left))
                return left;
            if (isError(right))
                return right;
            return toText(left) + toText(right);
        case '=':
        case '<>':
        case '<':
        case '>':
        case '<=':
        case '>=': {
            if (isError(left))
                return left;
            if (isError(right))
                return right;
            const cmp = compare(left, right);
            switch (op) {
                case '=': return cmp === 0;
                case '<>': return cmp !== 0;
                case '<': return cmp < 0;
                case '>': return cmp > 0;
                case '<=': return cmp <= 0;
                case '>=': return cmp >= 0;
            }
            return ERR.VALUE();
        }
        default: {
            // ^ は 0 乗の特例があるので数値化の前に指数を見る
            if (op === '^') {
                // Excel は左辺のエラーを優先する
                if (isError(left))
                    return left;
                const bb0 = typeof right === 'number' ? right : undefined;
                const aa = toNumber(left);
                if (isError(aa))
                    return bb0 === 0 ? 1 : aa; // "abc"^0 = 1
                if (isError(right))
                    return right;
                const bb = toNumber(right);
                if (isError(bb))
                    return bb;
                if (aa === 0 && bb === 0)
                    return ERR.NUM();
                if (bb === 0)
                    return 1;
                if (aa === 0 && bb < 0)
                    return ERR.DIV0();
                // Excel は負数の非整数乗を、指数の有理数近似の分母が奇数のときだけ符号付きで返す
                // (0.2=1/5 は OK、0.5=1/2 は #NUM!)
                if (aa < 0 && !Number.isInteger(bb)) {
                    if (rationalDenominator(bb) % 2 === 0)
                        return ERR.NUM();
                    return -Math.pow(-aa, bb);
                }
                const r = Math.pow(aa, bb);
                return Number.isNaN(r) || !Number.isFinite(r) ? ERR.NUM() : r;
            }
            const a = toNumber(left);
            if (isError(a))
                return a;
            const b = toNumber(right);
            if (isError(b))
                return b;
            switch (op) {
                case '+': {
                    const r = a + b;
                    return Number.isFinite(r) ? r : ERR.NUM();
                }
                case '-': {
                    const r = a - b;
                    return Number.isFinite(r) ? r : ERR.NUM();
                }
                case '*': {
                    const r = a * b;
                    return Number.isFinite(r) ? r : ERR.NUM();
                }
                case '/': {
                    const r = a / b;
                    return b === 0 ? ERR.DIV0() : Number.isFinite(r) ? r : ERR.NUM();
                }
            }
            return ERR.VALUE();
        }
    }
}
/**
 * Excel の比較順序: 数値 < 文字列 < 論理値。
 * 同一型なら通常比較。空セルは 0 / "" / FALSE として振る舞う。
 */
export function compare(a, b) {
    const rank = (v) => {
        if (typeof v === 'number' || v === null)
            return 0;
        if (typeof v === 'string')
            return 1;
        if (typeof v === 'boolean')
            return 2;
        return 0;
    };
    const ra = rank(a);
    const rb = rank(b);
    if (ra !== rb)
        return ra - rb;
    if (ra === 0) {
        const na = a === null ? 0 : a;
        const nb = b === null ? 0 : b;
        return na === nb ? 0 : na < nb ? -1 : 1;
    }
    if (ra === 1) {
        const sa = a === null ? '' : String(a).toUpperCase();
        const sb = b === null ? '' : String(b).toUpperCase();
        return sa === sb ? 0 : sa < sb ? -1 : 1;
    }
    const ba = a === null ? false : a;
    const bb = b === null ? false : b;
    return ba === bb ? 0 : ba ? 1 : -1;
}
/** 実数の連分数展開から最良有理近似の分母を返す。 */
function rationalDenominator(x, maxDen = 1000) {
    let h1 = 1, h0 = 0, k1 = 0, k0 = 1;
    let b = x;
    for (let i = 0; i < 64; i++) {
        const a = Math.floor(b);
        const h2 = a * h1 + h0;
        const k2 = a * k1 + k0;
        if (k2 > maxDen)
            break;
        if (Math.abs(x - h2 / k2) < 1e-12)
            return k2;
        h0 = h1;
        h1 = h2;
        k0 = k1;
        k1 = k2;
        const frac = b - a;
        if (frac === 0)
            break;
        b = 1 / frac;
    }
    return k1;
}
/** 2 次元配列の最大行幅 (Math.max(...spread) は巨大配列でスタック超過する) */
function maxRowLen(rows) {
    let max = 0;
    for (const r of rows)
        if (r.length > max)
            max = r.length;
    return max;
}
function elementAt(v, r, c) {
    if (!isRange(v))
        return v;
    const row = v[r];
    if (!row)
        return ERR.NA();
    return row[c] ?? ERR.NA();
}
/** 範囲が絡む演算を要素ごとに計算する (スカラーはブロードキャスト)。 */
function broadcast(op, a, b) {
    const ra = isRange(a) ? a.length : 1;
    const rb = isRange(b) ? b.length : 1;
    const ca = isRange(a) ? maxRowLen(a) : 1;
    const cb = isRange(b) ? maxRowLen(b) : 1;
    const rows = Math.max(ra, rb);
    const cols = Math.max(ca, cb);
    const out = [];
    for (let r = 0; r < rows; r++) {
        const row = [];
        for (let c = 0; c < cols; c++) {
            const v = evalBinary(op, elementAt(a, r, c), elementAt(b, r, c));
            row.push(isRange(v) ? (v[0]?.[0] ?? null) : v);
        }
        out.push(row);
    }
    return out;
}
/** 循環参照検出付きでワークブックを再計算する */
export class WorkbookEvaluator {
    workbook;
    functions;
    rawCache = new Map();
    astCache = new Map();
    stack = new Set();
    /** 前回のスピルで書き込んだセル ("SHEET!A1" -> ["A1","B1",...]) */
    lastSpill = new Map();
    constructor(source, functions) {
        if (source instanceof Workbook) {
            this.workbook = source;
        }
        else {
            this.workbook = new Workbook();
            this.workbook.addExistingSheet(source);
        }
        this.functions = functions;
    }
    /**
     * 全シートの数式セルを再計算し、値を書き戻す。
     * 配列を返す式はスピルして隣接セルに展開する (動的配列)。
     */
    recalcAll() {
        // 前回のスピル結果をクリアして冪等にする
        for (const [key, refs] of this.lastSpill) {
            const sheetName = key.slice(0, key.indexOf('!'));
            const sheet = this.workbook.getSheet(sheetName);
            if (!sheet)
                continue;
            for (const r of refs) {
                if (sheet.getFormula(r) === undefined)
                    sheet.set(r, null);
            }
        }
        this.lastSpill.clear();
        this.rawCache.clear();
        let errors = 0;
        for (const name of this.workbook.sheetNames()) {
            const sheet = this.workbook.getSheet(name);
            for (const [ref] of sheet.formulaEntries()) {
                const raw = this.getValueRaw(name, ref);
                if (isRange(raw)) {
                    const { col, row } = parseRef(ref);
                    const height = raw.length;
                    const width = maxRowLen(raw);
                    // スピル先が塞がっていないか (自分自身と空セルは除く)
                    let blocked = false;
                    for (let dr = 0; dr < height && !blocked; dr++) {
                        for (let dc = 0; dc < width; dc++) {
                            if (dr === 0 && dc === 0)
                                continue;
                            const target = formatRef(col + dc, row + dr);
                            if (sheet.get(target) !== null || sheet.getFormula(target) !== undefined) {
                                blocked = true;
                                break;
                            }
                        }
                    }
                    if (blocked) {
                        sheet.set(ref, new XlError('#SPILL!'));
                        errors++;
                        continue;
                    }
                    const targets = [];
                    for (let dr = 0; dr < height; dr++) {
                        const r = raw[dr];
                        for (let dc = 0; dc < r.length; dc++) {
                            const target = formatRef(col + dc, row + dr);
                            if (dr !== 0 || dc !== 0)
                                targets.push(target);
                            sheet.set(target, r[dc] ?? null);
                        }
                    }
                    this.lastSpill.set(`${name.toUpperCase()}!${ref}`, targets);
                }
                else {
                    sheet.set(ref, raw);
                    if (isError(raw))
                        errors++;
                }
            }
        }
        return { errors };
    }
    /** セルの生の評価結果 (範囲を保持する)。 */
    getValueRaw(sheetName, ref) {
        const sheet = this.workbook.getSheet(sheetName);
        if (!sheet)
            return ERR.REF();
        const key = `${sheet.name.toUpperCase()}!${normalizeRef(ref)}`;
        const cached = this.rawCache.get(key);
        if (cached !== undefined)
            return cached;
        // 循環参照: Excel は反復計算が無効なら 0 を表示する
        if (this.stack.has(key))
            return 0;
        this.stack.add(key);
        try {
            let v;
            const formula = sheet.getFormula(ref);
            if (formula !== undefined) {
                // 同じ式を何度も評価するので AST をキャッシュする
                let ast = this.astCache.get(key);
                if (ast === undefined) {
                    ast = parseFormula(formula);
                    this.astCache.set(key, ast);
                }
                v = evaluate(ast, this.contextFor(sheet));
            }
            else {
                v = sheet.get(ref);
            }
            this.rawCache.set(key, v);
            return v;
        }
        finally {
            this.stack.delete(key);
        }
    }
    /** シートのセル値を再計算して返す (範囲は左上)。 */
    getValue(sheetName, ref) {
        const v = this.getValueRaw(sheetName, ref);
        return isRange(v) ? (v[0]?.[0] ?? null) : v;
    }
    /** 単一の式を評価する (アクティブシート上)。 */
    evaluateFormula(formula) {
        const sheet = this.workbook.activeSheet;
        if (!sheet)
            return ERR.REF();
        return firstOf(evaluate(formula, this.contextFor(sheet)));
    }
    ctxCache = new Map();
    contextFor(sheet) {
        const cacheKey = sheet.name.toUpperCase();
        const cached = this.ctxCache.get(cacheKey);
        if (cached !== undefined)
            return cached;
        const self = this;
        const proxy = {
            name: sheet.name,
            get: (ref) => self.getValue(sheet.name, ref),
            getRange: (from, to) => {
                const a = parseRef(from);
                const b = parseRef(to);
                const out = [];
                const r0 = Math.min(a.row, b.row), r1 = Math.max(a.row, b.row);
                const c0 = Math.min(a.col, b.col), c1 = Math.max(a.col, b.col);
                for (let r = r0; r <= r1; r++) {
                    const row = [];
                    for (let c = c0; c <= c1; c++)
                        row.push(self.getValue(sheet.name, formatRef(c, r)));
                    out.push(row);
                }
                return out;
            },
            set: () => {
                throw new Error('read-only context');
            },
            setFormula: () => {
                throw new Error('read-only context');
            },
            getFormula: () => undefined,
            formulaEntries: () => [],
        };
        const ctx = { sheet: proxy, functions: this.functions, workbook: this.workbook };
        this.ctxCache.set(cacheKey, ctx);
        return ctx;
    }
}
export function makeError(code) {
    return code;
}
