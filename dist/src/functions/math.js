/**
 * 数学・統計関数。
 */
import { flatten, isRange, firstOf } from '../evaluator.js';
import { ERR, isError, toNumber, XlError } from '../value.js';
/**
 * 数値引数を集める。
 * 範囲内: 数値のみ採用 (テキスト・論理値・空セルは無視)。
 * 直接引数: 数値化できるものは採用、できないテキストは
 *   セル参照由来なら無視、リテラルなら #VALUE! (Excel の規則)。
 */
function numericArgs(args, meta) {
    const out = [];
    for (let i = 0; i < args.length; i++) {
        const arg = args[i];
        if (isRange(arg)) {
            for (const cell of flatten(arg)) {
                if (typeof cell === 'number')
                    out.push(cell);
            }
            continue;
        }
        if (typeof arg === 'number') {
            out.push(arg);
            continue;
        }
        if (arg === null)
            continue;
        if (arg instanceof XlError)
            return arg;
        if (typeof arg === 'boolean') {
            out.push(arg ? 1 : 0);
            continue;
        }
        const n = toNumber(arg);
        if (isError(n)) {
            // セル参照由来のテキストは無視される (Excel)
            if (meta?.[i]?.fromRef)
                continue;
            return n;
        }
        out.push(n);
    }
    return out;
}
function scalarNum(v) {
    return toNumber(firstOf(v));
}
export const SUM = (args, meta) => {
    const nums = numericArgs(args, meta);
    if (isError(nums))
        return nums;
    return nums.reduce((a, b) => a + b, 0);
};
export const PRODUCT = (args, meta) => {
    const nums = numericArgs(args, meta);
    if (isError(nums))
        return nums;
    return nums.reduce((a, b) => a * b, 1);
};
export const AVERAGE = (args, meta) => {
    const nums = numericArgs(args, meta);
    if (isError(nums))
        return nums;
    if (nums.length === 0)
        return ERR.DIV0();
    return nums.reduce((a, b) => a + b, 0) / nums.length;
};
export const MIN = (args, meta) => {
    const nums = numericArgs(args, meta);
    if (isError(nums))
        return nums;
    return nums.length === 0 ? 0 : Math.min(...nums);
};
export const MAX = (args, meta) => {
    const nums = numericArgs(args, meta);
    if (isError(nums))
        return nums;
    return nums.length === 0 ? 0 : Math.max(...nums);
};
export const COUNT = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return 0;
    return nums.length;
};
export const COUNTA = (args) => {
    let n = 0;
    for (const arg of args) {
        if (isRange(arg)) {
            for (const cell of flatten(arg))
                if (cell !== null)
                    n++;
        }
        else if (arg !== null) {
            n++;
        }
    }
    return n;
};
export const ABS = (args) => {
    const x = scalarNum(args[0] ?? null);
    return isError(x) ? x : Math.abs(x);
};
export const SIGN = (args) => {
    const x = scalarNum(args[0] ?? null);
    return isError(x) ? x : Math.sign(x);
};
export const INT = (args) => {
    const x = scalarNum(args[0] ?? null);
    return isError(x) ? x : Math.floor(x);
};
export const TRUNC = (args) => {
    const x = scalarNum(args[0] ?? null);
    if (isError(x))
        return x;
    const d = args[1] === undefined ? 0 : scalarNum(args[1]);
    if (isError(d))
        return d;
    const f = Math.pow(10, d);
    return Math.trunc(x * f) / f;
};
export const MOD = (args) => {
    const n = scalarNum(args[0] ?? null);
    const d = scalarNum(args[1] ?? null);
    if (isError(n))
        return n;
    if (isError(d))
        return d;
    if (d === 0)
        return ERR.DIV0();
    return n - d * Math.floor(n / d);
};
export const POWER = (args) => {
    const a = scalarNum(args[0] ?? null);
    const b = scalarNum(args[1] ?? null);
    if (isError(a))
        return a;
    if (isError(b))
        return b;
    if (a === 0 && b === 0)
        return ERR.NUM();
    if (a === 0 && b < 0)
        return ERR.DIV0();
    const r = Math.pow(a, b);
    return Number.isNaN(r) || !Number.isFinite(r) ? ERR.NUM() : r;
};
export const SQRT = (args) => {
    const x = scalarNum(args[0] ?? null);
    if (isError(x))
        return x;
    return x < 0 ? ERR.NUM() : Math.sqrt(x);
};
function roundTo(x, digits, mode) {
    const f = Math.pow(10, digits);
    const scaled = x * f;
    const eps = Math.abs(scaled) * Number.EPSILON * 4;
    const a = Math.abs(scaled);
    switch (mode) {
        case 'half':
            return (Math.sign(scaled) * Math.round(a + eps)) / f;
        case 'up':
            return (Math.sign(scaled) * Math.ceil(a - eps)) / f;
        case 'down':
            return (Math.sign(scaled) * Math.floor(a + eps)) / f;
    }
}
function roundingArgs(args) {
    const x = scalarNum(args[0] ?? null);
    if (isError(x))
        return x;
    const d = args[1] === undefined ? 0 : scalarNum(args[1]);
    if (isError(d))
        return d;
    return { x, d: Math.trunc(d) };
}
export const ROUND = (args) => {
    const a = roundingArgs(args);
    return isError(a) ? a : roundTo(a.x, a.d, 'half');
};
export const ROUNDUP = (args) => {
    const a = roundingArgs(args);
    return isError(a) ? a : roundTo(a.x, a.d, 'up');
};
export const ROUNDDOWN = (args) => {
    const a = roundingArgs(args);
    return isError(a) ? a : roundTo(a.x, a.d, 'down');
};
export const PI = () => Math.PI;
export const MATH_FUNCTIONS = {
    SUM, PRODUCT, AVERAGE, MIN, MAX, COUNT, COUNTA,
    ABS, SIGN, INT, TRUNC, MOD, POWER, SQRT,
    ROUND, ROUNDUP, ROUNDDOWN, PI,
};
