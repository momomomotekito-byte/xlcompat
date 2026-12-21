/**
 * 数学関数 (第 3 弾)。
 *
 *  - 級数・組合せ: SERIESSUM / MULTINOMIAL / COMBINA / PERMUTATIONA
 *  - 丸め: CEILING / FLOOR / CEILING.PRECISE / FLOOR.PRECISE / ISO.CEILING
 *  - 標準正規: GAUSS / PHI
 *  - 乱数: RAND / RANDBETWEEN
 *
 * Excel の規則:
 *  - 範囲: 数値だけを使う (テキスト・論理値・空セルは無視)
 *  - 直接引数: 数値、論理値、数値に変換できるテキストを使う
 *  - エラー値は伝播する
 */
import { firstOf, flatten, isRange } from '../evaluator.js';
import { normalCdf, normalPdf } from '../math-special.js';
import { ERR, isError, toNumber } from '../value.js';
// ---------------------------------------------------------------------------
// 共通ヘルパー
// ---------------------------------------------------------------------------
/** スカラー引数を数値に変換する (範囲なら左上を使う)。 */
function scalarNum(v) {
    return toNumber(firstOf(v ?? null));
}
/**
 * 数値引数を集める。
 * 範囲内は number のみ、直接引数は Excel の暗黙変換に従う。
 */
function collectNumbers(args) {
    const out = [];
    for (const arg of args) {
        if (isRange(arg)) {
            for (const cell of flatten(arg)) {
                if (typeof cell === 'number')
                    out.push(cell);
                else if (isError(cell))
                    return cell;
            }
            continue;
        }
        if (typeof arg === 'number') {
            out.push(arg);
            continue;
        }
        if (arg === null)
            continue;
        if (isError(arg))
            return arg;
        if (typeof arg === 'boolean') {
            out.push(arg ? 1 : 0);
            continue;
        }
        const n = toNumber(arg);
        if (isError(n))
            return n;
        out.push(n);
    }
    return out;
}
/** 浮動小数の誤差を丸める (有効数字 15 桁)。-0 は 0 に正規化する。 */
function clean(x) {
    if (!Number.isFinite(x))
        return x;
    const r = Number.parseFloat(x.toPrecision(15));
    return Object.is(r, -0) ? 0 : r;
}
/** 商を 12 桁に丸めてから整数化する (0.3/0.1 = 2.999... 対策)。 */
function snap(q) {
    if (!Number.isFinite(q))
        return q;
    return Math.round(q * 1e12) / 1e12;
}
/** 二項係数 C(n, k)。n, k は整数。 */
function choose(n, k) {
    if (k < 0 || n < 0 || k > n)
        return 0;
    const kk = Math.min(k, n - k);
    let r = 1;
    for (let i = 1; i <= kk; i++)
        r = (r * (n - kk + i)) / i;
    return Math.round(r);
}
// ---------------------------------------------------------------------------
// 級数・組合せ
// ---------------------------------------------------------------------------
export const SERIESSUM = (args) => {
    const x = scalarNum(args[0]);
    if (isError(x))
        return x;
    const n = scalarNum(args[1]);
    if (isError(n))
        return n;
    const m = scalarNum(args[2]);
    if (isError(m))
        return m;
    const coeffs = collectNumbers(args.slice(3));
    if (isError(coeffs))
        return coeffs;
    let sum = 0;
    for (let i = 0; i < coeffs.length; i++) {
        const term = coeffs[i] * Math.pow(x, n + i * m);
        if (Number.isNaN(term))
            return ERR.NUM();
        sum += term;
    }
    return Number.isFinite(sum) ? sum : ERR.NUM();
};
export const MULTINOMIAL = (args) => {
    const nums = collectNumbers(args);
    if (isError(nums))
        return nums;
    if (nums.some((v) => v < 0))
        return ERR.NUM();
    const ks = nums.map((v) => Math.trunc(v));
    let total = 0;
    let result = 1;
    for (const k of ks) {
        result *= choose(total + k, k);
        total += k;
    }
    return Number.isFinite(result) ? result : ERR.NUM();
};
export const COMBINA = (args) => {
    const n = scalarNum(args[0]);
    if (isError(n))
        return n;
    const k = scalarNum(args[1]);
    if (isError(k))
        return k;
    const ni = Math.trunc(n);
    const ki = Math.trunc(k);
    if (ni < 0 || ki < 0)
        return ERR.NUM();
    if (ki === 0)
        return 1;
    if (ni === 0)
        return 0;
    const r = choose(ni + ki - 1, ki);
    return Number.isFinite(r) ? r : ERR.NUM();
};
export const PERMUTATIONA = (args) => {
    const n = scalarNum(args[0]);
    if (isError(n))
        return n;
    const k = scalarNum(args[1]);
    if (isError(k))
        return k;
    const ni = Math.trunc(n);
    const ki = Math.trunc(k);
    if (ni < 0 || ki < 0)
        return ERR.NUM();
    const r = Math.pow(ni, ki);
    return Number.isFinite(r) ? r : ERR.NUM();
};
// ---------------------------------------------------------------------------
// 丸め
// ---------------------------------------------------------------------------
/** CEILING / FLOOR の 2 引数を取り出す。 */
function pairArgs(args) {
    const n = scalarNum(args[0]);
    if (isError(n))
        return n;
    const s = scalarNum(args[1]);
    if (isError(s))
        return s;
    return { n, s };
}
/**
 * CEILING: 0 から遠ざかる方向へ切り上げる。
 *  - number が正で significance が負 → #NUM!
 *  - significance が 0 → 0
 *  - 負数では significance と同符号なら 0 から遠ざかる (Excel)
 */
export const CEILING = (args) => {
    const a = pairArgs(args);
    if (isError(a))
        return a;
    const { n, s } = a;
    if (s === 0)
        return 0;
    if (n > 0 && s < 0)
        return ERR.NUM();
    const r = Math.ceil(snap(n / s)) * s;
    return Number.isFinite(r) ? clean(r) : ERR.NUM();
};
/**
 * FLOOR: 0 に向かう方向へ切り下げる (負数では 0 から遠ざかる)。
 *  - number が正で significance が負 → #NUM!
 *  - significance が 0 → #DIV/0!
 */
export const FLOOR = (args) => {
    const a = pairArgs(args);
    if (isError(a))
        return a;
    const { n, s } = a;
    if (s === 0)
        return ERR.DIV0();
    if (n > 0 && s < 0)
        return ERR.NUM();
    const r = Math.floor(snap(n / s)) * s;
    return Number.isFinite(r) ? clean(r) : ERR.NUM();
};
/** PRECISE 系の引数。significance は省略時 1。 */
function preciseArgs(args) {
    const n = scalarNum(args[0]);
    if (isError(n))
        return n;
    const s = args[1] === undefined ? 1 : scalarNum(args[1]);
    if (isError(s))
        return s;
    return { n, s: Math.abs(s) };
}
/** CEILING.PRECISE / ISO.CEILING: 常に +∞ 方向へ切り上げる。 */
function ceilingPrecise(args) {
    const a = preciseArgs(args);
    if (isError(a))
        return a;
    if (a.s === 0)
        return 0;
    const r = Math.ceil(snap(a.n / a.s)) * a.s;
    return Number.isFinite(r) ? clean(r) : ERR.NUM();
}
export const CEILING_PRECISE = (args) => ceilingPrecise(args);
export const ISO_CEILING = (args) => ceilingPrecise(args);
/** FLOOR.PRECISE: 常に -∞ 方向へ切り下げる。 */
export const FLOOR_PRECISE = (args) => {
    const a = preciseArgs(args);
    if (isError(a))
        return a;
    if (a.s === 0)
        return 0;
    const r = Math.floor(snap(a.n / a.s)) * a.s;
    return Number.isFinite(r) ? clean(r) : ERR.NUM();
};
// ---------------------------------------------------------------------------
// 標準正規・乱数
// ---------------------------------------------------------------------------
/** GAUSS(z) = 標準正規累積分布 - 0.5 */
export const GAUSS = (args) => {
    const z = scalarNum(args[0]);
    if (isError(z))
        return z;
    return normalCdf(z) - 0.5;
};
/** PHI(z) = 標準正規密度 */
export const PHI = (args) => {
    const z = scalarNum(args[0]);
    if (isError(z))
        return z;
    return normalPdf(z);
};
/** RAND(): 0 以上 1 未満の一様乱数 */
export const RAND = () => Math.random();
/** RANDARRAY([rows], [cols], [min], [max], [whole_number]) */
export const RANDARRAY = (args) => {
    const rows = args[0] === undefined ? 1 : toNumber(firstOf(args[0]));
    if (isError(rows))
        return rows;
    const cols = args[1] === undefined ? 1 : toNumber(firstOf(args[1]));
    if (isError(cols))
        return cols;
    const min = args[2] === undefined ? 0 : toNumber(firstOf(args[2]));
    if (isError(min))
        return min;
    const max = args[3] === undefined ? 1 : toNumber(firstOf(args[3]));
    if (isError(max))
        return max;
    const whole = args[4] === undefined ? false : Boolean(firstOf(args[4]));
    if (rows < 1 || cols < 1 || min > max)
        return ERR.VALUE();
    const out = [];
    for (let r = 0; r < Math.trunc(rows); r++) {
        const row = [];
        for (let c = 0; c < Math.trunc(cols); c++) {
            row.push(whole ? Math.floor(min + Math.random() * (max - min + 1)) : min + Math.random() * (max - min));
        }
        out.push(row);
    }
    return out;
};
/** RANDBETWEEN(bottom, top): bottom 以上 top 以下の整数乱数 */
export const RANDBETWEEN = (args) => {
    const b = scalarNum(args[0]);
    if (isError(b))
        return b;
    const t = scalarNum(args[1]);
    if (isError(t))
        return t;
    const lo = Math.trunc(b);
    const hi = Math.trunc(t);
    if (lo > hi)
        return ERR.NUM();
    return lo + Math.floor(Math.random() * (hi - lo + 1));
};
export const MATH3_FUNCTIONS = {
    SERIESSUM,
    MULTINOMIAL,
    COMBINA,
    PERMUTATIONA,
    CEILING,
    FLOOR,
    'CEILING.PRECISE': CEILING_PRECISE,
    'FLOOR.PRECISE': FLOOR_PRECISE,
    'ISO.CEILING': ISO_CEILING,
    GAUSS,
    PHI,
    RAND,
    RANDARRAY,
    RANDBETWEEN,
};
