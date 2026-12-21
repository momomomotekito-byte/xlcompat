/**
 * 数学・配列・統計関数 (第 2 弾)。
 *
 * Excel の規則:
 *  - 範囲: 数値だけを使う (テキスト・論理値・空セルは無視)
 *  - 直接引数: 数値、論理値、数値に変換できるテキストを使う
 *  - エラー値は伝播する
 *  - 該当なし・定義域外は #NUM! など
 */
import { firstOf, flatten, isRange } from '../evaluator.js';
import { ERR, isError, toNumber, toText } from '../value.js';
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
function mean(nums) {
    let m = 0;
    for (const x of nums)
        m += x;
    return m / nums.length;
}
/** 整数引数 (切り捨て)。 */
function intArg(v) {
    const n = scalarNum(v);
    return isError(n) ? n : Math.trunc(n);
}
/** 2 つの整数の最大公約数 (非負)。 */
function gcd2(a, b) {
    a = Math.abs(a);
    b = Math.abs(b);
    while (b !== 0) {
        const t = a % b;
        a = b;
        b = t;
    }
    return a;
}
// ---------------------------------------------------------------------------
// 配列系
// ---------------------------------------------------------------------------
/**
 * 引数を数値の 2 次元配列に変換する (SUMPRODUCT 用)。
 * 範囲内のテキスト・論理値・空セルは 0、直接引数は暗黙変換。
 */
function toGrid(arg) {
    if (isRange(arg)) {
        return arg.map((row) => row.map((cell) => {
            if (typeof cell === 'number')
                return cell;
            if (isError(cell))
                return cell;
            return 0;
        }));
    }
    if (isError(arg))
        return [[arg]];
    if (typeof arg === 'number')
        return [[arg]];
    if (typeof arg === 'boolean')
        return [[arg ? 1 : 0]];
    if (arg === null)
        return [[0]];
    const n = toNumber(arg);
    return [[n]];
}
export const SUMPRODUCT = (args) => {
    if (args.length === 0)
        return 0;
    const grids = args.map(toGrid);
    const rows = grids[0].length;
    const cols = grids[0][0]?.length ?? 0;
    for (const g of grids) {
        if (g.length !== rows)
            return ERR.VALUE();
        for (const row of g)
            if (row.length !== cols)
                return ERR.VALUE();
    }
    let total = 0;
    for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
            let product = 1;
            for (const g of grids) {
                const v = g[r][c];
                if (isError(v))
                    return v;
                product *= v;
            }
            total += product;
        }
    }
    return total;
};
export const SUMSQ = (args) => {
    const nums = collectNumbers(args);
    if (!Array.isArray(nums))
        return nums;
    let total = 0;
    for (const x of nums)
        total += x * x;
    return total;
};
/**
 * 2 つの配列を位置対応で並べる。
 * 範囲内の非数値は null のまま残し、ペア単位で捨てる。
 */
function pairedSeries(aArg, bArg) {
    const toSeries = (arg) => {
        const out = [];
        if (arg === undefined)
            return out;
        if (isRange(arg)) {
            for (const cell of flatten(arg)) {
                if (typeof cell === 'number')
                    out.push(cell);
                else if (isError(cell))
                    return cell;
                else
                    out.push(null);
            }
            return out;
        }
        if (isError(arg))
            return arg;
        if (arg === null)
            out.push(null);
        else if (typeof arg === 'boolean')
            out.push(arg ? 1 : 0);
        else if (typeof arg === 'number')
            out.push(arg);
        else {
            const n = toNumber(arg);
            out.push(isError(n) ? null : n);
        }
        return out;
    };
    const a = toSeries(aArg);
    if (!Array.isArray(a))
        return a;
    const b = toSeries(bArg);
    if (!Array.isArray(b))
        return b;
    if (a.length !== b.length)
        return ERR.NA();
    const xs = [];
    const ys = [];
    for (let i = 0; i < a.length; i++) {
        const x = a[i];
        const y = b[i];
        if (x !== null && y !== null) {
            xs.push(x);
            ys.push(y);
        }
    }
    return { xs, ys };
}
/** Σ(x² − y²) 系の共通実装。 */
function sumPairwise(args, f) {
    const p = pairedSeries(args[0], args[1]);
    if (!('xs' in p))
        return p;
    let total = 0;
    for (let i = 0; i < p.xs.length; i++)
        total += f(p.xs[i], p.ys[i]);
    return total;
}
export const SUMX2MY2 = (args) => sumPairwise(args, (x, y) => x * x - y * y);
export const SUMX2PY2 = (args) => sumPairwise(args, (x, y) => x * x + y * y);
export const SUMXMY2 = (args) => sumPairwise(args, (x, y) => (x - y) * (x - y));
// ---------------------------------------------------------------------------
// 統計系 (2 変数)
// ---------------------------------------------------------------------------
/** 共分散の内部計算: Σ(dx·dy) と各偏差平方和を返す。 */
function covarianceParts(xArg, yArg) {
    const p = pairedSeries(xArg, yArg);
    if (!Array.isArray(p.xs))
        return p;
    const n = p.xs.length;
    if (n === 0)
        return { n, sxy: 0, sxx: 0, syy: 0, xbar: 0, ybar: 0 };
    const xbar = mean(p.xs);
    const ybar = mean(p.ys);
    let sxy = 0;
    let sxx = 0;
    let syy = 0;
    for (let i = 0; i < n; i++) {
        const dx = p.xs[i] - xbar;
        const dy = p.ys[i] - ybar;
        sxy += dx * dy;
        sxx += dx * dx;
        syy += dy * dy;
    }
    return { n, sxy, sxx, syy, xbar, ybar };
}
export const CORREL = (args) => {
    const c = covarianceParts(args[0], args[1]);
    if (!('n' in c))
        return c;
    if (c.n === 0 || c.sxx === 0 || c.syy === 0)
        return ERR.DIV0();
    return c.sxy / Math.sqrt(c.sxx * c.syy);
};
export const COVARIANCE_P = (args) => {
    const c = covarianceParts(args[0], args[1]);
    if (!('n' in c))
        return c;
    if (c.n === 0)
        return ERR.DIV0();
    return c.sxy / c.n;
};
export const COVARIANCE_S = (args) => {
    const c = covarianceParts(args[0], args[1]);
    if (!('n' in c))
        return c;
    if (c.n < 2)
        return ERR.DIV0();
    return c.sxy / (c.n - 1);
};
export const SLOPE = (args) => {
    // SLOPE(known_y's, known_x's)
    const c = covarianceParts(args[1], args[0]);
    if (!('n' in c))
        return c;
    if (c.n === 0 || c.sxx === 0)
        return ERR.DIV0();
    return c.sxy / c.sxx;
};
export const INTERCEPT = (args) => {
    const c = covarianceParts(args[1], args[0]);
    if (!('n' in c))
        return c;
    if (c.n === 0 || c.sxx === 0)
        return ERR.DIV0();
    return c.ybar - (c.sxy / c.sxx) * c.xbar;
};
export const FORECAST_LINEAR = (args) => {
    const x = scalarNum(args[0]);
    if (isError(x))
        return x;
    const c = covarianceParts(args[2], args[1]);
    if (!('n' in c))
        return c;
    if (c.n === 0 || c.sxx === 0)
        return ERR.DIV0();
    return c.ybar + (c.sxy / c.sxx) * (x - c.xbar);
};
// ---------------------------------------------------------------------------
// 統計系 (1 変数)
// ---------------------------------------------------------------------------
export const DEVSQ = (args) => {
    const nums = collectNumbers(args);
    if (!Array.isArray(nums))
        return nums;
    if (nums.length === 0)
        return ERR.NUM();
    const m = mean(nums);
    let total = 0;
    for (const x of nums)
        total += (x - m) * (x - m);
    return total;
};
export const AVEDEV = (args) => {
    const nums = collectNumbers(args);
    if (!Array.isArray(nums))
        return nums;
    if (nums.length === 0)
        return ERR.NUM();
    const m = mean(nums);
    let total = 0;
    for (const x of nums)
        total += Math.abs(x - m);
    return total / nums.length;
};
export const SKEW = (args) => {
    const nums = collectNumbers(args);
    if (!Array.isArray(nums))
        return nums;
    const n = nums.length;
    if (n < 3)
        return ERR.DIV0();
    const m = mean(nums);
    let ss = 0;
    for (const x of nums)
        ss += (x - m) * (x - m);
    const s = Math.sqrt(ss / (n - 1));
    if (s === 0)
        return ERR.DIV0();
    let sum = 0;
    for (const x of nums) {
        const z = (x - m) / s;
        sum += z * z * z;
    }
    return (n / ((n - 1) * (n - 2))) * sum;
};
export const KURT = (args) => {
    const nums = collectNumbers(args);
    if (!Array.isArray(nums))
        return nums;
    const n = nums.length;
    if (n < 4)
        return ERR.DIV0();
    const m = mean(nums);
    let ss = 0;
    for (const x of nums)
        ss += (x - m) * (x - m);
    const s = Math.sqrt(ss / (n - 1));
    if (s === 0)
        return ERR.DIV0();
    let sum = 0;
    for (const x of nums) {
        const z = (x - m) / s;
        sum += z * z * z * z;
    }
    return ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3)) * sum -
        (3 * (n - 1) * (n - 1)) / ((n - 2) * (n - 3)));
};
/**
 * MAXA / MINA 用の値収集。
 * 範囲内のテキストは 0、論理値は 1/0、空セルは無視。
 */
function collectA(args) {
    const out = [];
    for (const arg of args) {
        if (isRange(arg)) {
            for (const cell of flatten(arg)) {
                if (typeof cell === 'number')
                    out.push(cell);
                else if (typeof cell === 'boolean')
                    out.push(cell ? 1 : 0);
                else if (typeof cell === 'string')
                    out.push(0);
                else if (isError(cell))
                    return cell;
                // null は無視
            }
            continue;
        }
        if (arg === null)
            continue;
        if (isError(arg))
            return arg;
        if (typeof arg === 'number') {
            out.push(arg);
            continue;
        }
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
export const MAXA = (args) => {
    const nums = collectA(args);
    if (!Array.isArray(nums))
        return nums;
    return nums.length === 0 ? 0 : Math.max(...nums);
};
export const MINA = (args) => {
    const nums = collectA(args);
    if (!Array.isArray(nums))
        return nums;
    return nums.length === 0 ? 0 : Math.min(...nums);
};
export const COUNTBLANK = (args) => {
    let count = 0;
    for (const arg of args) {
        if (isRange(arg)) {
            for (const cell of flatten(arg)) {
                if (cell === null || cell === '')
                    count++;
                else if (isError(cell))
                    return cell;
            }
        }
        else if (arg === null || arg === '') {
            count++;
        }
        else if (isError(arg)) {
            return arg;
        }
    }
    return count;
};
// ---------------------------------------------------------------------------
// 数学系: 整数論
// ---------------------------------------------------------------------------
export const GCD = (args) => {
    let g = 0;
    for (const arg of args) {
        const n = intArg(arg);
        if (isError(n))
            return n;
        if (n < 0)
            return ERR.NUM();
        g = gcd2(g, n);
    }
    return g;
};
export const LCM = (args) => {
    const MAX_SAFE = 2 ** 53;
    let l = 1;
    for (const arg of args) {
        const n = intArg(arg);
        if (isError(n))
            return n;
        if (n < 0)
            return ERR.NUM();
        if (n === 0 || l === 0) {
            l = 0;
            continue;
        }
        l = (l / gcd2(l, n)) * n;
        if (!Number.isFinite(l) || l > MAX_SAFE)
            return ERR.NUM();
    }
    return l;
};
export const FACT = (args) => {
    const n = intArg(args[0]);
    if (isError(n))
        return n;
    if (n < 0 || n > 170)
        return ERR.NUM();
    let r = 1;
    for (let i = 2; i <= n; i++)
        r *= i;
    return r;
};
export const COMBIN = (args) => {
    const n = intArg(args[0]);
    if (isError(n))
        return n;
    const k = intArg(args[1]);
    if (isError(k))
        return k;
    if (n < 0 || k < 0 || k > n)
        return ERR.NUM();
    const kk = Math.min(k, n - k);
    let r = 1;
    for (let i = 1; i <= kk; i++) {
        r = (r * (n - kk + i)) / i;
        if (!Number.isFinite(r))
            return ERR.NUM();
    }
    return Math.round(r);
};
export const PERMUT = (args) => {
    const n = intArg(args[0]);
    if (isError(n))
        return n;
    const k = intArg(args[1]);
    if (isError(k))
        return k;
    if (n < 0 || k < 0 || k > n)
        return ERR.NUM();
    let r = 1;
    for (let i = 0; i < k; i++) {
        r *= n - i;
        if (!Number.isFinite(r))
            return ERR.NUM();
    }
    return r;
};
export const MROUND = (args) => {
    const x = scalarNum(args[0]);
    if (isError(x))
        return x;
    const m = scalarNum(args[1]);
    if (isError(m))
        return m;
    if (m === 0)
        return 0;
    if ((x < 0 && m > 0) || (x > 0 && m < 0))
        return ERR.NUM();
    const q = x / m;
    const eps = Math.abs(q) * Number.EPSILON * 4;
    // 0.5 は 0 から遠ざかる方向に丸める (Excel の MROUND)
    return Math.sign(x) * Math.round(Math.abs(q) + eps) * Math.abs(m);
};
export const CEILING_MATH = (args) => {
    const x = scalarNum(args[0]);
    if (isError(x))
        return x;
    const sig = args[1] === undefined ? 1 : scalarNum(args[1]);
    if (isError(sig))
        return sig;
    const mode = args[2] === undefined ? 0 : scalarNum(args[2]);
    if (isError(mode))
        return mode;
    if (sig === 0)
        return 0;
    const s = Math.abs(sig);
    const eps = 1e-12;
    if (x >= 0)
        return Math.ceil(x / s - eps) * s;
    // 負数: mode 0 は 0 方向、mode ≠ 0 は 0 から遠ざかる
    return (mode === 0 ? Math.ceil(x / s + eps) : Math.floor(x / s - eps)) * s;
};
export const FLOOR_MATH = (args) => {
    const x = scalarNum(args[0]);
    if (isError(x))
        return x;
    const sig = args[1] === undefined ? 1 : scalarNum(args[1]);
    if (isError(sig))
        return sig;
    const mode = args[2] === undefined ? 0 : scalarNum(args[2]);
    if (isError(mode))
        return mode;
    if (sig === 0)
        return 0;
    const s = Math.abs(sig);
    const eps = 1e-12;
    if (x >= 0)
        return Math.floor(x / s + eps) * s;
    // 負数: mode 0 は 0 から遠ざかる、mode ≠ 0 は 0 方向
    return (mode === 0 ? Math.floor(x / s - eps) : Math.ceil(x / s + eps)) * s;
};
// ---------------------------------------------------------------------------
// 数学系: 進数・ローマ数字
// ---------------------------------------------------------------------------
const ROMAN_TABLE = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'],
    [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'],
    [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
];
export const ROMAN = (args) => {
    const n = intArg(args[0]);
    if (isError(n))
        return n;
    if (n < 0 || n > 3999)
        return ERR.VALUE();
    let rest = n;
    let out = '';
    for (const [value, sym] of ROMAN_TABLE) {
        while (rest >= value) {
            out += sym;
            rest -= value;
        }
    }
    return out;
};
const ROMAN_VALUES = {
    I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000,
};
export const ARABIC = (args) => {
    const v = firstOf(args[0] ?? null);
    if (isError(v))
        return v;
    if (typeof v === 'number')
        return v;
    const s = toText(v).trim().toUpperCase();
    if (s === '')
        return 0;
    let total = 0;
    for (let i = 0; i < s.length; i++) {
        const cur = ROMAN_VALUES[s[i]];
        if (cur === undefined)
            return ERR.VALUE();
        const next = ROMAN_VALUES[s[i + 1]] ?? 0;
        total += cur < next ? -cur : cur;
    }
    return total;
};
export const BASE = (args) => {
    const num = scalarNum(args[0]);
    if (isError(num))
        return num;
    const radix = intArg(args[1]);
    if (isError(radix))
        return radix;
    const minLen = args[2] === undefined ? 0 : intArg(args[2]);
    if (isError(minLen))
        return minLen;
    const n = Math.trunc(num);
    if (!Number.isFinite(n) || n < 0 || n > Number.MAX_SAFE_INTEGER)
        return ERR.NUM();
    if (radix < 2 || radix > 36)
        return ERR.NUM();
    if (minLen < 0 || minLen > 255)
        return ERR.NUM();
    return n.toString(radix).toUpperCase().padStart(minLen, '0');
};
function digitValue(ch) {
    const code = ch.charCodeAt(0);
    if (code >= 48 && code <= 57)
        return code - 48; // 0-9
    if (code >= 65 && code <= 90)
        return code - 55; // A-Z
    return -1;
}
export const DECIMAL = (args) => {
    const v = firstOf(args[0] ?? null);
    if (isError(v))
        return v;
    const radix = intArg(args[1]);
    if (isError(radix))
        return radix;
    if (radix < 2 || radix > 36)
        return ERR.NUM();
    const s = toText(v).trim().toUpperCase();
    if (s.length > 255)
        return ERR.VALUE();
    if (s === '')
        return ERR.NUM();
    let result = 0;
    for (const ch of s) {
        const d = digitValue(ch);
        if (d < 0 || d >= radix)
            return ERR.NUM();
        result = result * radix + d;
        if (!Number.isFinite(result))
            return ERR.NUM();
    }
    return result;
};
// ---------------------------------------------------------------------------
// 数学系: ビット演算
// ---------------------------------------------------------------------------
function bitArgs(args) {
    const vals = [];
    for (let i = 0; i < 2; i++) {
        const n = scalarNum(args[i]);
        if (isError(n))
            return n;
        if (!Number.isFinite(n) || n < 0 || n >= 2 ** 48)
            return ERR.NUM();
        vals.push(BigInt(Math.trunc(n)));
    }
    return [vals[0], vals[1]];
}
export const BITAND = (args) => {
    const a = bitArgs(args);
    if (!Array.isArray(a))
        return a;
    return Number(a[0] & a[1]);
};
export const BITOR = (args) => {
    const a = bitArgs(args);
    if (!Array.isArray(a))
        return a;
    return Number(a[0] | a[1]);
};
export const BITXOR = (args) => {
    const a = bitArgs(args);
    if (!Array.isArray(a))
        return a;
    return Number(a[0] ^ a[1]);
};
export const QUOTIENT = (args) => {
    const n = scalarNum(args[0]);
    if (isError(n))
        return n;
    const d = scalarNum(args[1]);
    if (isError(d))
        return d;
    if (d === 0)
        return ERR.DIV0();
    return Math.trunc(n / d);
};
// ---------------------------------------------------------------------------
// 数学系: べき乗・対数・三角関数
// ---------------------------------------------------------------------------
/** 数値関数の共通ラッパー: 1 引数を変換してから計算する。 */
function unary(args, f) {
    const x = scalarNum(args[0]);
    if (isError(x))
        return x;
    return f(x);
}
export const SQRTPI = (args) => unary(args, (x) => (x < 0 ? ERR.NUM() : Math.sqrt(x * Math.PI)));
export const EXP = (args) => unary(args, (x) => {
    const r = Math.exp(x);
    return Number.isFinite(r) ? r : ERR.NUM();
});
export const LN = (args) => unary(args, (x) => (x <= 0 ? ERR.NUM() : Math.log(x)));
export const LOG = (args) => {
    const x = scalarNum(args[0]);
    if (isError(x))
        return x;
    const base = args[1] === undefined ? 10 : scalarNum(args[1]);
    if (isError(base))
        return base;
    if (x <= 0 || base <= 0)
        return ERR.NUM();
    if (base === 1)
        return ERR.DIV0();
    return Math.log(x) / Math.log(base);
};
export const LOG10 = (args) => unary(args, (x) => (x <= 0 ? ERR.NUM() : Math.log10(x)));
export const SIN = (args) => unary(args, (x) => Math.sin(x));
export const COS = (args) => unary(args, (x) => Math.cos(x));
export const TAN = (args) => unary(args, (x) => Math.tan(x));
export const ASIN = (args) => unary(args, (x) => (x < -1 || x > 1 ? ERR.NUM() : Math.asin(x)));
export const ACOS = (args) => unary(args, (x) => (x < -1 || x > 1 ? ERR.NUM() : Math.acos(x)));
export const ATAN = (args) => unary(args, (x) => Math.atan(x));
export const ATAN2 = (args) => {
    // Excel: ATAN2(x_num, y_num) = arctan(y / x)
    const x = scalarNum(args[0]);
    if (isError(x))
        return x;
    const y = scalarNum(args[1]);
    if (isError(y))
        return y;
    if (x === 0 && y === 0)
        return ERR.DIV0();
    return Math.atan2(y, x);
};
export const SINH = (args) => unary(args, (x) => {
    const r = Math.sinh(x);
    return Number.isFinite(r) ? r : ERR.NUM();
});
export const COSH = (args) => unary(args, (x) => {
    const r = Math.cosh(x);
    return Number.isFinite(r) ? r : ERR.NUM();
});
export const TANH = (args) => unary(args, (x) => Math.tanh(x));
export const RADIANS = (args) => unary(args, (x) => (x * Math.PI) / 180);
export const DEGREES = (args) => unary(args, (x) => (x * 180) / Math.PI);
// ---------------------------------------------------------------------------
// 関数表
// ---------------------------------------------------------------------------
export const MATH2_FUNCTIONS = {
    SUMPRODUCT,
    SUMSQ,
    SUMX2MY2,
    SUMX2PY2,
    SUMXMY2,
    CORREL,
    'COVARIANCE.P': COVARIANCE_P,
    'COVARIANCE.S': COVARIANCE_S,
    SLOPE,
    INTERCEPT,
    'FORECAST.LINEAR': FORECAST_LINEAR,
    DEVSQ,
    AVEDEV,
    SKEW,
    KURT,
    MAXA,
    MINA,
    COUNTBLANK,
    GCD,
    LCM,
    FACT,
    COMBIN,
    PERMUT,
    MROUND,
    'CEILING.MATH': CEILING_MATH,
    'FLOOR.MATH': FLOOR_MATH,
    ROMAN,
    ARABIC,
    BASE,
    DECIMAL,
    BITAND,
    BITOR,
    BITXOR,
    QUOTIENT,
    SQRTPI,
    EXP,
    LN,
    LOG,
    LOG10,
    SIN,
    COS,
    TAN,
    ASIN,
    ACOS,
    ATAN,
    ATAN2,
    SINH,
    COSH,
    TANH,
    RADIANS,
    DEGREES,
};
