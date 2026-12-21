/**
 * 統計・集計関数 (第 2 弾)。
 *
 * Excel の規則:
 *  - 範囲: 数値だけを使う (テキスト・論理値・空セルは無視)
 *  - 直接引数: 数値、論理値、数値に変換できるテキストを使う
 *  - エラー値は伝播する (AGGREGATE のエラー無視オプションを除く)
 */
import { firstOf, flatten, isRange } from '../evaluator.js';
import { ERR, isError, toNumber } from '../value.js';
// ---------------------------------------------------------------------------
// 共通ヘルパ
// ---------------------------------------------------------------------------
/**
 * 数値引数を集める。
 * 範囲内は number のみ、直接引数は Excel の暗黙変換に従う。
 * ignoreErrors が true のときはエラー値を読み飛ばす。
 */
function numericArgs(args, ignoreErrors = false) {
    const out = [];
    for (const arg of args) {
        if (isRange(arg)) {
            for (const cell of flatten(arg)) {
                if (typeof cell === 'number')
                    out.push(cell);
                else if (isError(cell) && !ignoreErrors)
                    return cell;
            }
            continue;
        }
        if (arg === null)
            continue;
        if (isError(arg)) {
            if (ignoreErrors)
                continue;
            return arg;
        }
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
function sortedAsc(nums) {
    return [...nums].sort((a, b) => a - b);
}
/** 標本/母集団分散。データ不足は #DIV/0! */
function varianceOf(nums, sample) {
    const n = nums.length;
    if (sample ? n < 2 : n < 1)
        return ERR.DIV0();
    let mean = 0;
    for (const x of nums)
        mean += x;
    mean /= n;
    let ss = 0;
    for (const x of nums) {
        const d = x - mean;
        ss += d * d;
    }
    return ss / (sample ? n - 1 : n);
}
function meanOf(nums) {
    if (nums.length === 0)
        return ERR.DIV0();
    let sum = 0;
    for (const x of nums)
        sum += x;
    return sum / nums.length;
}
function sumOf(nums) {
    let sum = 0;
    for (const x of nums)
        sum += x;
    return sum;
}
function productOf(nums) {
    if (nums.length === 0)
        return 0;
    let p = 1;
    for (const x of nums)
        p *= x;
    return p;
}
function maxOf(nums) {
    if (nums.length === 0)
        return 0;
    let m = nums[0];
    for (const x of nums)
        if (x > m)
            m = x;
    return m;
}
function minOf(nums) {
    if (nums.length === 0)
        return 0;
    let m = nums[0];
    for (const x of nums)
        if (x < m)
            m = x;
    return m;
}
function medianOf(nums) {
    if (nums.length === 0)
        return ERR.NUM();
    const s = sortedAsc(nums);
    const mid = Math.floor(s.length / 2);
    return s.length % 2 === 1 ? s[mid] : (s[mid - 1] + s[mid]) / 2;
}
/** 最頻値。重複がなければ undefined。同数なら最初に現れた値。 */
function modeOf(nums) {
    const counts = new Map();
    for (const x of nums)
        counts.set(x, (counts.get(x) ?? 0) + 1);
    let best;
    let bestCount = 1;
    for (const [value, count] of counts) {
        if (count > bestCount) {
            best = value;
            bestCount = count;
        }
    }
    return best;
}
/** PERCENTILE.INC: p を 0..1 として線形補間 (p の範囲は呼び出し側で検査) */
function percentileIncSorted(sorted, p) {
    const n = sorted.length;
    if (n === 1)
        return sorted[0];
    const rank = p * (n - 1);
    const lo = Math.floor(rank);
    const hi = Math.ceil(rank);
    if (lo === hi)
        return sorted[lo];
    return sorted[lo] + (rank - lo) * (sorted[hi] - sorted[lo]);
}
function percentileIncValue(nums, p) {
    if (nums.length === 0 || !(p >= 0 && p <= 1))
        return ERR.NUM();
    return percentileIncSorted(sortedAsc(nums), p);
}
/** PERCENTILE.EXC: rank = p*(n+1)、1..n の外は #NUM! */
function percentileExcValue(nums, p) {
    const n = nums.length;
    if (n === 0 || !(p > 0 && p < 1))
        return ERR.NUM();
    const r = p * (n + 1);
    if (r < 1 || r > n)
        return ERR.NUM();
    const s = sortedAsc(nums);
    const lo = Math.floor(r);
    const frac = r - lo;
    if (frac === 0)
        return s[lo - 1];
    if (lo >= n)
        return s[n - 1];
    return s[lo - 1] + frac * (s[lo] - s[lo - 1]);
}
function quartileIncValue(nums, q) {
    if (!Number.isFinite(q) || Math.trunc(q) !== q || q < 0 || q > 4)
        return ERR.NUM();
    return percentileIncValue(nums, q / 4);
}
function quartileExcValue(nums, q) {
    if (!Number.isFinite(q) || Math.trunc(q) !== q || q < 0 || q > 4)
        return ERR.NUM();
    return percentileExcValue(nums, q / 4);
}
/** 位置 k 番目 (1 始まり) に大きい/小さい値 */
function kthValue(nums, kArg, largest) {
    if (kArg === undefined)
        return ERR.VALUE();
    const k = toNumber(firstOf(kArg));
    if (isError(k))
        return k;
    const ki = Math.trunc(k);
    if (!Number.isFinite(k) || ki < 1 || ki > nums.length)
        return ERR.NUM();
    const s = sortedAsc(nums);
    return largest ? s[s.length - ki] : s[ki - 1];
}
// ---------------------------------------------------------------------------
// 対 (pair) を使う関数
// ---------------------------------------------------------------------------
/** 2 つの引数を位置で対にし、両方が数値の対だけ残す。 */
function pairedNumeric(a, b) {
    const fa = flatten(a ?? null);
    const fb = flatten(b ?? null);
    if (fa.length !== fb.length)
        return ERR.NA();
    const xs = [];
    const ys = [];
    for (let i = 0; i < fa.length; i++) {
        const ca = fa[i];
        const cb = fb[i];
        if (isError(ca))
            return ca;
        if (isError(cb))
            return cb;
        if (typeof ca === 'number' && typeof cb === 'number') {
            xs.push(ca);
            ys.push(cb);
        }
    }
    return { xs, ys };
}
/** 中心化した平方和・積和 */
function centeredSums(xs, ys) {
    const n = xs.length;
    let mx = 0;
    let my = 0;
    for (let i = 0; i < n; i++) {
        mx += xs[i];
        my += ys[i];
    }
    mx /= n;
    my /= n;
    let sxx = 0;
    let syy = 0;
    let sxy = 0;
    for (let i = 0; i < n; i++) {
        const dx = xs[i] - mx;
        const dy = ys[i] - my;
        sxx += dx * dx;
        syy += dy * dy;
        sxy += dx * dy;
    }
    return { n, sxx, syy, sxy };
}
function pearsonOf(xs, ys) {
    if (xs.length === 0)
        return ERR.DIV0();
    const { sxx, syy, sxy } = centeredSums(xs, ys);
    const denom = Math.sqrt(sxx * syy);
    if (denom === 0)
        return ERR.DIV0();
    return sxy / denom;
}
// ---------------------------------------------------------------------------
// 標準正規分布 (erf / erfc) と Z.TEST
// ---------------------------------------------------------------------------
const SQRT_PI = Math.sqrt(Math.PI);
/** |x| が小さいときの erf の級数。全項同符号なので桁落ちしない。 */
function erfSeries(x) {
    let term = x;
    let sum = x;
    let n = 0;
    while (Math.abs(term) > 1e-18 * Math.abs(sum) && n < 500) {
        n++;
        term *= (2 * x * x) / (2 * n + 1);
        sum += term;
    }
    return (2 / SQRT_PI) * Math.exp(-x * x) * sum;
}
/** x>0 での erfc の連分数 (上側不完全ガンマ Q(1/2, x^2))。Lentz 法で評価。 */
function erfcContinuedFraction(x) {
    let b = x + 0.5;
    let c = 1e300;
    let d = 1 / b;
    let h = d;
    for (let n = 1; n < 1000; n++) {
        const an = n * (n - 0.5);
        b += 2;
        d = an * d + b;
        if (Math.abs(d) < 1e-300)
            d = 1e-300;
        c = b + an / c;
        if (Math.abs(c) < 1e-300)
            c = 1e-300;
        d = 1 / d;
        const del = d * c;
        h *= del;
        if (Math.abs(del - 1) < 1e-16)
            break;
    }
    return (Math.exp(-x * x) * x * h) / SQRT_PI;
}
function erfc(x) {
    if (x < 0)
        return 2 - erfc(-x);
    if (x < 3)
        return 1 - erfSeries(x);
    return erfcContinuedFraction(x);
}
/** 上側確率 P(Z > z) = 1 - Φ(z) = erfc(z/√2)/2 */
function normalUpperTail(z) {
    return 0.5 * erfc(z / Math.SQRT2);
}
// ---------------------------------------------------------------------------
// 統計関数
// ---------------------------------------------------------------------------
export const TRIMMEAN = (args) => {
    const nums = numericArgs([args[0] ?? null]);
    if (isError(nums))
        return nums;
    const p = toNumber(firstOf(args[1] ?? null));
    if (isError(p))
        return p;
    const n = nums.length;
    if (n === 0 || !(p >= 0 && p < 1))
        return ERR.NUM();
    // 除外数 = floor(n*p) を偶数に切り下げ、上下から同数ずつ除く
    let k = Math.floor(n * p);
    if (k % 2 === 1)
        k--;
    if (k >= n)
        return ERR.NUM();
    const s = sortedAsc(nums);
    const kept = s.slice(k / 2, n - k / 2);
    return sumOf(kept) / kept.length;
};
export const HARMEAN = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    if (nums.length === 0)
        return ERR.NUM();
    let inv = 0;
    for (const x of nums) {
        if (x <= 0)
            return ERR.NUM();
        inv += 1 / x;
    }
    return nums.length / inv;
};
export const MODE_MULT = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    const counts = new Map();
    for (const x of nums)
        counts.set(x, (counts.get(x) ?? 0) + 1);
    let best = 1;
    for (const c of counts.values())
        if (c > best)
            best = c;
    if (best <= 1)
        return ERR.NA();
    const out = [];
    for (const [value, count] of counts)
        if (count === best)
            out.push([value]);
    return out;
};
export const FREQUENCY = (args) => {
    const data = numericArgs([args[0] ?? null]);
    if (isError(data))
        return data;
    const bins = numericArgs([args[1] ?? null]);
    if (isError(bins))
        return bins;
    const counts = new Array(bins.length + 1).fill(0);
    for (const v of data) {
        let idx = -1;
        for (let i = 0; i < bins.length; i++) {
            if (v <= bins[i]) {
                idx = i;
                break;
            }
        }
        counts[idx === -1 ? bins.length : idx]++;
    }
    const out = counts.map((c) => [c]);
    return out;
};
export const PEARSON = (args) => {
    const pair = pairedNumeric(args[0], args[1]);
    if (isError(pair))
        return pair;
    return pearsonOf(pair.xs, pair.ys);
};
export const RSQ = (args) => {
    const pair = pairedNumeric(args[0], args[1]);
    if (isError(pair))
        return pair;
    const r = pearsonOf(pair.xs, pair.ys);
    return isError(r) ? r : r * r;
};
export const STEYX = (args) => {
    // Excel の引数順は STEYX(known_y, known_x)。回帰は known_x を説明変数にする。
    const pair = pairedNumeric(args[1], args[0]);
    if (isError(pair))
        return pair;
    const { xs, ys } = pair;
    if (xs.length < 3)
        return ERR.DIV0();
    const { n, sxx, syy, sxy } = centeredSums(xs, ys);
    if (sxx === 0)
        return ERR.DIV0();
    const residual = Math.max(0, syy - (sxy * sxy) / sxx);
    return Math.sqrt(residual / (n - 2));
};
export const STANDARDIZE = (args) => {
    const x = toNumber(firstOf(args[0] ?? null));
    if (isError(x))
        return x;
    const mean = toNumber(firstOf(args[1] ?? null));
    if (isError(mean))
        return mean;
    const sd = toNumber(firstOf(args[2] ?? null));
    if (isError(sd))
        return sd;
    if (sd <= 0)
        return ERR.NUM();
    return (x - mean) / sd;
};
export const Z_TEST = (args) => {
    const nums = numericArgs([args[0] ?? null]);
    if (isError(nums))
        return nums;
    const x = toNumber(firstOf(args[1] ?? null));
    if (isError(x))
        return x;
    const n = nums.length;
    if (n === 0)
        return ERR.NA();
    let sigma;
    if (args[2] === undefined) {
        const v = varianceOf(nums, true);
        if (isError(v))
            return v;
        sigma = Math.sqrt(v);
        if (sigma === 0)
            return ERR.DIV0();
    }
    else {
        sigma = toNumber(firstOf(args[2]));
        if (isError(sigma))
            return sigma;
        if (sigma <= 0)
            return ERR.NUM();
    }
    const mean = sumOf(nums) / n;
    const z = (mean - x) / (sigma / Math.sqrt(n));
    return normalUpperTail(z);
};
export const RANK_AVG = (args) => {
    const x = toNumber(firstOf(args[0] ?? null));
    if (isError(x))
        return x;
    const nums = numericArgs([args[1] ?? null]);
    if (isError(nums))
        return nums;
    const order = args[2] === undefined ? 0 : toNumber(firstOf(args[2]));
    if (isError(order))
        return order;
    let tied = 0;
    let ahead = 0;
    for (const v of nums) {
        if (v === x)
            tied++;
        else if (order === 0 ? v > x : v < x)
            ahead++;
    }
    if (tied === 0)
        return ERR.NA();
    // 同値が占める順位 (ahead+1 .. ahead+tied) の平均
    return ahead + (tied + 1) / 2;
};
export const PERCENTILE_EXC = (args) => {
    const nums = numericArgs([args[0] ?? null]);
    if (isError(nums))
        return nums;
    const k = toNumber(firstOf(args[1] ?? null));
    if (isError(k))
        return k;
    return percentileExcValue(nums, k);
};
export const QUARTILE_EXC = (args) => {
    const nums = numericArgs([args[0] ?? null]);
    if (isError(nums))
        return nums;
    const q = toNumber(firstOf(args[1] ?? null));
    if (isError(q))
        return q;
    return quartileExcValue(nums, q);
};
export const PERCENTRANK_INC = (args) => {
    const nums = numericArgs([args[0] ?? null]);
    if (isError(nums))
        return nums;
    const x = toNumber(firstOf(args[1] ?? null));
    if (isError(x))
        return x;
    const sigRaw = args[2] === undefined ? 3 : toNumber(firstOf(args[2]));
    if (isError(sigRaw))
        return sigRaw;
    const sig = Math.trunc(sigRaw);
    if (!(sig >= 1))
        return ERR.NUM();
    if (nums.length === 0)
        return ERR.NA();
    const s = sortedAsc(nums);
    const min = s[0];
    const max = s[s.length - 1];
    if (x < min || x > max)
        return ERR.NA();
    let rank = 1;
    if (s.length === 1) {
        rank = 1;
    }
    else {
        let found = false;
        for (let i = 0; i < s.length; i++) {
            if (s[i] === x) {
                rank = i / (s.length - 1);
                found = true;
                break;
            }
        }
        if (!found) {
            for (let i = 0; i < s.length - 1; i++) {
                if (s[i] < x && x < s[i + 1]) {
                    rank = (i + (x - s[i]) / (s[i + 1] - s[i])) / (s.length - 1);
                    break;
                }
            }
        }
    }
    const factor = Math.pow(10, sig);
    return Math.trunc(rank * factor) / factor;
};
// ---------------------------------------------------------------------------
// SUBTOTAL / AGGREGATE
// ---------------------------------------------------------------------------
/** COUNT / COUNTA 用。範囲内のエラーは通常無視、ignoreErrors なら全エラーを無視。 */
function countArgs(args, ignoreErrors, counta) {
    let count = 0;
    for (const arg of args) {
        if (isRange(arg)) {
            for (const cell of flatten(arg)) {
                if (counta) {
                    if (cell === null)
                        continue;
                    if (isError(cell) && ignoreErrors)
                        continue;
                    count++;
                }
                else if (typeof cell === 'number') {
                    count++;
                }
            }
            continue;
        }
        if (arg === null)
            continue;
        if (isError(arg)) {
            if (ignoreErrors)
                continue;
            if (!counta)
                return arg;
            count++;
            continue;
        }
        if (counta) {
            count++;
            continue;
        }
        if (typeof arg === 'boolean') {
            count++;
            continue;
        }
        const n = toNumber(arg);
        if (isError(n))
            return n;
        count++;
    }
    return count;
}
function aggregateValue(fn, args, ignoreErrors, kArg) {
    if (fn === 2)
        return countArgs(args, ignoreErrors, false);
    if (fn === 3)
        return countArgs(args, ignoreErrors, true);
    const nums = numericArgs(args, ignoreErrors);
    if (isError(nums))
        return nums;
    switch (fn) {
        case 1:
            return meanOf(nums);
        case 4:
            return maxOf(nums);
        case 5:
            return minOf(nums);
        case 6:
            return productOf(nums);
        case 7: {
            const v = varianceOf(nums, true);
            return isError(v) ? v : Math.sqrt(v);
        }
        case 8: {
            const v = varianceOf(nums, false);
            return isError(v) ? v : Math.sqrt(v);
        }
        case 9:
            return sumOf(nums);
        case 10:
            return varianceOf(nums, true);
        case 11:
            return varianceOf(nums, false);
        case 12:
            return medianOf(nums);
        case 13: {
            const m = modeOf(nums);
            return m === undefined ? ERR.NA() : m;
        }
        case 14:
            return kthValue(nums, kArg, true);
        case 15:
            return kthValue(nums, kArg, false);
        case 16: {
            if (kArg === undefined)
                return ERR.VALUE();
            const p = toNumber(firstOf(kArg));
            if (isError(p))
                return p;
            return percentileIncValue(nums, p);
        }
        case 17: {
            if (kArg === undefined)
                return ERR.VALUE();
            const q = toNumber(firstOf(kArg));
            if (isError(q))
                return q;
            return quartileIncValue(nums, q);
        }
        case 18: {
            if (kArg === undefined)
                return ERR.VALUE();
            const p = toNumber(firstOf(kArg));
            if (isError(p))
                return p;
            return percentileExcValue(nums, p);
        }
        case 19: {
            if (kArg === undefined)
                return ERR.VALUE();
            const q = toNumber(firstOf(kArg));
            if (isError(q))
                return q;
            return quartileExcValue(nums, q);
        }
        default:
            return ERR.VALUE();
    }
}
export const SUBTOTAL = (args) => {
    const fnRaw = toNumber(firstOf(args[0] ?? null));
    if (isError(fnRaw))
        return fnRaw;
    const fn = Math.trunc(fnRaw);
    if (!Number.isFinite(fnRaw))
        return ERR.VALUE();
    // 1-11 (非表示行を含む) と 101-111 (非表示行を除く)。非表示情報はないので同じ結果。
    if (!((fn >= 1 && fn <= 11) || (fn >= 101 && fn <= 111)))
        return ERR.VALUE();
    const base = fn > 100 ? fn - 100 : fn;
    return aggregateValue(base, args.slice(1), false);
};
export const AGGREGATE = (args) => {
    const fnRaw = toNumber(firstOf(args[0] ?? null));
    if (isError(fnRaw))
        return fnRaw;
    if (!Number.isFinite(fnRaw))
        return ERR.VALUE();
    const fn = Math.trunc(fnRaw);
    if (fn < 1 || fn > 19)
        return ERR.VALUE();
    const optRaw = toNumber(firstOf(args[1] ?? null));
    if (isError(optRaw))
        return optRaw;
    if (!Number.isFinite(optRaw))
        return ERR.VALUE();
    const opt = Math.trunc(optRaw);
    if (opt < 0 || opt > 7)
        return ERR.VALUE();
    // 2,3,6,7 はエラー値を無視する (非表示行の情報はない)
    const ignoreErrors = opt === 2 || opt === 3 || opt === 6 || opt === 7;
    const data = args.slice(2);
    if (data.length === 0)
        return ERR.VALUE();
    if (fn >= 14) {
        if (data.length < 2)
            return ERR.VALUE();
        const k = data[data.length - 1];
        return aggregateValue(fn, data.slice(0, -1), ignoreErrors, k);
    }
    return aggregateValue(fn, data, ignoreErrors);
};
// ---------------------------------------------------------------------------
export const STATS2_FUNCTIONS = {
    TRIMMEAN,
    HARMEAN,
    'MODE.MULT': MODE_MULT,
    FREQUENCY,
    PEARSON,
    RSQ,
    STEYX,
    STANDARDIZE,
    'Z.TEST': Z_TEST,
    'RANK.AVG': RANK_AVG,
    'PERCENTILE.EXC': PERCENTILE_EXC,
    'QUARTILE.EXC': QUARTILE_EXC,
    'PERCENTRANK.INC': PERCENTRANK_INC,
    SUBTOTAL,
    AGGREGATE,
};
