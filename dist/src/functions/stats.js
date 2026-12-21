/**
 * 統計関数。
 *
 * Excel の規則:
 *  - 範囲: 数値だけを使う (テキスト・論理値・空セルは無視)
 *  - 直接引数: 数値、論理値、数値に変換できるテキストを使う
 *  - エラー値は伝播する
 */
import { firstOf, flatten, isRange } from '../evaluator.js';
import { ERR, isError, toNumber } from '../value.js';
/**
 * 数値引数を集める。
 * 範囲内は number のみ、直接引数は Excel の暗黙変換に従う。
 * エラー値があればそのエラーを返す。
 */
function numericArgs(args) {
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
/** 昇順に並べたコピーを返す */
function sortedAsc(nums) {
    return [...nums].sort((a, b) => a - b);
}
/** 標本/母集団分散。データ不足は #DIV/0! */
function variance(nums, sample) {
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
/** PERCENTILE.INC: p を 0..1 として線形補間 (呼び出し側で範囲検査済み) */
function percentileInc(sorted, p) {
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
export const MEDIAN = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    if (nums.length === 0)
        return ERR.NUM();
    const s = sortedAsc(nums);
    const mid = Math.floor(s.length / 2);
    return s.length % 2 === 1 ? s[mid] : (s[mid - 1] + s[mid]) / 2;
};
export const MODE_SNGL = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    const counts = new Map();
    for (const x of nums)
        counts.set(x, (counts.get(x) ?? 0) + 1);
    let best;
    let bestCount = 1; // 1 回だけの値は最頻値とみなさない
    // Map は挿入順 (= 最初に現れた順) を保つので、同数なら最初の値が残る
    for (const [value, count] of counts) {
        if (count > bestCount) {
            best = value;
            bestCount = count;
        }
    }
    return best === undefined ? ERR.NA() : best;
};
export const STDEV_S = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    const v = variance(nums, true);
    return isError(v) ? v : Math.sqrt(v);
};
export const STDEV_P = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    const v = variance(nums, false);
    return isError(v) ? v : Math.sqrt(v);
};
export const VAR_S = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    return variance(nums, true);
};
export const VAR_P = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    return variance(nums, false);
};
/** LARGE / SMALL の共通実装。k は切り捨てて 1..n を検査する。 */
function kth(args, largest) {
    const nums = numericArgs([args[0] ?? null]);
    if (isError(nums))
        return nums;
    const k = toNumber(firstOf(args[1] ?? null));
    if (isError(k))
        return k;
    const ki = Math.trunc(k);
    if (!Number.isFinite(k) || ki < 1 || ki > nums.length)
        return ERR.NUM();
    const s = sortedAsc(nums);
    return largest ? s[s.length - ki] : s[ki - 1];
}
export const LARGE = (args) => kth(args, true);
export const SMALL = (args) => kth(args, false);
export const RANK_EQ = (args) => {
    const x = toNumber(firstOf(args[0] ?? null));
    if (isError(x))
        return x;
    const nums = numericArgs([args[1] ?? null]);
    if (isError(nums))
        return nums;
    const order = args[2] === undefined ? 0 : toNumber(firstOf(args[2]));
    if (isError(order))
        return order;
    if (nums.length === 0 || !nums.includes(x))
        return ERR.NA();
    let rank = 1;
    for (const n of nums) {
        if (order === 0 ? n > x : n < x)
            rank++;
    }
    return rank;
};
export const PERCENTILE_INC = (args) => {
    const nums = numericArgs([args[0] ?? null]);
    if (isError(nums))
        return nums;
    const p = toNumber(firstOf(args[1] ?? null));
    if (isError(p))
        return p;
    if (p < 0 || p > 1 || nums.length === 0)
        return ERR.NUM();
    return percentileInc(sortedAsc(nums), p);
};
export const QUARTILE_INC = (args) => {
    const nums = numericArgs([args[0] ?? null]);
    if (isError(nums))
        return nums;
    const q = toNumber(firstOf(args[1] ?? null));
    if (isError(q))
        return q;
    const qi = Math.trunc(q);
    if (!Number.isFinite(q) || qi < 0 || qi > 4 || nums.length === 0)
        return ERR.NUM();
    return percentileInc(sortedAsc(nums), qi / 4);
};
export const GEOMEAN = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    if (nums.length === 0)
        return ERR.NUM();
    let sumLn = 0;
    for (const x of nums) {
        if (x <= 0)
            return ERR.NUM(); // 0 以下は対数が取れない
        sumLn += Math.log(x);
    }
    return Math.exp(sumLn / nums.length);
};
export const STATS_FUNCTIONS = {
    MEDIAN,
    'MODE.SNGL': MODE_SNGL,
    'STDEV.S': STDEV_S,
    'STDEV.P': STDEV_P,
    'VAR.S': VAR_S,
    'VAR.P': VAR_P,
    LARGE,
    SMALL,
    'RANK.EQ': RANK_EQ,
    'PERCENTILE.INC': PERCENTILE_INC,
    'QUARTILE.INC': QUARTILE_INC,
    GEOMEAN,
};
