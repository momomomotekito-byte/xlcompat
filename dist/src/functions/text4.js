/**
 * 文字列関数 (バイト単位) と分布関数の旧互換名。
 *
 *  - DBCS バイト関数: LENB / LEFTB / RIGHTB / MIDB / FINDB / SEARCHB / REPLACEB
 *    全角文字は 2 バイト、半角文字 (ASCII・半角カナ) は 1 バイトとして数える。
 *    マルチバイト文字の途中で切れた場合は Excel と同様に空白で埋める。
 *  - 旧互換名: BETADIST / BETAINV / BINOMDIST / CHIDIST / CHIINV / FDIST / FINV /
 *    TDIST / TINV / NORMSDIST / NORMSINV / NORMDIST / NORMINV / EXPONDIST /
 *    POISSON / GAMMADIST / GAMMAINV / LOGNORMDIST / LOGINV / HYPGEOMDIST /
 *    NEGBINOMDIST / WEIBULL / CONFIDENCE
 *
 * 分布の計算は ../math-special.ts の共通実装を使う。数値は近似でよいが、
 * Excel と同じ定義域検査を行う。
 */
import { firstOf } from '../evaluator.js';
import { betaI, gammaP, lgamma, normalCdf, normalInv, normalPdf } from '../math-special.js';
import { ERR, isError, toNumber, toText } from '../value.js';
/* ------------------------------------------------------------------ */
/* 引数ヘルパ                                                          */
/* ------------------------------------------------------------------ */
/** 範囲は左上セル、未指定は空セルとして扱う。 */
function scalar(v) {
    return v === undefined ? null : firstOf(v);
}
function numArg(v) {
    return toNumber(scalar(v));
}
function intArg(v, fallback) {
    if (v === undefined)
        return fallback;
    const n = numArg(v);
    return isError(n) ? n : Math.trunc(n);
}
function boolArg(v, fallback) {
    if (v === undefined)
        return fallback;
    const x = scalar(v);
    if (isError(x))
        return x;
    if (typeof x === 'boolean')
        return x;
    const n = toNumber(x);
    if (isError(n))
        return n;
    return n !== 0;
}
function textArg(v) {
    const x = scalar(v);
    if (isError(x))
        return x;
    return toText(x);
}
/* ------------------------------------------------------------------ */
/* バイト単位の文字列処理 (DBCS)                                        */
/* ------------------------------------------------------------------ */
/**
 * 1 文字あたりのバイト数。
 * ASCII と半角カナ (U+FF61..U+FF9F) を 1 バイト、それ以外を 2 バイトとする。
 */
function charByteLen(ch) {
    const cp = ch.codePointAt(0);
    if (cp <= 0x7f)
        return 1;
    if (cp >= 0xff61 && cp <= 0xff9f)
        return 1;
    return 2;
}
/** 文字列のバイト長。 */
function byteLength(s) {
    let total = 0;
    for (const ch of s)
        total += charByteLen(ch);
    return total;
}
/** 文字列をバイトスロット列に展開する (2 バイト文字は 2 スロット)。 */
function byteSlots(s) {
    const slots = [];
    let charIndex = 0;
    for (const ch of s) {
        const bytes = charByteLen(ch);
        for (let b = 0; b < bytes; b++)
            slots.push({ charIndex, byteIndex: b, bytes, ch });
        charIndex++;
    }
    return slots;
}
/**
 * バイトスロット列を文字列に戻す。
 * 文字の一部しか含まれない場合は、その欠けた分を半角空白で埋める (Excel 互換)。
 */
function slotsToText(slots) {
    let out = '';
    let i = 0;
    while (i < slots.length) {
        const first = slots[i];
        let j = i;
        while (j < slots.length && slots[j].charIndex === first.charIndex)
            j++;
        const count = j - i;
        if (count === first.bytes && first.byteIndex === 0)
            out += first.ch;
        else
            out += ' '.repeat(count);
        i = j;
    }
    return out;
}
/** バイト範囲 [start, start + length) を 0 起点で切り出す。 */
function sliceBytes(s, start, length) {
    const slots = byteSlots(s);
    return slotsToText(slots.slice(start, start + length));
}
export const LENB = (args) => {
    const s = textArg(args[0]);
    return isError(s) ? s : byteLength(s);
};
export const LEFTB = (args) => {
    const s = textArg(args[0]);
    if (isError(s))
        return s;
    const n = args[1] === undefined ? 1 : numArg(args[1]);
    if (isError(n))
        return n;
    const count = Math.trunc(n);
    if (count <= 0)
        return '';
    return sliceBytes(s, 0, count);
};
export const RIGHTB = (args) => {
    const s = textArg(args[0]);
    if (isError(s))
        return s;
    const n = args[1] === undefined ? 1 : numArg(args[1]);
    if (isError(n))
        return n;
    const count = Math.trunc(n);
    if (count <= 0)
        return '';
    const total = byteLength(s);
    const start = Math.max(0, total - count);
    return sliceBytes(s, start, total - start);
};
export const MIDB = (args) => {
    const s = textArg(args[0]);
    if (isError(s))
        return s;
    const start = numArg(args[1]);
    if (isError(start))
        return start;
    const n = numArg(args[2]);
    if (isError(n))
        return n;
    const begin = Math.trunc(start);
    const count = Math.trunc(n);
    if (begin < 1 || count < 0)
        return ERR.VALUE();
    return sliceBytes(s, begin - 1, count);
};
/** 文字列内の各文字の開始バイト位置 (末尾に総バイト長を追加)。 */
function byteOffsets(s) {
    const offsets = [];
    let b = 0;
    for (const ch of s) {
        offsets.push(b);
        b += charByteLen(ch);
    }
    offsets.push(b);
    return offsets;
}
/**
 * バイト位置ベースの検索。startByte は 1 起点。
 * 見つかった文字の開始バイト位置 (1 起点) を返し、なければ -1。
 */
function byteSearch(needle, hay, startByte, caseInsensitive) {
    const offsets = byteOffsets(hay);
    const chars = [...hay];
    // startByte を含む (またはそれ以降の) 文字位置から探す。
    let ci = 0;
    while (ci < chars.length && offsets[ci] < startByte - 1)
        ci++;
    if (ci >= chars.length)
        return -1;
    const h = caseInsensitive ? hay.toLowerCase() : hay;
    const n = caseInsensitive ? needle.toLowerCase() : needle;
    const idx = h.indexOf(n, ci);
    if (idx < 0)
        return -1;
    // 小文字化で長さが変わる文字は稀。範囲外なら #VALUE! 扱い。
    return offsets[idx] ?? -1;
}
function findImpl(args, caseInsensitive) {
    const needle = textArg(args[0]);
    if (isError(needle))
        return needle;
    const hay = textArg(args[1]);
    if (isError(hay))
        return hay;
    const start = args[2] === undefined ? 1 : numArg(args[2]);
    if (isError(start))
        return start;
    const startByte = Math.trunc(start);
    if (startByte < 1)
        return ERR.VALUE();
    const pos = byteSearch(needle, hay, startByte, caseInsensitive);
    return pos < 0 ? ERR.VALUE() : pos + 1;
}
export const FINDB = (args) => findImpl(args, false);
export const SEARCHB = (args) => findImpl(args, true);
export const REPLACEB = (args) => {
    const s = textArg(args[0]);
    if (isError(s))
        return s;
    const start = numArg(args[1]);
    if (isError(start))
        return start;
    const n = numArg(args[2]);
    if (isError(n))
        return n;
    const replacement = textArg(args[3]);
    if (isError(replacement))
        return replacement;
    const begin = Math.trunc(start);
    const count = Math.trunc(n);
    if (begin < 1 || count < 0)
        return ERR.VALUE();
    const slots = byteSlots(s);
    const before = slotsToText(slots.slice(0, begin - 1));
    const after = slotsToText(slots.slice(begin - 1 + count));
    return before + replacement + after;
};
/* ------------------------------------------------------------------ */
/* 数値計算の基礎                                                      */
/* ------------------------------------------------------------------ */
/** 単調増加関数 f の逆関数を二分法で求める。 */
function invertIncreasing(f, p, lo, hi) {
    let a = lo;
    let b = hi;
    for (let i = 0; i < 200; i++) {
        const m = (a + b) / 2;
        if (f(m) < p)
            a = m;
        else
            b = m;
    }
    return (a + b) / 2;
}
/** 不完全ベータの逆関数 (0 <= p <= 1)。 */
function betaInv(p, a, b) {
    if (p <= 0)
        return 0;
    if (p >= 1)
        return 1;
    return invertIncreasing((x) => betaI(a, b, x), p, 0, 1);
}
/** 不完全ガンマ P の逆関数 (0 <= p < 1)。 */
function gammaInvP(a, p) {
    if (p <= 0)
        return 0;
    if (p >= 1)
        return Number.POSITIVE_INFINITY;
    let hi = Math.max(1, a);
    while (gammaP(a, hi) < p && hi < 1e300)
        hi *= 2;
    return invertIncreasing((x) => gammaP(a, x), p, 0, hi);
}
/** 二項分布の確率質量 (対数経由)。 */
function binomPmf(k, n, p) {
    if (k < 0 || k > n)
        return 0;
    if (p === 0)
        return k === 0 ? 1 : 0;
    if (p === 1)
        return k === n ? 1 : 0;
    const logC = lgamma(n + 1) - lgamma(k + 1) - lgamma(n - k + 1);
    return Math.exp(logC + k * Math.log(p) + (n - k) * Math.log1p(-p));
}
/** ポアソン分布の累積分布。 */
function poissonCdf(x, mean) {
    if (x < 0)
        return 0;
    if (mean === 0)
        return 1;
    const mode = Math.floor(mean);
    if (x <= mode) {
        let term = Math.exp(-mean + x * Math.log(mean) - lgamma(x + 1));
        let sum = 0;
        for (let k = x; k >= 0; k--) {
            sum += term;
            if (k > 0)
                term *= k / mean;
        }
        return Math.min(1, sum);
    }
    let term = Math.exp(-mean + mode * Math.log(mean) - lgamma(mode + 1));
    let sum = 0;
    let t = term;
    for (let k = mode; k >= 0; k--) {
        sum += t;
        if (k > 0)
            t *= k / mean;
    }
    t = term;
    for (let k = mode + 1; k <= x; k++) {
        t *= mean / k;
        sum += t;
        if (t < sum * 1e-17)
            break;
    }
    return Math.min(1, sum);
}
/** t 分布の累積分布関数。 */
function tCdf(x, df) {
    const ib = betaI(df / 2, 0.5, df / (df + x * x));
    return x >= 0 ? 1 - 0.5 * ib : 0.5 * ib;
}
/** 超幾何分布の確率質量。 */
function hypergeomPmf(k, n, K, N) {
    if (k < Math.max(0, n - (N - K)) || k > Math.min(n, K))
        return 0;
    const logP = lgamma(K + 1) - lgamma(k + 1) - lgamma(K - k + 1) +
        lgamma(N - K + 1) - lgamma(n - k + 1) - lgamma(N - K - n + k + 1) -
        (lgamma(N + 1) - lgamma(n + 1) - lgamma(N - n + 1));
    return Math.exp(logP);
}
/* ------------------------------------------------------------------ */
/* 旧互換名: 正規分布                                                  */
/* ------------------------------------------------------------------ */
export const NORMSDIST = (args) => {
    const z = numArg(args[0]);
    if (isError(z))
        return z;
    return normalCdf(z);
};
export const NORMSINV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    if (p <= 0 || p >= 1)
        return ERR.NUM();
    return normalInv(p);
};
export const NORMDIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const mean = numArg(args[1]);
    if (isError(mean))
        return mean;
    const sd = numArg(args[2]);
    if (isError(sd))
        return sd;
    const cumulative = boolArg(args[3], false);
    if (isError(cumulative))
        return cumulative;
    if (sd <= 0)
        return ERR.NUM();
    const z = (x - mean) / sd;
    return cumulative ? normalCdf(z) : normalPdf(z) / sd;
};
export const NORMINV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const mean = numArg(args[1]);
    if (isError(mean))
        return mean;
    const sd = numArg(args[2]);
    if (isError(sd))
        return sd;
    if (p <= 0 || p >= 1 || sd <= 0)
        return ERR.NUM();
    return mean + sd * normalInv(p);
};
/* ------------------------------------------------------------------ */
/* 旧互換名: 指数・ポアソン・二項                                       */
/* ------------------------------------------------------------------ */
export const EXPONDIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const lambda = numArg(args[1]);
    if (isError(lambda))
        return lambda;
    const cumulative = boolArg(args[2], false);
    if (isError(cumulative))
        return cumulative;
    if (x < 0 || lambda <= 0)
        return ERR.NUM();
    return cumulative ? 1 - Math.exp(-lambda * x) : lambda * Math.exp(-lambda * x);
};
export const POISSON = (args) => {
    const xRaw = numArg(args[0]);
    if (isError(xRaw))
        return xRaw;
    const mean = numArg(args[1]);
    if (isError(mean))
        return mean;
    const cumulative = boolArg(args[2], false);
    if (isError(cumulative))
        return cumulative;
    const x = Math.trunc(xRaw);
    if (!Number.isFinite(x) || !Number.isFinite(mean) || x < 0 || mean < 0)
        return ERR.NUM();
    if (cumulative)
        return poissonCdf(x, mean);
    if (mean === 0)
        return x === 0 ? 1 : 0;
    return Math.exp(-mean + x * Math.log(mean) - lgamma(x + 1));
};
export const BINOMDIST = (args) => {
    const xRaw = numArg(args[0]);
    if (isError(xRaw))
        return xRaw;
    const nRaw = numArg(args[1]);
    if (isError(nRaw))
        return nRaw;
    const p = numArg(args[2]);
    if (isError(p))
        return p;
    const cumulative = boolArg(args[3], false);
    if (isError(cumulative))
        return cumulative;
    const x = Math.trunc(xRaw);
    const n = Math.trunc(nRaw);
    if (!Number.isFinite(x) || !Number.isFinite(n) || n < 0 || x < 0 || x > n || p < 0 || p > 1) {
        return ERR.NUM();
    }
    if (!cumulative)
        return binomPmf(x, n, p);
    let sum = 0;
    for (let k = 0; k <= x; k++) {
        sum += binomPmf(k, n, p);
        if (k > Math.floor((n + 1) * p) && sum >= 1 - 1e-12)
            break;
    }
    return Math.min(1, sum);
};
/* ------------------------------------------------------------------ */
/* 旧互換名: ベータ分布                                                */
/* ------------------------------------------------------------------ */
export const BETADIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const alpha = numArg(args[1]);
    if (isError(alpha))
        return alpha;
    const beta = numArg(args[2]);
    if (isError(beta))
        return beta;
    const lower = args[3] === undefined ? 0 : numArg(args[3]);
    if (isError(lower))
        return lower;
    const upper = args[4] === undefined ? 1 : numArg(args[4]);
    if (isError(upper))
        return upper;
    if (alpha <= 0 || beta <= 0 || x < lower || x > upper || lower >= upper)
        return ERR.NUM();
    return betaI(alpha, beta, (x - lower) / (upper - lower));
};
export const BETAINV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const alpha = numArg(args[1]);
    if (isError(alpha))
        return alpha;
    const beta = numArg(args[2]);
    if (isError(beta))
        return beta;
    const lower = args[3] === undefined ? 0 : numArg(args[3]);
    if (isError(lower))
        return lower;
    const upper = args[4] === undefined ? 1 : numArg(args[4]);
    if (isError(upper))
        return upper;
    if (alpha <= 0 || beta <= 0 || p <= 0 || p > 1 || lower >= upper)
        return ERR.NUM();
    return lower + (upper - lower) * betaInv(p, alpha, beta);
};
/* ------------------------------------------------------------------ */
/* 旧互換名: カイ二乗分布                                              */
/* ------------------------------------------------------------------ */
export const CHIDIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df = intArg(args[1], 1);
    if (isError(df))
        return df;
    if (x < 0 || df < 1)
        return ERR.NUM();
    return 1 - gammaP(df / 2, x / 2);
};
export const CHIINV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const df = intArg(args[1], 1);
    if (isError(df))
        return df;
    if (p < 0 || p > 1 || df < 1)
        return ERR.NUM();
    if (p === 1)
        return 0;
    if (p === 0)
        return ERR.NUM();
    return 2 * gammaInvP(df / 2, 1 - p);
};
/* ------------------------------------------------------------------ */
/* 旧互換名: F 分布                                                    */
/* ------------------------------------------------------------------ */
export const FDIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df1 = intArg(args[1], 1);
    if (isError(df1))
        return df1;
    const df2 = intArg(args[2], 1);
    if (isError(df2))
        return df2;
    if (x < 0 || df1 < 1 || df2 < 1)
        return ERR.NUM();
    return 1 - betaI(df1 / 2, df2 / 2, (df1 * x) / (df1 * x + df2));
};
export const FINV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const df1 = intArg(args[1], 1);
    if (isError(df1))
        return df1;
    const df2 = intArg(args[2], 1);
    if (isError(df2))
        return df2;
    if (p <= 0 || p > 1 || df1 < 1 || df2 < 1)
        return ERR.NUM();
    if (p === 1)
        return 0;
    const y = betaInv(1 - p, df1 / 2, df2 / 2);
    return (df2 * y) / (df1 * (1 - y));
};
/* ------------------------------------------------------------------ */
/* 旧互換名: t 分布                                                    */
/* ------------------------------------------------------------------ */
export const TDIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df = intArg(args[1], 1);
    if (isError(df))
        return df;
    const tails = intArg(args[2], 1);
    if (isError(tails))
        return tails;
    if (x < 0 || df < 1 || (tails !== 1 && tails !== 2))
        return ERR.NUM();
    const oneTail = 1 - tCdf(x, df);
    return tails === 2 ? 2 * oneTail : oneTail;
};
export const TINV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const df = intArg(args[1], 1);
    if (isError(df))
        return df;
    if (p <= 0 || p > 1 || df < 1)
        return ERR.NUM();
    if (p === 1)
        return 0;
    const y = betaInv(p, df / 2, 0.5);
    return Math.sqrt((df * (1 - y)) / y);
};
/* ------------------------------------------------------------------ */
/* 旧互換名: ガンマ分布                                                */
/* ------------------------------------------------------------------ */
export const GAMMADIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const alpha = numArg(args[1]);
    if (isError(alpha))
        return alpha;
    const beta = numArg(args[2]);
    if (isError(beta))
        return beta;
    const cumulative = boolArg(args[3], false);
    if (isError(cumulative))
        return cumulative;
    if (x < 0 || alpha <= 0 || beta <= 0)
        return ERR.NUM();
    if (cumulative)
        return gammaP(alpha, x / beta);
    if (x === 0)
        return alpha < 1 ? ERR.NUM() : alpha === 1 ? 1 / beta : 0;
    const pdf = Math.exp((alpha - 1) * Math.log(x) - x / beta - alpha * Math.log(beta) - lgamma(alpha));
    return Number.isFinite(pdf) ? pdf : ERR.NUM();
};
export const GAMMAINV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const alpha = numArg(args[1]);
    if (isError(alpha))
        return alpha;
    const beta = numArg(args[2]);
    if (isError(beta))
        return beta;
    if (p < 0 || p >= 1 || alpha <= 0 || beta <= 0)
        return ERR.NUM();
    if (p === 0)
        return 0;
    return beta * gammaInvP(alpha, p);
};
/* ------------------------------------------------------------------ */
/* 旧互換名: 対数正規分布                                              */
/* ------------------------------------------------------------------ */
export const LOGNORMDIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const mean = numArg(args[1]);
    if (isError(mean))
        return mean;
    const sd = numArg(args[2]);
    if (isError(sd))
        return sd;
    if (x <= 0 || sd <= 0)
        return ERR.NUM();
    return normalCdf((Math.log(x) - mean) / sd);
};
export const LOGINV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const mean = numArg(args[1]);
    if (isError(mean))
        return mean;
    const sd = numArg(args[2]);
    if (isError(sd))
        return sd;
    if (p <= 0 || p >= 1 || sd <= 0)
        return ERR.NUM();
    return Math.exp(mean + sd * normalInv(p));
};
/* ------------------------------------------------------------------ */
/* 旧互換名: 超幾何・負の二項・ワイブル                                */
/* ------------------------------------------------------------------ */
export const HYPGEOMDIST = (args) => {
    const sampleS = intArg(args[0], 0);
    if (isError(sampleS))
        return sampleS;
    const numberSample = intArg(args[1], 0);
    if (isError(numberSample))
        return numberSample;
    const populationS = intArg(args[2], 0);
    if (isError(populationS))
        return populationS;
    const numberPop = intArg(args[3], 0);
    if (isError(numberPop))
        return numberPop;
    const low = Math.max(0, numberSample - (numberPop - populationS));
    const high = Math.min(numberSample, populationS);
    if (numberPop <= 0 ||
        numberSample < 0 ||
        numberSample > numberPop ||
        populationS < 0 ||
        populationS > numberPop ||
        sampleS < low ||
        sampleS > high) {
        return ERR.NUM();
    }
    return hypergeomPmf(sampleS, numberSample, populationS, numberPop);
};
export const NEGBINOMDIST = (args) => {
    const fRaw = intArg(args[0], 0);
    if (isError(fRaw))
        return fRaw;
    const sRaw = intArg(args[1], 1);
    if (isError(sRaw))
        return sRaw;
    const p = numArg(args[2]);
    if (isError(p))
        return p;
    const f = fRaw;
    const s = sRaw;
    if (f < 0 || s < 1 || p < 0 || p > 1)
        return ERR.NUM();
    if (p === 0)
        return 0;
    if (p === 1)
        return f === 0 ? 1 : 0;
    const logC = lgamma(f + s) - lgamma(f + 1) - lgamma(s);
    return Math.exp(logC + s * Math.log(p) + f * Math.log1p(-p));
};
export const WEIBULL = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const alpha = numArg(args[1]);
    if (isError(alpha))
        return alpha;
    const beta = numArg(args[2]);
    if (isError(beta))
        return beta;
    const cumulative = boolArg(args[3], false);
    if (isError(cumulative))
        return cumulative;
    if (x < 0 || alpha <= 0 || beta <= 0)
        return ERR.NUM();
    const z = x / beta;
    if (cumulative)
        return 1 - Math.exp(-Math.pow(z, alpha));
    const pdf = (alpha / beta) * Math.pow(z, alpha - 1) * Math.exp(-Math.pow(z, alpha));
    return Number.isFinite(pdf) ? pdf : ERR.NUM();
};
/* ------------------------------------------------------------------ */
/* 旧互換名: 信頼区間                                                  */
/* ------------------------------------------------------------------ */
export const CONFIDENCE = (args) => {
    const alpha = numArg(args[0]);
    if (isError(alpha))
        return alpha;
    const sd = numArg(args[1]);
    if (isError(sd))
        return sd;
    const nRaw = numArg(args[2]);
    if (isError(nRaw))
        return nRaw;
    const n = Math.trunc(nRaw);
    if (alpha <= 0 || alpha >= 1 || sd <= 0 || n < 1)
        return ERR.NUM();
    return normalInv(1 - alpha / 2) * (sd / Math.sqrt(n));
};
/* ------------------------------------------------------------------ */
/* 関数表                                                              */
/* ------------------------------------------------------------------ */
export const TEXT4_FUNCTIONS = {
    LENB,
    LEFTB,
    RIGHTB,
    MIDB,
    FINDB,
    SEARCHB,
    REPLACEB,
    BETADIST,
    BETAINV,
    BINOMDIST,
    CHIDIST,
    CHIINV,
    FDIST,
    FINV,
    TDIST,
    TINV,
    NORMSDIST,
    NORMSINV,
    NORMDIST,
    NORMINV,
    EXPONDIST,
    POISSON,
    GAMMADIST,
    GAMMAINV,
    LOGNORMDIST,
    LOGINV,
    HYPGEOMDIST,
    NEGBINOMDIST,
    WEIBULL,
    CONFIDENCE,
};
