/**
 * 分布関数 (第 2 群)。
 *
 *  - ベータ分布: BETA.DIST / BETA.INV
 *  - カイ二乗分布: CHISQ.DIST / CHISQ.INV / CHISQ.DIST.RT
 *  - F 分布: F.DIST / F.INV
 *  - t 分布: T.DIST / T.INV / T.DIST.2T / T.INV.2T
 *  - ガンマ分布: GAMMA.DIST / GAMMA.INV
 *  - 超幾何分布: HYPGEOM.DIST
 *  - 対数正規分布: LOGNORM.DIST / LOGNORM.INV
 *  - 負の二項分布: NEGBINOM.DIST
 *  - ワイブル分布: WEIBULL.DIST
 *  - 二項分布 (区間): BINOM.DIST.RANGE
 *  - 信頼区間: CONFIDENCE.NORM / CONFIDENCE.T
 *
 * 数値は近似でよいが、Excel と同じ定義域チェックを行う。
 * 特殊関数 (lgamma / 不完全ベータ / 不完全ガンマ) は ../math-special.ts を使う。
 */
import { firstOf } from '../evaluator.js';
import { betaI, erf, gammaP, lgamma, normalInv } from '../math-special.js';
import { ERR, isError, toNumber } from '../value.js';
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
/* ------------------------------------------------------------------ */
/* 特殊関数                                                            */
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
/* ------------------------------------------------------------------ */
/* 各分布の密度・累積                                                  */
/* ------------------------------------------------------------------ */
/** 二項係数を含む確率質量 (対数経由)。 */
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
function tCdf(x, df) {
    const ib = betaI(df / 2, 0.5, df / (df + x * x));
    return x >= 0 ? 1 - 0.5 * ib : 0.5 * ib;
}
/* ------------------------------------------------------------------ */
/* ベータ分布                                                          */
/* ------------------------------------------------------------------ */
export const BETA_DIST = (args) => {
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
    const lower = args[4] === undefined ? 0 : numArg(args[4]);
    if (isError(lower))
        return lower;
    const upper = args[5] === undefined ? 1 : numArg(args[5]);
    if (isError(upper))
        return upper;
    if (alpha <= 0 || beta <= 0 || x < lower || x > upper || lower >= upper)
        return ERR.NUM();
    const z = (x - lower) / (upper - lower);
    if (cumulative)
        return betaI(alpha, beta, z);
    const logPdf = (alpha - 1) * Math.log(z) +
        (beta - 1) * Math.log1p(-z) -
        (lgamma(alpha) + lgamma(beta) - lgamma(alpha + beta)) -
        Math.log(upper - lower);
    const pdf = Math.exp(logPdf);
    return Number.isFinite(pdf) ? pdf : ERR.NUM();
};
export const BETA_INV = (args) => {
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
/* カイ二乗分布                                                        */
/* ------------------------------------------------------------------ */
function chisqDf(v) {
    const df = intArg(v, 1);
    if (isError(df))
        return df;
    return df;
}
export const CHISQ_DIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df = chisqDf(args[1]);
    if (isError(df))
        return df;
    const cumulative = boolArg(args[2], false);
    if (isError(cumulative))
        return cumulative;
    if (x < 0 || df < 1)
        return ERR.NUM();
    if (cumulative)
        return gammaP(df / 2, x / 2);
    if (x === 0)
        return df < 2 ? ERR.NUM() : df === 2 ? 0.5 : 0;
    const pdf = Math.exp((df / 2 - 1) * Math.log(x) - x / 2 - (df / 2) * Math.log(2) - lgamma(df / 2));
    return Number.isFinite(pdf) ? pdf : ERR.NUM();
};
export const CHISQ_INV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const df = chisqDf(args[1]);
    if (isError(df))
        return df;
    if (p < 0 || p >= 1 || df < 1)
        return ERR.NUM();
    if (p === 0)
        return 0;
    return 2 * gammaInvP(df / 2, p);
};
export const CHISQ_DIST_RT = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df = chisqDf(args[1]);
    if (isError(df))
        return df;
    if (x < 0 || df < 1)
        return ERR.NUM();
    return 1 - gammaP(df / 2, x / 2);
};
/* ------------------------------------------------------------------ */
/* F 分布                                                              */
/* ------------------------------------------------------------------ */
function fDf(v) {
    return intArg(v, 1);
}
export const F_DIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df1 = fDf(args[1]);
    if (isError(df1))
        return df1;
    const df2 = fDf(args[2]);
    if (isError(df2))
        return df2;
    const cumulative = boolArg(args[3], false);
    if (isError(cumulative))
        return cumulative;
    if (x < 0 || df1 < 1 || df2 < 1)
        return ERR.NUM();
    if (cumulative)
        return betaI(df1 / 2, df2 / 2, (df1 * x) / (df1 * x + df2));
    if (x === 0)
        return df1 < 2 ? ERR.NUM() : df1 === 2 ? 1 : 0;
    const logPdf = (df1 / 2) * Math.log(df1) +
        (df2 / 2) * Math.log(df2) +
        (df1 / 2 - 1) * Math.log(x) -
        (lgamma(df1 / 2) + lgamma(df2 / 2) - lgamma((df1 + df2) / 2)) -
        ((df1 + df2) / 2) * Math.log(df2 + df1 * x);
    const pdf = Math.exp(logPdf);
    return Number.isFinite(pdf) ? pdf : ERR.NUM();
};
export const F_INV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const df1 = fDf(args[1]);
    if (isError(df1))
        return df1;
    const df2 = fDf(args[2]);
    if (isError(df2))
        return df2;
    if (p < 0 || p >= 1 || df1 < 1 || df2 < 1)
        return ERR.NUM();
    if (p === 0)
        return 0;
    const y = betaInv(p, df1 / 2, df2 / 2);
    return (df2 * y) / (df1 * (1 - y));
};
/* ------------------------------------------------------------------ */
/* t 分布                                                              */
/* ------------------------------------------------------------------ */
function tDf(v) {
    return intArg(v, 1);
}
export const T_DIST = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df = tDf(args[1]);
    if (isError(df))
        return df;
    const cumulative = boolArg(args[2], false);
    if (isError(cumulative))
        return cumulative;
    if (df < 1)
        return ERR.NUM();
    if (cumulative)
        return tCdf(x, df);
    const pdf = Math.exp(lgamma((df + 1) / 2) -
        lgamma(df / 2) -
        0.5 * Math.log(df * Math.PI) -
        ((df + 1) / 2) * Math.log1p((x * x) / df));
    return Number.isFinite(pdf) ? pdf : ERR.NUM();
};
export const T_INV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const df = tDf(args[1]);
    if (isError(df))
        return df;
    if (p <= 0 || p >= 1 || df < 1)
        return ERR.NUM();
    if (p === 0.5)
        return 0;
    const tail = p < 0.5 ? 2 * p : 2 * (1 - p);
    const y = betaInv(tail, df / 2, 0.5);
    const t = Math.sqrt((df * (1 - y)) / y);
    return p < 0.5 ? -t : t;
};
export const T_DIST_2T = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df = tDf(args[1]);
    if (isError(df))
        return df;
    if (x < 0 || df < 1)
        return ERR.NUM();
    return betaI(df / 2, 0.5, df / (df + x * x));
};
export const T_INV_2T = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const df = tDf(args[1]);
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
/* ガンマ分布                                                          */
/* ------------------------------------------------------------------ */
export const GAMMA_DIST = (args) => {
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
export const GAMMA_INV = (args) => {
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
/* 超幾何分布                                                          */
/* ------------------------------------------------------------------ */
/** 超幾何分布の確率質量。 */
function hypergeomPmf(k, n, K, N) {
    if (k < Math.max(0, n - (N - K)) || k > Math.min(n, K))
        return 0;
    const logP = lgamma(K + 1) - lgamma(k + 1) - lgamma(K - k + 1) +
        lgamma(N - K + 1) - lgamma(n - k + 1) - lgamma(N - K - n + k + 1) -
        (lgamma(N + 1) - lgamma(n + 1) - lgamma(N - n + 1));
    return Math.exp(logP);
}
export const HYPGEOM_DIST = (args) => {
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
    const cumulative = boolArg(args[4], false);
    if (isError(cumulative))
        return cumulative;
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
    if (!cumulative)
        return hypergeomPmf(sampleS, numberSample, populationS, numberPop);
    let sum = 0;
    for (let k = low; k <= sampleS; k++)
        sum += hypergeomPmf(k, numberSample, populationS, numberPop);
    return Math.min(1, sum);
};
/* ------------------------------------------------------------------ */
/* 対数正規分布                                                        */
/* ------------------------------------------------------------------ */
export const LOGNORM_DIST = (args) => {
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
    if (x <= 0 || sd <= 0)
        return ERR.NUM();
    const z = (Math.log(x) - mean) / sd;
    if (cumulative) {
        // 標準正規分布の累積 (0.5 * erfc の近似ではなく erf を自前定義)
        return 0.5 * (1 + erf(z / Math.SQRT2));
    }
    return Math.exp(-(z * z) / 2) / (x * sd * Math.sqrt(2 * Math.PI));
};
export const LOGNORM_INV = (args) => {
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
/* 負の二項分布                                                        */
/* ------------------------------------------------------------------ */
export const NEGBINOM_DIST = (args) => {
    const fRaw = intArg(args[0], 0);
    if (isError(fRaw))
        return fRaw;
    const sRaw = intArg(args[1], 1);
    if (isError(sRaw))
        return sRaw;
    const p = numArg(args[2]);
    if (isError(p))
        return p;
    const cumulative = boolArg(args[3], false);
    if (isError(cumulative))
        return cumulative;
    const f = fRaw;
    const s = sRaw;
    if (f < 0 || s < 1 || p < 0 || p > 1)
        return ERR.NUM();
    const pmf = (k) => {
        if (p === 0)
            return 0;
        if (p === 1)
            return k === 0 ? 1 : 0;
        const logC = lgamma(k + s) - lgamma(k + 1) - lgamma(s);
        return Math.exp(logC + s * Math.log(p) + k * Math.log1p(-p));
    };
    if (!cumulative)
        return pmf(f);
    let sum = 0;
    for (let k = 0; k <= f; k++) {
        sum += pmf(k);
        if (k > 0 && sum >= 1 - 1e-15)
            break;
    }
    return Math.min(1, sum);
};
/* ------------------------------------------------------------------ */
/* ワイブル分布                                                        */
/* ------------------------------------------------------------------ */
export const WEIBULL_DIST = (args) => {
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
/* 二項分布 (区間)                                                     */
/* ------------------------------------------------------------------ */
export const BINOM_DIST_RANGE = (args) => {
    const trialsRaw = intArg(args[0], 0);
    if (isError(trialsRaw))
        return trialsRaw;
    const p = numArg(args[1]);
    if (isError(p))
        return p;
    const sRaw = intArg(args[2], 0);
    if (isError(sRaw))
        return sRaw;
    const s2Raw = intArg(args[3], sRaw);
    if (isError(s2Raw))
        return s2Raw;
    const n = trialsRaw;
    const s = sRaw;
    const s2 = s2Raw;
    if (n < 0 || p < 0 || p > 1 || s < 0 || s > n || s2 < s || s2 > n)
        return ERR.NUM();
    let sum = 0;
    for (let k = s; k <= s2; k++)
        sum += binomPmf(k, n, p);
    return Math.min(1, sum);
};
/* ------------------------------------------------------------------ */
/* 信頼区間                                                            */
/* ------------------------------------------------------------------ */
export const CONFIDENCE_NORM = (args) => {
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
export const CONFIDENCE_T = (args) => {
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
    if (n === 1)
        return ERR.DIV0();
    const df = n - 1;
    const y = betaInv(alpha, df / 2, 0.5);
    const t = Math.sqrt((df * (1 - y)) / y);
    return t * (sd / Math.sqrt(n));
};
/* ------------------------------------------------------------------ */
/* 関数表                                                              */
/* ------------------------------------------------------------------ */
export const DIST2_FUNCTIONS = {
    'BETA.DIST': BETA_DIST,
    'BETA.INV': BETA_INV,
    'CHISQ.DIST': CHISQ_DIST,
    'CHISQ.INV': CHISQ_INV,
    'CHISQ.DIST.RT': CHISQ_DIST_RT,
    'F.DIST': F_DIST,
    'F.INV': F_INV,
    'T.DIST': T_DIST,
    'T.INV': T_INV,
    'T.DIST.2T': T_DIST_2T,
    'T.INV.2T': T_INV_2T,
    'GAMMA.DIST': GAMMA_DIST,
    'GAMMA.INV': GAMMA_INV,
    'HYPGEOM.DIST': HYPGEOM_DIST,
    'LOGNORM.DIST': LOGNORM_DIST,
    'LOGNORM.INV': LOGNORM_INV,
    'NEGBINOM.DIST': NEGBINOM_DIST,
    'WEIBULL.DIST': WEIBULL_DIST,
    'BINOM.DIST.RANGE': BINOM_DIST_RANGE,
    'CONFIDENCE.NORM': CONFIDENCE_NORM,
    'CONFIDENCE.T': CONFIDENCE_T,
};
