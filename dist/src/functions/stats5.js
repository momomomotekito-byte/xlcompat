/**
 * 統計・分布関数 (第 5 弾)。
 *
 *  - F 分布の右裾: F.DIST.RT / F.INV.RT
 *  - t 分布の右裾: T.DIST.RT
 *  - カイ二乗分布の右裾逆関数: CHISQ.INV.RT
 *  - 対数ガンマ: GAMMALN.PRECISE
 *
 * 既存の dist2.ts の特殊関数は非公開なので、このファイル内で
 * 不完全ガンマ・不完全ベータ (Lentz 法) を自前実装する。
 */
import { firstOf } from '../evaluator.js';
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
/* ------------------------------------------------------------------ */
/* 特殊関数 (Lanczos + Lentz 連分数)                                    */
/* ------------------------------------------------------------------ */
/** 対数ガンマ (Lanczos, g=7, n=9)。 */
function lgamma(x) {
    const g = 7;
    const c = [
        0.99999999999980993,
        676.5203681218851,
        -1259.1392167224028,
        771.32342877765313,
        -176.61502916214059,
        12.507343278686905,
        -0.13857109526572012,
        9.9843695780195716e-6,
        1.5056327351493116e-7,
    ];
    if (x < 0.5) {
        return Math.log(Math.PI / Math.sin(Math.PI * x)) - lgamma(1 - x);
    }
    const z = x - 1;
    let sum = c[0];
    for (let i = 1; i < g + 2; i++)
        sum += c[i] / (z + i);
    const t = z + g + 0.5;
    return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(sum);
}
const EPS = 1e-15;
const FPMIN = 1e-300;
const MAX_ITER = 300;
/** 正則化不完全ガンマ P(a, x)。 */
function gammaP(a, x) {
    if (a <= 0 || x < 0)
        return Number.NaN;
    if (x === 0)
        return 0;
    if (x < a + 1) {
        // 級数展開
        let term = 1 / a;
        let sum = term;
        let ap = a;
        for (let n = 0; n < MAX_ITER; n++) {
            ap += 1;
            term *= x / ap;
            sum += term;
            if (Math.abs(term) < Math.abs(sum) * EPS)
                break;
        }
        return Math.min(1, sum * Math.exp(-x + a * Math.log(x) - lgamma(a)));
    }
    // 連分数 (Lentz 法) で Q を求めて 1-Q
    return 1 - gammaQcf(a, x);
}
/** 正則化不完全ガンマ Q(a, x) の連分数 (Lentz 法)。 */
function gammaQcf(a, x) {
    let b = x + 1 - a;
    let c = 1 / FPMIN;
    let d = 1 / b;
    let h = d;
    for (let i = 1; i <= MAX_ITER; i++) {
        const an = -i * (i - a);
        b += 2;
        d = an * d + b;
        if (Math.abs(d) < FPMIN)
            d = FPMIN;
        c = b + an / c;
        if (Math.abs(c) < FPMIN)
            c = FPMIN;
        d = 1 / d;
        const delta = d * c;
        h *= delta;
        if (Math.abs(delta - 1) < EPS)
            break;
    }
    return Math.exp(-x + a * Math.log(x) - lgamma(a)) * h;
}
/** 不完全ベータの連分数 (Lentz 法)。 */
function betaCf(a, b, x) {
    const qab = a + b;
    const qap = a + 1;
    const qam = a - 1;
    let c = 1;
    let d = 1 - (qab * x) / qap;
    if (Math.abs(d) < FPMIN)
        d = FPMIN;
    d = 1 / d;
    let h = d;
    for (let m = 1; m <= MAX_ITER; m++) {
        const m2 = 2 * m;
        let aa = (m * (b - m) * x) / ((qam + m2) * (a + m2));
        d = 1 + aa * d;
        if (Math.abs(d) < FPMIN)
            d = FPMIN;
        c = 1 + aa / c;
        if (Math.abs(c) < FPMIN)
            c = FPMIN;
        d = 1 / d;
        h *= d * c;
        aa = (-(a + m) * (qab + m) * x) / ((a + m2) * (qap + m2));
        d = 1 + aa * d;
        if (Math.abs(d) < FPMIN)
            d = FPMIN;
        c = 1 + aa / c;
        if (Math.abs(c) < FPMIN)
            c = FPMIN;
        d = 1 / d;
        const delta = d * c;
        h *= delta;
        if (Math.abs(delta - 1) < EPS)
            break;
    }
    return h;
}
/** 正則化不完全ベータ I_x(a, b)。 */
function betaI(a, b, x) {
    if (a <= 0 || b <= 0)
        return Number.NaN;
    if (x <= 0)
        return 0;
    if (x >= 1)
        return 1;
    const bt = Math.exp(lgamma(a + b) - lgamma(a) - lgamma(b) + a * Math.log(x) + b * Math.log1p(-x));
    if (x < (a + 1) / (a + b + 2))
        return (bt * betaCf(a, b, x)) / a;
    return 1 - (bt * betaCf(b, a, 1 - x)) / b;
}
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
/* F 分布 (右裾)                                                       */
/* ------------------------------------------------------------------ */
function fDf(v) {
    return intArg(v, 1);
}
/** F 分布の右裾確率 P(F > x)。 */
function fSurvival(x, df1, df2) {
    // I の引数を入れ替えると右裾になる
    return betaI(df2 / 2, df1 / 2, df2 / (df2 + df1 * x));
}
export const F_DIST_RT = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df1 = fDf(args[1]);
    if (isError(df1))
        return df1;
    const df2 = fDf(args[2]);
    if (isError(df2))
        return df2;
    if (x < 0 || df1 < 1 || df2 < 1)
        return ERR.NUM();
    return fSurvival(x, df1, df2);
};
export const F_INV_RT = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    const df1 = fDf(args[1]);
    if (isError(df1))
        return df1;
    const df2 = fDf(args[2]);
    if (isError(df2))
        return df2;
    if (p <= 0 || p > 1 || df1 < 1 || df2 < 1)
        return ERR.NUM();
    if (p === 1)
        return 0;
    // P(F > x) = I_y(df2/2, df1/2), y = df2 / (df2 + df1 x)
    const y = betaInv(p, df2 / 2, df1 / 2);
    if (y <= 0)
        return Number.POSITIVE_INFINITY;
    if (y >= 1)
        return 0;
    return (df2 * (1 - y)) / (df1 * y);
};
/* ------------------------------------------------------------------ */
/* t 分布 (右裾)                                                       */
/* ------------------------------------------------------------------ */
function tDf(v) {
    return intArg(v, 1);
}
export const T_DIST_RT = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    const df = tDf(args[1]);
    if (isError(df))
        return df;
    if (df < 1)
        return ERR.NUM();
    const ib = betaI(df / 2, 0.5, df / (df + x * x));
    return x >= 0 ? 0.5 * ib : 1 - 0.5 * ib;
};
/* ------------------------------------------------------------------ */
/* カイ二乗分布 (右裾逆関数)                                           */
/* ------------------------------------------------------------------ */
export const CHISQ_INV_RT = (args) => {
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
    return 2 * gammaInvP(df / 2, 1 - p);
};
/* ------------------------------------------------------------------ */
/* 対数ガンマ                                                          */
/* ------------------------------------------------------------------ */
export const GAMMALN_PRECISE = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    if (x <= 0)
        return ERR.NUM();
    const value = lgamma(x);
    return Number.isFinite(value) ? value : ERR.NUM();
};
/* ------------------------------------------------------------------ */
/* 関数表                                                              */
/* ------------------------------------------------------------------ */
export const STATS5_FUNCTIONS = {
    'F.DIST.RT': F_DIST_RT,
    'F.INV.RT': F_INV_RT,
    'T.DIST.RT': T_DIST_RT,
    'CHISQ.INV.RT': CHISQ_INV_RT,
    'GAMMALN.PRECISE': GAMMALN_PRECISE,
};
