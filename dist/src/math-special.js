/**
 * 数学的特殊関数の共通実装。
 *
 * dist.ts / dist2.ts / text4.ts / math3.ts / stats3.ts に重複していた
 * 実装をここに集約する。数値は各ファイルにあった実装と同じ定義・同じ反復を
 * 使う (精度・戻り値を変えない)。
 *
 *  - 誤差関数: erf / erfc
 *  - 標準正規: normalCdf / normalPdf / normalInv
 *  - ガンマ: lgamma / gammaP / gammaQ
 *  - ベータ: betaI
 */
const SQRT2 = Math.SQRT2;
const INV_SQRT_2PI = 1 / Math.sqrt(2 * Math.PI);
const EPS = 1e-15;
const FPMIN = 1e-300;
const MAX_ITER = 300;
/* ------------------------------------------------------------------ */
/* 誤差関数                                                            */
/* ------------------------------------------------------------------ */
/** erfc(x) for x > 0 via modified Lentz continued fraction. */
function erfcContinuedFraction(x) {
    const tiny = 1e-300;
    let f = x;
    let c = f;
    let d = 0;
    for (let n = 1; n <= 300; n++) {
        const a = n / 2;
        const b = x;
        d = b + a * d;
        if (d === 0)
            d = tiny;
        c = b + a / c;
        if (c === 0)
            c = tiny;
        d = 1 / d;
        const delta = c * d;
        f *= delta;
        if (Math.abs(delta - 1) < 1e-16)
            break;
    }
    return Math.exp(-x * x) / Math.sqrt(Math.PI) / f;
}
/**
 * erf の高精度実装。
 * |x| < 2 はマクローリン級数、それ以外は erfc の連分数 (Lentz 法)。
 */
export function erf(x) {
    if (x === 0)
        return 0;
    const sign = x < 0 ? -1 : 1;
    const ax = Math.abs(x);
    if (ax < 2) {
        // erf(x) = 2/sqrt(pi) * sum_{n>=0} (-1)^n x^(2n+1) / (n! (2n+1))
        let sum = 0;
        let t = ax; // (-1)^n x^(2n+1) / n!
        for (let n = 0; n < 200; n++) {
            sum += t / (2 * n + 1);
            t *= (-ax * ax) / (n + 1);
            if (Math.abs(t) < 1e-18)
                break;
        }
        return sign * (2 / Math.sqrt(Math.PI)) * sum;
    }
    return sign * (1 - erfcContinuedFraction(ax));
}
/** 相補誤差関数 erfc(x) = 1 - erf(x) (大きな x でも精度を保つ)。 */
export function erfc(x) {
    if (x < 0)
        return 2 - erfc(-x);
    if (x < 2)
        return 1 - erf(x);
    return erfcContinuedFraction(x);
}
/* ------------------------------------------------------------------ */
/* 標準正規分布                                                        */
/* ------------------------------------------------------------------ */
/** 標準正規分布の累積分布関数。 */
export function normalCdf(z) {
    return 0.5 * (1 + erf(z / SQRT2));
}
/** 標準正規分布の確率密度関数。 */
export function normalPdf(z) {
    return INV_SQRT_2PI * Math.exp(-0.5 * z * z);
}
/**
 * 標準正規分布の逆累積分布関数。
 * Acklam の有理近似 (相対誤差 ~1e-9) を使う。0 < p < 1 は呼び出し側で検査済み。
 */
function normalInvApprox(p) {
    const a1 = -3.969683028665376e1;
    const a2 = 2.209460984245205e2;
    const a3 = -2.759285104469687e2;
    const a4 = 1.38357751867269e2;
    const a5 = -3.066479806614716e1;
    const a6 = 2.506628277459239;
    const b1 = -5.447609879822406e1;
    const b2 = 1.615858368580409e2;
    const b3 = -1.556989798598866e2;
    const b4 = 6.680131188771972e1;
    const b5 = -1.328068155288572e1;
    const c1 = -7.784894002430293e-3;
    const c2 = -3.223964580411365e-1;
    const c3 = -2.400758277161838;
    const c4 = -2.549732539343734;
    const c5 = 4.374664141464968;
    const c6 = 2.938163982698783;
    const d1 = 7.784695709041462e-3;
    const d2 = 3.224671290700398e-1;
    const d3 = 2.445134137142996;
    const d4 = 3.754408661907416;
    const pLow = 0.02425;
    const pHigh = 1 - pLow;
    if (p < pLow) {
        const q = Math.sqrt(-2 * Math.log(p));
        return ((((((c1 * q + c2) * q + c3) * q + c4) * q + c5) * q + c6) /
            ((((d1 * q + d2) * q + d3) * q + d4) * q + 1));
    }
    if (p <= pHigh) {
        const q = p - 0.5;
        const r = q * q;
        return (((((((a1 * r + a2) * r + a3) * r + a4) * r + a5) * r + a6) * q) /
            (((((b1 * r + b2) * r + b3) * r + b4) * r + b5) * r + 1));
    }
    const q = Math.sqrt(-2 * Math.log(1 - p));
    return (-(((((c1 * q + c2) * q + c3) * q + c4) * q + c5) * q + c6) /
        ((((d1 * q + d2) * q + d3) * q + d4) * q + 1));
}
/** 近似値に Newton 法を 1 回かけた標準正規逆累積。 */
export function normalInv(p) {
    const z = normalInvApprox(p);
    const pdf = normalPdf(z);
    return pdf === 0 ? z : z - (normalCdf(z) - p) / pdf;
}
/* ------------------------------------------------------------------ */
/* ガンマ関数                                                          */
/* ------------------------------------------------------------------ */
/**
 * 対数ガンマ関数 (Lanczos 近似, g=7, n=9)。
 * Excel の GAMMALN 同様、自然対数を返す。
 */
export function lgamma(x) {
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
        // 反射公式で 0.5 以上に持ち上げる
        return Math.log(Math.PI / Math.sin(Math.PI * x)) - lgamma(1 - x);
    }
    const z = x - 1;
    let sum = c[0];
    for (let i = 1; i < g + 2; i++)
        sum += c[i] / (z + i);
    const t = z + g + 0.5;
    return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(sum);
}
/** 正則化不完全ガンマ Q(a, x) を連分数 (Lentz) で求める。 */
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
/** 正則化不完全ガンマ P(a, x) (級数展開と連分数の使い分け)。 */
export function gammaP(a, x) {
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
    // 連分数 (Lentz) で Q を求めて 1-Q
    return 1 - gammaQcf(a, x);
}
/** 正則化不完全ガンマ Q(a, x) = 1 - P(a, x)。 */
export function gammaQ(a, x) {
    return 1 - gammaP(a, x);
}
/* ------------------------------------------------------------------ */
/* ベータ関数                                                          */
/* ------------------------------------------------------------------ */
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
/** 正則化不完全ベータ I_x(a, b) (対称性で収束の良い側を使う)。 */
export function betaI(a, b, x) {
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
