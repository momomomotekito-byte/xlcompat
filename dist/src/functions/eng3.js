/**
 * エンジニアリング関数 (第 3 弾)。
 *
 *  - 誤差関数: ERF, ERF.PRECISE, ERFC, ERFC.PRECISE
 *  - ベッセル関数: BESSELI, BESSELJ, BESSELK, BESSELY
 *  - 複素三角関数: IMTAN, IMSEC, IMCSC, IMCOT, IMSINH, IMCOSH, IMSECH, IMCSCH
 *
 * ベッセル関数は x が小さい領域では級数展開、大きい領域では漸近展開を使い、
 * 次数方向は漸化式で求める (整数次専用)。近似精度は実用上十分な程度。
 */
import { firstOf } from '../evaluator.js';
import { ERR, isError, numberToText, toNumber } from '../value.js';
// ---------------------------------------------------------------------------
// 引数ヘルパー
// ---------------------------------------------------------------------------
/** 先頭セルを数値として読む。 */
function numArg(arg) {
    if (arg === undefined)
        return ERR.VALUE();
    const v = firstOf(arg);
    if (isError(v))
        return v;
    return toNumber(v);
}
const EULER_GAMMA = 0.5772156649015329;
// ---------------------------------------------------------------------------
// 誤差関数
// ---------------------------------------------------------------------------
/** erf(x) = 2/√π Σ (-1)^k x^(2k+1) / (k! (2k+1))。|x| が小さいとき用。 */
function erfSeries(x) {
    const x2 = x * x;
    let term = x; // (-1)^k x^(2k+1) / k!
    let sum = x;
    for (let k = 1; k < 500; k++) {
        term *= -x2 / k;
        const add = term / (2 * k + 1);
        sum += add;
        if (Math.abs(add) < 1e-18 * Math.abs(sum))
            break;
    }
    return (2 / Math.sqrt(Math.PI)) * sum;
}
/**
 * erfc(x) の連分数 (x > 0 で高精度):
 * erfc(x) = e^(-x²)/√π · 1/(x + 1/2/(x + 1/(x + 3/2/(x + 2/(x + ...)))))
 * 修正 Lentz 法で評価する。
 */
function erfcContinued(x) {
    const tiny = 1e-300;
    let f = x;
    let c = f;
    let d = 0;
    let h = f;
    for (let n = 1; n < 500; n++) {
        const a = n / 2;
        d = x + a * d;
        if (d === 0)
            d = tiny;
        c = x + a / c;
        if (c === 0)
            c = tiny;
        d = 1 / d;
        const delta = c * d;
        h *= delta;
        if (Math.abs(delta - 1) < 1e-17)
            break;
    }
    return Math.exp(-x * x) / Math.sqrt(Math.PI) / h;
}
function erf(x) {
    if (x === 0 || !Number.isFinite(x))
        return x;
    const ax = Math.abs(x);
    const r = ax < 2 ? erfSeries(ax) : 1 - erfcContinued(ax);
    return x < 0 ? -r : r;
}
function erfc(x) {
    if (!Number.isFinite(x))
        return x > 0 ? 0 : 2;
    if (x < 0)
        return 1 + erf(-x);
    return x < 2 ? 1 - erfSeries(x) : erfcContinued(x);
}
const ERF = (args) => {
    const lower = numArg(args[0]);
    if (isError(lower))
        return lower;
    if (args[1] === undefined)
        return erf(lower);
    const upper = numArg(args[1]);
    if (isError(upper))
        return upper;
    return erf(upper) - erf(lower);
};
const ERF_PRECISE = (args) => {
    const x = numArg(args[0]);
    return isError(x) ? x : erf(x);
};
const ERFC = (args) => {
    const x = numArg(args[0]);
    return isError(x) ? x : erfc(x);
};
// ---------------------------------------------------------------------------
// ベッセル関数
// ---------------------------------------------------------------------------
/** J_n(x) の級数展開 (符号付き)。 */
function besselJSeries(n, x) {
    const half = x / 2;
    const h2 = half * half;
    let term = 1;
    for (let j = 1; j <= n; j++)
        term *= half / j;
    let sum = term;
    for (let k = 1; k < 5000; k++) {
        term *= -h2 / (k * (n + k));
        sum += term;
        if (Math.abs(term) < 1e-18 * Math.abs(sum))
            break;
    }
    return sum;
}
/** I_n(x) の級数展開 (全項正)。 */
function besselISeries(n, x) {
    const half = x / 2;
    const h2 = half * half;
    let term = 1;
    for (let j = 1; j <= n; j++)
        term *= half / j;
    let sum = term;
    for (let k = 1; k < 5000; k++) {
        term *= h2 / (k * (n + k));
        sum += term;
        if (term < 1e-18 * Math.abs(sum))
            break;
    }
    return sum;
}
/** 漸近展開の係数 a_k = Π (4ν² - (2j-1)²) / (8j)。 */
function asymCoeffs(nu, maxK) {
    const mu = 4 * nu * nu;
    const a = [1];
    for (let k = 1; k <= maxK; k++) {
        a.push((a[k - 1] * (mu - (2 * k - 1) * (2 * k - 1))) / (8 * k));
    }
    return a;
}
/** sin/cos 型の漸近展開 (J は imag=false, Y は imag=true)。 */
function besselJYAsym(n, x, isY) {
    const chi = x - (n / 2 + 0.25) * Math.PI;
    const a = asymCoeffs(n, 12);
    let p = 0;
    let q = 0;
    let xp = 1;
    for (let k = 0; k <= 12; k++) {
        const term = a[k] / xp;
        if (k % 2 === 0)
            p += (k % 4 === 0 ? 1 : -1) * term;
        else
            q += ((k - 1) % 4 === 0 ? 1 : -1) * term;
        xp *= x;
    }
    const scale = Math.sqrt(2 / (Math.PI * x));
    const c = Math.cos(chi);
    const s = Math.sin(chi);
    return isY ? scale * (s * p + c * q) : scale * (c * p - s * q);
}
function besselJ(n, x) {
    if (x === 0)
        return n === 0 ? 1 : 0;
    const ax = Math.abs(x);
    const sign = x < 0 && n % 2 === 1 ? -1 : 1;
    const v = ax >= 15 && ax >= n + 1 ? besselJYAsym(n, ax, false) : besselJSeries(n, ax);
    return sign * v;
}
function besselI(n, x) {
    const ax = Math.abs(x);
    const sign = x < 0 && n % 2 === 1 ? -1 : 1;
    if (ax === 0)
        return n === 0 ? 1 : 0;
    if (ax >= 15 && ax >= n + 1) {
        const a = asymCoeffs(n, 12);
        let sum = 0;
        let xp = 1;
        for (let k = 0; k <= 12; k++) {
            sum += (k % 2 === 0 ? 1 : -1) * a[k] / xp;
            xp *= ax;
        }
        return sign * (Math.exp(ax) / Math.sqrt(2 * Math.PI * ax)) * sum;
    }
    return sign * besselISeries(n, ax);
}
/**
 * Y_0, Y_1 の級数展開。
 * Y0 = (2/π)[f J0 + S],  Y1 = -Y0' = (2/π)[f J1 - J0/x - S']
 * f = ln(x/2) + γ, S = Σ_{k≥1} (-1)^{k+1} H_k (x/2)^{2k}/(k!)²
 */
function besselYSeries01(x) {
    const half = x / 2;
    const h2 = half * half;
    const f = Math.log(half) + EULER_GAMMA;
    let j0 = 1;
    let j1 = half;
    let s = 0;
    let ds = 0;
    let hk = 0;
    let term = 1; // h2^k/(k!)²
    for (let k = 1; k < 5000; k++) {
        term *= h2 / (k * k);
        hk += 1 / k;
        const signK = k % 2 === 1 ? 1 : -1; // (-1)^{k+1}
        j0 += -signK * term;
        j1 += -signK * (term * half) / (k + 1);
        s += signK * hk * term;
        ds += (signK * hk * half * term * k) / h2;
        if (term < 1e-18 && k > 4)
            break;
    }
    return [(2 / Math.PI) * (f * j0 + s), (2 / Math.PI) * (f * j1 - j0 / x - ds)];
}
function besselY(n, x) {
    let y0;
    let y1;
    if (x >= 10) {
        y0 = besselJYAsym(0, x, true);
        y1 = besselJYAsym(1, x, true);
    }
    else {
        [y0, y1] = besselYSeries01(x);
    }
    if (n === 0)
        return y0;
    if (n === 1)
        return y1;
    let prev = y0;
    let cur = y1;
    for (let k = 1; k < n; k++) {
        const next = (2 * k * cur) / x - prev;
        prev = cur;
        cur = next;
    }
    return cur;
}
/**
 * K_0, K_1 の級数展開。
 * K0 = -f I0 + T,  K1 = -K0' = I0/x + f I1 - T'
 * T = Σ_{k≥1} H_k (x/2)^{2k}/(k!)²
 */
function besselKSeries01(x) {
    const half = x / 2;
    const h2 = half * half;
    const f = Math.log(half) + EULER_GAMMA;
    let i0 = 1;
    let i1 = half;
    let t = 0;
    let dt = 0;
    let hk = 0;
    let term = 1;
    for (let k = 1; k < 5000; k++) {
        term *= h2 / (k * k);
        hk += 1 / k;
        i0 += term;
        i1 += (term * half) / (k + 1);
        t += hk * term;
        dt += (hk * half * term * k) / h2;
        if (term < 1e-18 && k > 4)
            break;
    }
    return [-f * i0 + t, i0 / x + f * i1 - dt];
}
function besselKAsym(n, x) {
    const a = asymCoeffs(n, 12);
    let sum = 0;
    let xp = 1;
    for (let k = 0; k <= 12; k++) {
        sum += a[k] / xp;
        xp *= x;
    }
    return Math.sqrt(Math.PI / (2 * x)) * Math.exp(-x) * sum;
}
function besselK(n, x) {
    let k0;
    let k1;
    if (x >= 5) {
        k0 = besselKAsym(0, x);
        k1 = besselKAsym(1, x);
    }
    else {
        [k0, k1] = besselKSeries01(x);
    }
    if (n === 0)
        return k0;
    if (n === 1)
        return k1;
    let prev = k0;
    let cur = k1;
    for (let k = 1; k < n; k++) {
        const next = prev + (2 * k * cur) / x;
        prev = cur;
        cur = next;
    }
    return cur;
}
function besselFunction(kind) {
    return (args) => {
        const x = numArg(args[0]);
        if (isError(x))
            return x;
        const nRaw = numArg(args[1]);
        if (isError(nRaw))
            return nRaw;
        const n = Math.trunc(nRaw);
        if (n < 0)
            return ERR.NUM();
        if ((kind === 'Y' || kind === 'K') && x <= 0)
            return ERR.NUM();
        let r;
        switch (kind) {
            case 'I':
                r = besselI(n, x);
                break;
            case 'J':
                r = besselJ(n, x);
                break;
            case 'K':
                r = besselK(n, x);
                break;
            case 'Y':
                r = besselY(n, x);
                break;
        }
        return Number.isFinite(r) ? r : ERR.NUM();
    };
}
const NUMBER_PATTERN = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;
/**
 * 複素数文字列を { re, im } に変換する。
 * 受け付ける形式: "a+bi", "a-bi", "a", "bi", "i", "-i" (虚数単位は i / j)。
 * 不正なら #NUM!。
 */
function parseComplex(value) {
    if (isError(value))
        return value;
    if (value === null)
        return { re: 0, im: 0 };
    if (typeof value === 'number')
        return Number.isFinite(value) ? { re: value, im: 0 } : ERR.NUM();
    if (typeof value === 'boolean')
        return ERR.VALUE();
    const s = value.replace(/\s+/g, '');
    if (s === '')
        return ERR.NUM();
    const last = s.slice(-1).toLowerCase();
    const hasImaginaryUnit = last === 'i' || last === 'j';
    if (!hasImaginaryUnit) {
        if (!NUMBER_PATTERN.test(s))
            return ERR.NUM();
        const re = Number(s);
        return Number.isFinite(re) ? { re, im: 0 } : ERR.NUM();
    }
    const body = s.slice(0, -1);
    if (body === '' || body === '+')
        return { re: 0, im: 1 };
    if (body === '-')
        return { re: 0, im: -1 };
    // 実部と虚部の境界: 指数部 (e/E の直後) ではない最後の符号
    let split = -1;
    for (let i = body.length - 1; i > 0; i--) {
        const ch = body[i];
        if (ch !== '+' && ch !== '-')
            continue;
        const prev = body[i - 1];
        if (prev === 'e' || prev === 'E')
            continue;
        split = i;
        break;
    }
    let reText = '0';
    let imText = body;
    if (split > 0) {
        reText = body.slice(0, split);
        imText = body.slice(split);
    }
    if (imText === '+')
        imText = '+1';
    if (imText === '-')
        imText = '-1';
    if (!NUMBER_PATTERN.test(reText) || !NUMBER_PATTERN.test(imText))
        return ERR.NUM();
    const re = Number(reText);
    const im = Number(imText);
    if (!Number.isFinite(re) || !Number.isFinite(im))
        return ERR.NUM();
    return { re, im };
}
/** 15 桁有効数字に丸め、-0 を 0 にする。 */
function tidy(x) {
    if (!Number.isFinite(x))
        return x;
    const r = Number.parseFloat(x.toPrecision(15));
    return Object.is(r, -0) ? 0 : r;
}
/** 複素数を Excel の表示形式 ("3+4i" など) にする。微小な誤差は 0 に丸める。 */
function formatComplex(c) {
    const scale = Math.max(1, Math.abs(c.re), Math.abs(c.im));
    let re = Math.abs(c.re) < 1e-12 * scale ? 0 : c.re;
    let im = Math.abs(c.im) < 1e-12 * scale ? 0 : c.im;
    re = tidy(re);
    im = tidy(im);
    if (im === 0)
        return numberToText(re);
    const imText = im === 1 ? 'i' : im === -1 ? '-i' : `${numberToText(im)}i`;
    if (re === 0)
        return imText;
    return `${numberToText(re)}${im > 0 ? '+' : ''}${imText}`;
}
function complexResult(c) {
    if (!Number.isFinite(c.re) || !Number.isFinite(c.im))
        return ERR.NUM();
    return formatComplex(c);
}
function complexArg(arg) {
    if (arg === undefined)
        return ERR.VALUE();
    return parseComplex(firstOf(arg));
}
function cMul(a, b) {
    return { re: a.re * b.re - a.im * b.im, im: a.re * b.im + a.im * b.re };
}
function cDiv(a, b) {
    const den = b.re * b.re + b.im * b.im;
    if (den === 0)
        return ERR.NUM();
    return { re: (a.re * b.re + a.im * b.im) / den, im: (a.im * b.re - a.re * b.im) / den };
}
function cSin(z) {
    return { re: Math.sin(z.re) * Math.cosh(z.im), im: Math.cos(z.re) * Math.sinh(z.im) };
}
function cCos(z) {
    return { re: Math.cos(z.re) * Math.cosh(z.im), im: -Math.sin(z.re) * Math.sinh(z.im) };
}
function cSinh(z) {
    return { re: Math.sinh(z.re) * Math.cos(z.im), im: Math.cosh(z.re) * Math.sin(z.im) };
}
function cCosh(z) {
    return { re: Math.cosh(z.re) * Math.cos(z.im), im: Math.sinh(z.re) * Math.sin(z.im) };
}
const ONE = { re: 1, im: 0 };
/** 複素関数を f(z) で定義し、0 除算は #NUM! にする。 */
function complexFunction(f) {
    return (args) => {
        const z = complexArg(args[0]);
        if (isError(z))
            return z;
        const r = f(z);
        return isError(r) ? r : complexResult(r);
    };
}
const IMTAN = complexFunction((z) => cDiv(cSin(z), cCos(z)));
const IMSEC = complexFunction((z) => cDiv(ONE, cCos(z)));
const IMCSC = complexFunction((z) => cDiv(ONE, cSin(z)));
const IMCOT = complexFunction((z) => cDiv(cCos(z), cSin(z)));
const IMSINH = complexFunction((z) => cSinh(z));
const IMCOSH = complexFunction((z) => cCosh(z));
const IMSECH = complexFunction((z) => cDiv(ONE, cCosh(z)));
const IMCSCH = complexFunction((z) => cDiv(ONE, cSinh(z)));
// ---------------------------------------------------------------------------
export const ENG3_FUNCTIONS = {
    ERF,
    'ERF.PRECISE': ERF_PRECISE,
    ERFC,
    'ERFC.PRECISE': ERFC,
    BESSELI: besselFunction('I'),
    BESSELJ: besselFunction('J'),
    BESSELK: besselFunction('K'),
    BESSELY: besselFunction('Y'),
    IMTAN,
    IMSEC,
    IMCSC,
    IMCOT,
    IMSINH,
    IMCOSH,
    IMSECH,
    IMCSCH,
};
