/**
 * 分布・統計補助・新しい動的配列関数。
 *
 *  - 正規分布: NORM.S.DIST / NORM.S.INV / NORM.DIST / NORM.INV
 *  - 指数分布: EXPON.DIST
 *  - ポアソン分布: POISSON.DIST
 *  - 二項分布: BINOM.DIST / BINOM.INV
 *  - その他: FISHER / FISHERINV / GAMMALN / GAMMA
 *  - 365 新関数: TEXTSPLIT / WRAPROWS / WRAPCOLS / EXPAND /
 *    ARRAYTOTEXT / VALUETOTEXT / ISOMITTED
 *
 * 数値は近似でよいが、Excel と同じ定義域チェックと丸めを行う。
 */
import { firstOf, flatten, isRange } from '../evaluator.js';
import { lgamma, normalCdf, normalInv, normalPdf } from '../math-special.js';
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
function asMatrix(v) {
    if (v === undefined)
        return ERR.VALUE();
    if (isRange(v))
        return v;
    return [[v]];
}
/** 二項係数の確率質量 (対数経由でオーバーフローを避ける)。 */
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
/** ポアソン分布の累積分布 (最頻値から両方向に足して安定化)。 */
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
/* ------------------------------------------------------------------ */
/* 正規分布                                                            */
/* ------------------------------------------------------------------ */
export const NORM_S_DIST = (args) => {
    const z = numArg(args[0]);
    if (isError(z))
        return z;
    const cumulative = boolArg(args[1], false);
    if (isError(cumulative))
        return cumulative;
    return cumulative ? normalCdf(z) : normalPdf(z);
};
export const NORM_S_INV = (args) => {
    const p = numArg(args[0]);
    if (isError(p))
        return p;
    if (p <= 0 || p >= 1)
        return ERR.NUM();
    // 近似値に Newton 法を 1 回かけて精度を上げる
    const z0 = normalInv(p);
    const pdf = normalPdf(z0);
    return pdf === 0 ? z0 : z0 - (normalCdf(z0) - p) / pdf;
};
export const NORM_DIST = (args) => {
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
export const NORM_INV = (args) => {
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
    const z0 = normalInv(p);
    const pdf = normalPdf(z0);
    const z = pdf === 0 ? z0 : z0 - (normalCdf(z0) - p) / pdf;
    return mean + sd * z;
};
/* ------------------------------------------------------------------ */
/* 指数分布・ポアソン分布                                              */
/* ------------------------------------------------------------------ */
export const EXPON_DIST = (args) => {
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
export const POISSON_DIST = (args) => {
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
/* ------------------------------------------------------------------ */
/* 二項分布                                                            */
/* ------------------------------------------------------------------ */
export const BINOM_DIST = (args) => {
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
    const mode = Math.floor((n + 1) * p);
    for (let k = 0; k <= x; k++) {
        const t = binomPmf(k, n, p);
        sum += t;
        if (k > mode && t < 1e-18 && sum > 1 - 1e-12)
            break;
    }
    return Math.min(1, sum);
};
export const BINOM_INV = (args) => {
    const nRaw = numArg(args[0]);
    if (isError(nRaw))
        return nRaw;
    const p = numArg(args[1]);
    if (isError(p))
        return p;
    const alpha = numArg(args[2]);
    if (isError(alpha))
        return alpha;
    const n = Math.trunc(nRaw);
    if (!Number.isFinite(n) || n < 0 || p < 0 || p > 1 || alpha < 0 || alpha > 1)
        return ERR.NUM();
    if (alpha === 0 || p === 0)
        return 0;
    if (p === 1)
        return n;
    let sum = 0;
    for (let k = 0; k <= n; k++) {
        sum += binomPmf(k, n, p);
        if (sum >= alpha - 1e-12)
            return k;
    }
    return n;
};
/* ------------------------------------------------------------------ */
/* その他の統計関数                                                    */
/* ------------------------------------------------------------------ */
export const FISHER = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    if (x <= -1 || x >= 1)
        return ERR.NUM();
    return Math.atanh(x);
};
export const FISHERINV = (args) => {
    const y = numArg(args[0]);
    if (isError(y))
        return y;
    return Math.tanh(y);
};
export const GAMMALN = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    if (x <= 0)
        return ERR.NUM();
    return lgamma(x);
};
export const GAMMA = (args) => {
    const x = numArg(args[0]);
    if (isError(x))
        return x;
    // 0 と負の整数は極
    if (x <= 0 && Number.isInteger(x))
        return ERR.NUM();
    const value = x > 0
        ? Math.exp(lgamma(x))
        : Math.PI / (Math.sin(Math.PI * x) * Math.exp(lgamma(1 - x)));
    return Number.isFinite(value) ? value : ERR.NUM();
};
/* ------------------------------------------------------------------ */
/* 動的配列 / 365 新関数                                                */
/* ------------------------------------------------------------------ */
function escapeRegExp(s) {
    return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
/** 区切り文字引数を文字列の配列にする (空文字は無視、エラーは伝播)。 */
function delimiterList(v) {
    if (v === undefined)
        return [];
    const out = [];
    for (const cell of flatten(v)) {
        if (isError(cell))
            return cell;
        const s = toText(cell);
        if (s !== '')
            out.push(s);
    }
    return out;
}
/** 複数の区切り文字のどれでも分割する (長い区切りを優先)。 */
function splitByDelims(text, delims) {
    if (delims.length === 0)
        return [text];
    const pattern = [...delims]
        .sort((a, b) => b.length - a.length)
        .map(escapeRegExp)
        .join('|');
    return text.split(new RegExp(pattern, 'g'));
}
export const TEXTSPLIT = (args) => {
    const text = textArg(args[0]);
    if (isError(text))
        return text;
    const colDelims = delimiterList(args[1]);
    if (isError(colDelims))
        return colDelims;
    const rowDelims = delimiterList(args[2]);
    if (isError(rowDelims))
        return rowDelims;
    const ignoreEmpty = boolArg(args[3], false);
    if (isError(ignoreEmpty))
        return ignoreEmpty;
    const lines = rowDelims.length > 0 ? splitByDelims(text, rowDelims) : [text];
    let rows = lines.map((line) => colDelims.length > 0 ? splitByDelims(line, colDelims) : [line]);
    if (ignoreEmpty) {
        rows = rows
            .map((row) => row.filter((cell) => cell !== ''))
            .filter((row) => row.length > 0);
    }
    if (rows.length === 0)
        return ERR.NA();
    const width = Math.max(...rows.map((r) => r.length));
    const out = rows.map((row) => {
        const cells = row.slice();
        while (cells.length < width)
            cells.push(ERR.NA());
        return cells;
    });
    return out;
};
/** ベクトル引数 (範囲 or スカラー) を 1 次元配列にする。 */
function vectorArg(v) {
    return v === undefined ? [] : flatten(v);
}
export const WRAPROWS = (args) => {
    const vec = vectorArg(args[0]);
    const wrap = intArg(args[1], 1);
    if (isError(wrap))
        return wrap;
    if (!Number.isFinite(wrap) || wrap < 1)
        return ERR.NUM();
    const pad = args[2] === undefined ? ERR.NA() : firstOf(args[2]);
    const out = [];
    for (let i = 0; i < vec.length; i += wrap) {
        const row = vec.slice(i, i + wrap);
        while (row.length < wrap)
            row.push(pad);
        out.push(row);
    }
    return out;
};
export const WRAPCOLS = (args) => {
    const vec = vectorArg(args[0]);
    const wrap = intArg(args[1], 1);
    if (isError(wrap))
        return wrap;
    if (!Number.isFinite(wrap) || wrap < 1)
        return ERR.NUM();
    const pad = args[2] === undefined ? ERR.NA() : firstOf(args[2]);
    if (vec.length === 0)
        return [];
    const height = Math.min(wrap, vec.length);
    const cols = Math.ceil(vec.length / wrap);
    const out = [];
    for (let r = 0; r < height; r++) {
        const row = [];
        for (let c = 0; c < cols; c++) {
            const idx = c * wrap + r;
            row.push(idx < vec.length ? vec[idx] : pad);
        }
        out.push(row);
    }
    return out;
};
export const EXPAND = (args) => {
    const m = asMatrix(args[0]);
    if (isError(m))
        return m;
    const width = Math.max(0, ...m.map((r) => r.length));
    const rows = intArg(args[1], m.length);
    if (isError(rows))
        return rows;
    const cols = intArg(args[2], width);
    if (isError(cols))
        return cols;
    if (!Number.isFinite(rows) || !Number.isFinite(cols))
        return ERR.VALUE();
    if (rows < 1 || cols < 1)
        return ERR.VALUE();
    if (rows < m.length || cols < width)
        return ERR.VALUE();
    const pad = args[3] === undefined ? ERR.NA() : firstOf(args[3]);
    const out = [];
    for (let r = 0; r < rows; r++) {
        const row = [];
        for (let c = 0; c < cols; c++) {
            if (r < m.length && c < width)
                row.push(m[r]?.[c] ?? null);
            else
                row.push(pad);
        }
        out.push(row);
    }
    return out;
};
/** 厳密形式 (format=1) の 1 値表記。 */
function strictText(v) {
    if (v === null)
        return '';
    if (isError(v))
        return v.code;
    if (typeof v === 'boolean')
        return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number')
        return toText(v);
    return `"${v.replace(/"/g, '""')}"`;
}
export const ARRAYTOTEXT = (args) => {
    const raw = args[0];
    if (raw !== undefined && isError(raw))
        return raw;
    const m = asMatrix(raw);
    if (isError(m))
        return m;
    const format = intArg(args[1], 0);
    if (isError(format))
        return format;
    if (format !== 0 && format !== 1)
        return ERR.VALUE();
    if (format === 0)
        return flatten(m).map((v) => toText(v)).join(', ');
    return `{${m.map((row) => row.map(strictText).join(',')).join(';')}}`;
};
export const VALUETOTEXT = (args) => {
    const v = scalar(args[0]);
    const format = intArg(args[1], 0);
    if (isError(format))
        return format;
    if (format !== 0 && format !== 1)
        return ERR.VALUE();
    return format === 0 ? toText(v) : strictText(v);
};
export const ISOMITTED = (args, meta) => {
    const v = args[0];
    if (v === undefined)
        return true;
    // 空引数は missing ノード由来で null になる。セル参照由来の空セルは
    // 「指定された引数」なので FALSE のままにする。
    if (v === null && !meta?.[0]?.fromRef)
        return true;
    return false;
};
export const DIST_FUNCTIONS = {
    'NORM.S.DIST': NORM_S_DIST,
    'NORM.S.INV': NORM_S_INV,
    'NORM.DIST': NORM_DIST,
    'NORM.INV': NORM_INV,
    'EXPON.DIST': EXPON_DIST,
    'POISSON.DIST': POISSON_DIST,
    'BINOM.DIST': BINOM_DIST,
    'BINOM.INV': BINOM_INV,
    FISHER,
    FISHERINV,
    GAMMALN,
    GAMMA,
    TEXTSPLIT,
    WRAPROWS,
    WRAPCOLS,
    EXPAND,
    ARRAYTOTEXT,
    VALUETOTEXT,
    ISOMITTED,
};
