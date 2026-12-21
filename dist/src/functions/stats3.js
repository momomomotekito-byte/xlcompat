/**
 * 統計・集計関数 (第 3 弾)。
 *
 *  - 条件付き最大最小: MAXIFS / MINIFS
 *  - 確率・回帰: PROB / TREND / GROWTH / LINEST / LOGEST
 *  - 検定: F.TEST / T.TEST / CHISQ.TEST
 *  - 歪度: SKEW.P
 *
 * Excel の規則:
 *  - 範囲引数は数値だけを使う (テキスト・論理値・空セルは無視)
 *  - エラー値は伝播する
 *  - 検定の p 値は ../math-special.ts の不完全ベータ・不完全ガンマで計算する
 */
import { firstOf, flatten, isRange } from '../evaluator.js';
import { betaI, gammaQ } from '../math-special.js';
import { ERR, isError, toNumber } from '../value.js';
// ---------------------------------------------------------------------------
// 共通ヘルパ
// ---------------------------------------------------------------------------
function scalarOf(v) {
    return v === undefined ? null : firstOf(v);
}
function numArg(v) {
    return toNumber(scalarOf(v));
}
function boolArg(v, fallback) {
    if (v === undefined)
        return fallback;
    const x = scalarOf(v);
    if (isError(x))
        return x;
    if (typeof x === 'boolean')
        return x;
    const n = toNumber(x);
    if (isError(n))
        return n;
    return n !== 0;
}
/** 範囲を 2 次元行列にする (スカラーは 1x1)。 */
function matrixOf(v) {
    return isRange(v) ? v : [[v]];
}
/** 配列結果を FunctionImpl の戻り値へ。 */
function asValue(m) {
    return m;
}
function sameShape(a, b) {
    if (a.length !== b.length)
        return false;
    for (let i = 0; i < a.length; i++) {
        if ((a[i]?.length ?? 0) !== (b[i]?.length ?? 0))
            return false;
    }
    return true;
}
/**
 * 数値引数を集める。範囲内は number のみ、直接引数は Excel の暗黙変換に従う。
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
/** 標本分散 (n-1)。データ不足は #DIV/0!。 */
function sampleVariance(nums) {
    const n = nums.length;
    if (n < 2)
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
    return ss / (n - 1);
}
function makeCriterion(op, kind) {
    return { op, kind, num: 0, text: '', bool: false, wildcard: false };
}
function parseCriterion(value) {
    if (isError(value))
        return value;
    let op = '=';
    let rest = '';
    if (typeof value === 'string') {
        const m = /^(<=|>=|<>|=|<|>)/.exec(value);
        if (m) {
            op = m[1];
            rest = value.slice(m[1].length);
        }
        else {
            rest = value;
        }
    }
    if (typeof value === 'number') {
        const c = makeCriterion(op, 'number');
        c.num = value;
        return c;
    }
    if (typeof value === 'boolean') {
        const c = makeCriterion(op, 'boolean');
        c.bool = value;
        return c;
    }
    if (value === null)
        return makeCriterion(op, 'blank');
    if (rest === '')
        return makeCriterion(op, 'blank');
    const n = Number(rest);
    if (rest.trim() !== '' && Number.isFinite(n)) {
        const c = makeCriterion(op, 'number');
        c.num = n;
        return c;
    }
    const up = rest.toUpperCase();
    if (up === 'TRUE' || up === 'FALSE') {
        const c = makeCriterion(op, 'boolean');
        c.bool = up === 'TRUE';
        return c;
    }
    const c = makeCriterion(op, 'text');
    c.text = up;
    c.wildcard = /[*?]/.test(rest);
    return c;
}
function escapeRegExp(ch) {
    return ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
function wildcardToRegExp(pattern) {
    let out = '^';
    for (let i = 0; i < pattern.length; i++) {
        const ch = pattern[i];
        if (ch === '~') {
            const next = pattern[i + 1];
            if (next !== undefined) {
                out += escapeRegExp(next);
                i++;
            }
            else {
                out += '~';
            }
        }
        else if (ch === '*') {
            out += '.*';
        }
        else if (ch === '?') {
            out += '.';
        }
        else {
            out += escapeRegExp(ch);
        }
    }
    return new RegExp(out + '$', 'i');
}
function textMatches(text, c) {
    if (!c.wildcard)
        return text.toUpperCase() === c.text;
    return wildcardToRegExp(c.text).test(text);
}
function equalMatch(cell, c) {
    if (c.kind === 'blank')
        return cell === null || cell === '';
    if (c.kind === 'number') {
        if (typeof cell === 'number')
            return cell === c.num;
        if (typeof cell === 'string') {
            const n = Number(cell);
            return cell.trim() !== '' && Number.isFinite(n) && n === c.num;
        }
        return false;
    }
    if (c.kind === 'boolean') {
        if (typeof cell === 'boolean')
            return cell === c.bool;
        if (typeof cell === 'string')
            return cell.toUpperCase() === (c.bool ? 'TRUE' : 'FALSE');
        return false;
    }
    if (cell === null)
        return false;
    if (typeof cell === 'string')
        return textMatches(cell, c);
    if (typeof cell === 'boolean')
        return textMatches(cell ? 'TRUE' : 'FALSE', c);
    return false;
}
function orderedMatch(cell, c) {
    let cmp;
    if (c.kind === 'number') {
        if (typeof cell !== 'number')
            return false;
        cmp = cell === c.num ? 0 : cell < c.num ? -1 : 1;
    }
    else if (c.kind === 'text') {
        if (typeof cell !== 'string')
            return false;
        const a = cell.toUpperCase();
        cmp = a === c.text ? 0 : a < c.text ? -1 : 1;
    }
    else if (c.kind === 'boolean') {
        if (typeof cell !== 'boolean')
            return false;
        cmp = cell === c.bool ? 0 : cell ? 1 : -1;
    }
    else {
        if (cell !== null && cell !== '')
            return false;
        cmp = 0;
    }
    switch (c.op) {
        case '<': return cmp < 0;
        case '>': return cmp > 0;
        case '<=': return cmp <= 0;
        case '>=': return cmp >= 0;
        default: return false;
    }
}
/** 1 セルが criteria に一致するか。エラーセルは一致しない。 */
function matchesCriterion(cell, c) {
    if (isError(cell))
        return false;
    if (c.op === '=')
        return equalMatch(cell, c);
    if (c.op === '<>')
        return !equalMatch(cell, c);
    return orderedMatch(cell, c);
}
// ---------------------------------------------------------------------------
// MAXIFS / MINIFS
// ---------------------------------------------------------------------------
function minmaxIfs(args, wantMax) {
    if (args.length < 3 || (args.length - 1) % 2 !== 0)
        return ERR.VALUE();
    const target = matrixOf(args[0]);
    const targetCells = flatten(target);
    const pairs = [];
    for (let i = 1; i + 1 < args.length; i += 2) {
        const m = matrixOf(args[i]);
        if (!sameShape(target, m))
            return ERR.VALUE();
        const c = parseCriterion(scalarOf(args[i + 1]));
        if (isError(c))
            return c;
        pairs.push({ cells: flatten(m), crit: c });
    }
    let found = false;
    let best = 0;
    for (let idx = 0; idx < targetCells.length; idx++) {
        if (!pairs.every((p) => matchesCriterion(p.cells[idx] ?? null, p.crit)))
            continue;
        const v = targetCells[idx] ?? null;
        if (isError(v))
            return v;
        if (typeof v !== 'number')
            continue;
        if (!found || (wantMax ? v > best : v < best)) {
            best = v;
            found = true;
        }
    }
    return best;
}
export const MAXIFS = (args) => minmaxIfs(args, true);
export const MINIFS = (args) => minmaxIfs(args, false);
// ---------------------------------------------------------------------------
// PROB
// ---------------------------------------------------------------------------
export const PROB = (args) => {
    if (args[0] === undefined || args[1] === undefined)
        return ERR.VALUE();
    const xCells = flatten(args[0]);
    const pCells = flatten(args[1]);
    if (xCells.length !== pCells.length)
        return ERR.NA();
    const xs = [];
    const ps = [];
    for (let i = 0; i < xCells.length; i++) {
        const x = xCells[i];
        const p = pCells[i];
        if (isError(x))
            return x;
        if (isError(p))
            return p;
        // Excel は範囲内の非数値を無視する
        if (typeof x === 'number' && typeof p === 'number') {
            xs.push(x);
            ps.push(p);
        }
    }
    if (xs.length === 0)
        return ERR.NUM();
    let total = 0;
    for (const p of ps) {
        if (!(p > 0 && p <= 1))
            return ERR.NUM();
        total += p;
    }
    if (Math.abs(total - 1) > 1e-7)
        return ERR.NUM();
    let lower = 0;
    if (args[2] !== undefined) {
        lower = numArg(args[2]);
        if (isError(lower))
            return lower;
    }
    let upper = lower;
    if (args[3] !== undefined) {
        upper = numArg(args[3]);
        if (isError(upper))
            return upper;
    }
    let sum = 0;
    for (let i = 0; i < xs.length; i++) {
        const x = xs[i];
        if (x >= lower && x <= upper)
            sum += ps[i];
    }
    return sum;
};
function fitLinear(xs, ys, useConst) {
    const n = xs.length;
    if (n === 0)
        return ERR.VALUE();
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
    let sxxRaw = 0;
    let sxyRaw = 0;
    for (let i = 0; i < n; i++) {
        const dx = xs[i] - mx;
        const dy = ys[i] - my;
        sxx += dx * dx;
        syy += dy * dy;
        sxy += dx * dy;
        sxxRaw += xs[i] * xs[i];
        sxyRaw += xs[i] * ys[i];
    }
    if (sxx === 0 || (!useConst && sxxRaw === 0))
        return ERR.DIV0();
    const slope = useConst ? sxy / sxx : sxyRaw / sxxRaw;
    const intercept = useConst ? my - slope * mx : 0;
    let ssResid = 0;
    for (let i = 0; i < n; i++) {
        const r = ys[i] - (intercept + slope * xs[i]);
        ssResid += r * r;
    }
    // 丸め誤差で負になるのを防ぐ
    if (ssResid < 0)
        ssResid = 0;
    return { n, slope, intercept, meanX: mx, sxx, syy, sxy, ssResid };
}
/**
 * known_y と known_x を位置で対にする。known_x 省略時は 1..n。
 * 両方が数値の位置だけ採用する。
 */
function regressionPairs(yArg, xArg) {
    if (yArg === undefined)
        return ERR.VALUE();
    const yMatrix = matrixOf(yArg);
    const yCells = flatten(yMatrix);
    const xCells = xArg === undefined ? null : flatten(xArg);
    if (xCells !== null && xCells.length !== yCells.length)
        return ERR.REF();
    const xs = [];
    const ys = [];
    for (let i = 0; i < yCells.length; i++) {
        const y = yCells[i];
        const x = xCells === null ? i + 1 : xCells[i];
        if (isError(y))
            return y;
        if (isError(x))
            return x;
        if (typeof y === 'number' && typeof x === 'number') {
            xs.push(x);
            ys.push(y);
        }
    }
    return { xs, ys, yMatrix };
}
/** new_x の各セルを予測値に置き換える (形状を保つ)。 */
function predictMatrix(newX, predict) {
    const out = [];
    for (const row of newX) {
        const r = [];
        for (const cell of row) {
            if (isError(cell))
                return cell;
            const n = toNumber(cell);
            if (isError(n))
                return n;
            r.push(predict(n));
        }
        out.push(r);
    }
    return out;
}
function newXMatrix(args, xArg, yMatrix) {
    if (args[2] !== undefined)
        return matrixOf(args[2]);
    if (xArg !== undefined)
        return matrixOf(xArg);
    // known_x 省略 → 1..n を known_y と同じ形で
    const total = yMatrix.reduce((s, row) => s + row.length, 0);
    const cells = [];
    for (let i = 1; i <= total; i++)
        cells.push(i);
    const out = [];
    let k = 0;
    for (const row of yMatrix) {
        const r = [];
        for (let j = 0; j < row.length; j++)
            r.push(cells[k++] ?? null);
        out.push(r);
    }
    return out;
}
function trendGrowth(args, exponential) {
    const pairs = regressionPairs(args[0], args[1]);
    if (isError(pairs))
        return pairs;
    const { xs, ys, yMatrix } = pairs;
    let fitYs = ys;
    if (exponential) {
        for (const y of ys)
            if (!(y > 0))
                return ERR.NUM();
        fitYs = ys.map((y) => Math.log(y));
    }
    const useConst = boolArg(args[3], true);
    if (isError(useConst))
        return useConst;
    const fit = fitLinear(xs, fitYs, useConst);
    if (isError(fit))
        return fit;
    const newX = newXMatrix(args, args[1], yMatrix);
    const predict = exponential
        ? (x) => Math.exp(fit.intercept + fit.slope * x)
        : (x) => fit.intercept + fit.slope * x;
    const result = predictMatrix(newX, predict);
    return isError(result) ? result : asValue(result);
}
export const TREND = (args) => trendGrowth(args, false);
export const GROWTH = (args) => trendGrowth(args, true);
/** LINEST/LOGEST の stats 出力 (5 行 x 2 列)。 */
function regressionStats(fit, useConst, exponential) {
    const { n, slope, intercept, meanX, sxx, syy, ssResid } = fit;
    const df = n - 2;
    const ssReg = useConst ? Math.max(0, syy - ssResid) : Math.max(0, syy - ssResid);
    const seY = df > 0 ? Math.sqrt(ssResid / df) : 0;
    const seSlope = sxx > 0 ? seY / Math.sqrt(sxx) : ERR.NA();
    const seIntercept = useConst
        ? seY * Math.sqrt(1 / n + (meanX * meanX) / sxx)
        : ERR.NA();
    const r2 = syy > 0 ? 1 - ssResid / syy : 1;
    const fStat = df > 0 && ssResid > 0 ? (ssReg / 1) / (ssResid / df) : ERR.NA();
    const first = (v) => (exponential ? Math.exp(v) : v);
    return [
        [first(slope), first(intercept)],
        [seSlope, seIntercept],
        [r2, seY],
        [fStat, df > 0 ? df : ERR.NA()],
        [ssReg, ssResid],
    ];
}
function linestLogest(args, exponential) {
    const pairs = regressionPairs(args[0], args[1]);
    if (isError(pairs))
        return pairs;
    const { xs, ys } = pairs;
    let fitYs = ys;
    if (exponential) {
        for (const y of ys)
            if (!(y > 0))
                return ERR.NUM();
        fitYs = ys.map((y) => Math.log(y));
    }
    const useConst = boolArg(args[2], true);
    if (isError(useConst))
        return useConst;
    const wantStats = boolArg(args[3], false);
    if (isError(wantStats))
        return wantStats;
    const fit = fitLinear(xs, fitYs, useConst);
    if (isError(fit))
        return fit;
    if (wantStats)
        return asValue(regressionStats(fit, useConst, exponential));
    return asValue([[exponential ? Math.exp(fit.slope) : fit.slope, exponential ? Math.exp(fit.intercept) : fit.intercept]]);
}
export const LINEST = (args) => linestLogest(args, false);
export const LOGEST = (args) => linestLogest(args, true);
// ---------------------------------------------------------------------------
// 特殊関数: 対数ガンマ・不完全ガンマ・不完全ベータ
// ---------------------------------------------------------------------------
// ---------------------------------------------------------------------------
// 検定
// ---------------------------------------------------------------------------
/** F 分布の累積分布関数。 */
function fCdf(x, df1, df2) {
    if (x <= 0)
        return 0;
    return betaI(df1 / 2, df2 / 2, (df1 * x) / (df1 * x + df2));
}
/** t 分布の両側確率 P(|T| > |t|)。 */
function tTwoTail(t, df) {
    return betaI(df / 2, 0.5, df / (df + t * t));
}
/** カイ二乗分布の上側確率 P(X > x)。 */
function chi2Upper(x, df) {
    if (x <= 0)
        return 1;
    return gammaQ(df / 2, x / 2);
}
export const F_TEST = (args) => {
    const a = numericArgs([args[0] ?? null]);
    if (isError(a))
        return a;
    const b = numericArgs([args[1] ?? null]);
    if (isError(b))
        return b;
    const v1 = sampleVariance(a);
    if (isError(v1))
        return v1;
    const v2 = sampleVariance(b);
    if (isError(v2))
        return v2;
    // Excel はどちらかの分散が 0 でも #DIV/0! を返す
    if (v1 === 0 || v2 === 0)
        return ERR.DIV0();
    const f = v1 / v2;
    const cdf = fCdf(f, a.length - 1, b.length - 1);
    return Math.min(1, 2 * Math.min(cdf, 1 - cdf));
};
export const T_TEST = (args) => {
    const a = numericArgs([args[0] ?? null]);
    if (isError(a))
        return a;
    const b = numericArgs([args[1] ?? null]);
    if (isError(b))
        return b;
    const tails = numArg(args[2]);
    if (isError(tails))
        return tails;
    if (tails !== 1 && tails !== 2)
        return ERR.NUM();
    const type = numArg(args[3]);
    if (isError(type))
        return type;
    if (type !== 1 && type !== 2 && type !== 3)
        return ERR.NUM();
    let t;
    let df;
    if (type === 1) {
        const n = Math.min(a.length, b.length);
        if (a.length !== b.length || n < 2)
            return ERR.NA();
        const diffs = [];
        for (let i = 0; i < n; i++)
            diffs.push(a[i] - b[i]);
        let md = 0;
        for (const d of diffs)
            md += d;
        md /= n;
        let ss = 0;
        for (const d of diffs)
            ss += (d - md) * (d - md);
        const sd = Math.sqrt(ss / (n - 1));
        if (sd === 0)
            return ERR.DIV0();
        t = md / (sd / Math.sqrt(n));
        df = n - 1;
    }
    else {
        const n1 = a.length;
        const n2 = b.length;
        if (n1 < 2 || n2 < 2)
            return ERR.DIV0();
        const v1 = sampleVariance(a);
        if (isError(v1))
            return v1;
        const v2 = sampleVariance(b);
        if (isError(v2))
            return v2;
        let m1 = 0;
        for (const x of a)
            m1 += x;
        m1 /= n1;
        let m2 = 0;
        for (const x of b)
            m2 += x;
        m2 /= n2;
        if (type === 2) {
            const sp2 = ((n1 - 1) * v1 + (n2 - 1) * v2) / (n1 + n2 - 2);
            if (sp2 === 0)
                return ERR.DIV0();
            t = (m1 - m2) / Math.sqrt(sp2 * (1 / n1 + 1 / n2));
            df = n1 + n2 - 2;
        }
        else {
            const s1 = v1 / n1;
            const s2 = v2 / n2;
            const denom = s1 + s2;
            if (denom === 0)
                return ERR.DIV0();
            t = (m1 - m2) / Math.sqrt(denom);
            df = ((s1 + s2) * (s1 + s2)) / ((s1 * s1) / (n1 - 1) + (s2 * s2) / (n2 - 1));
        }
    }
    const p = tTwoTail(Math.abs(t), df);
    return tails === 1 ? p / 2 : p;
};
export const CHISQ_TEST = (args) => {
    if (args[0] === undefined || args[1] === undefined)
        return ERR.VALUE();
    const actual = matrixOf(args[0]);
    const expected = matrixOf(args[1]);
    if (!sameShape(actual, expected))
        return ERR.NA();
    let chi2 = 0;
    for (let r = 0; r < actual.length; r++) {
        const aRow = actual[r];
        const eRow = expected[r];
        for (let c = 0; c < aRow.length; c++) {
            const av = aRow[c];
            const ev = eRow[c];
            if (isError(av))
                return av;
            if (isError(ev))
                return ev;
            if (typeof av !== 'number' || typeof ev !== 'number')
                return ERR.VALUE();
            if (ev <= 0)
                return ERR.DIV0();
            const d = av - ev;
            chi2 += (d * d) / ev;
        }
    }
    const rows = actual.length;
    const cols = actual[0]?.length ?? 0;
    const df = rows > 1 && cols > 1 ? (rows - 1) * (cols - 1) : Math.max(1, rows * cols - 1);
    return chi2Upper(chi2, df);
};
// ---------------------------------------------------------------------------
// SKEW.P
// ---------------------------------------------------------------------------
export const SKEW_P = (args) => {
    const nums = numericArgs(args);
    if (isError(nums))
        return nums;
    const n = nums.length;
    if (n < 3)
        return ERR.DIV0();
    let mean = 0;
    for (const x of nums)
        mean += x;
    mean /= n;
    let m2 = 0;
    let m3 = 0;
    for (const x of nums) {
        const d = x - mean;
        m2 += d * d;
        m3 += d * d * d;
    }
    m2 /= n;
    m3 /= n;
    if (m2 === 0)
        return ERR.DIV0();
    return m3 / Math.pow(m2, 1.5);
};
// ---------------------------------------------------------------------------
export const STATS3_FUNCTIONS = {
    MAXIFS,
    MINIFS,
    PROB,
    TREND,
    GROWTH,
    LINEST,
    LOGEST,
    'F.TEST': F_TEST,
    'T.TEST': T_TEST,
    'CHISQ.TEST': CHISQ_TEST,
    'SKEW.P': SKEW_P,
};
