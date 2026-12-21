/**
 * 財務関数 (その 3)。
 *
 * 投資:   MIRR
 * 減価:   SYD, VDB, AMORDEGRC, AMORLINC
 * 証券:   YIELDDISC, YIELDMAT, ACCRINTM
 *
 * 日付は Excel のシリアル値。日数計算の基準 (basis) は
 *   0: US 30/360, 1: actual/actual, 2: actual/360, 3: actual/365, 4: 欧州 30/360
 * をサポートする。
 */
import { flatten, firstOf } from '../evaluator.js';
import { ERR, isError, toNumber, XlError } from '../value.js';
import { dateToSerial, serialToDate } from './date.js';
// ---------------------------------------------------------------------------
// 共通ヘルパー
// ---------------------------------------------------------------------------
/** 引数をスカラーとして取り出す（範囲なら左上）。 */
function scalar(args, i) {
    return firstOf(args[i] ?? null);
}
/** i 番目の引数を数値として取り出す。省略・空セルは def。 */
function numArg(args, i, def = 0) {
    const v = scalar(args, i);
    if (v === null)
        return def;
    return toNumber(v);
}
function isNum(v) {
    return typeof v === 'number';
}
/** 参照・配列から数値セルだけを集める（テキスト・論理値・空セルは無視）。 */
function numbersFrom(arg) {
    const out = [];
    for (const cell of flatten(arg)) {
        if (cell === null)
            continue;
        if (isError(cell))
            return cell;
        if (typeof cell === 'number')
            out.push(cell);
    }
    return out;
}
/** Excel の ROUND (0 桁): 0.5 は 0 から遠い方へ丸める。 */
function xround(x) {
    return Math.sign(x) * Math.round(Math.abs(x));
}
/** 指定年月の日数。1900 年 2 月は Excel のうるう年バグで 29 日。 */
function daysInMonth(y, m) {
    if (y === 1900 && m === 2)
        return 29;
    return new Date(Date.UTC(y, m, 0)).getUTCDate();
}
function isLeapYear(y) {
    if (y === 1900)
        return true; // Excel の 1900 年うるう年バグ
    return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
}
/** [y1, y2) の範囲に含まれるうるう年の数。 */
function leapDays(y1, y2) {
    let n = 0;
    for (let y = y1; y < y2; y++)
        if (isLeapYear(y))
            n++;
    return n;
}
// --- 日付引数 ---------------------------------------------------------------
/** 日付引数（切り捨て、負値は #NUM!）。 */
function dateArg(args, i) {
    const v = numArg(args, i);
    if (!isNum(v))
        return v;
    const t = Math.trunc(v);
    return t < 0 ? ERR.NUM() : t;
}
/** 基準 (basis)。省略時 0、整数化して 0..4 以外は #NUM!。 */
function basisArg(args, i) {
    const v = numArg(args, i, 0);
    if (!isNum(v))
        return v;
    const b = Math.trunc(v);
    return b < 0 || b > 4 ? ERR.NUM() : b;
}
// --- 日数計算 ---------------------------------------------------------------
/** 30/360 日数。basis 4 は欧州方式、それ以外は米国 (NASD) 方式。 */
function days360(serial1, serial2, basis) {
    const p1 = serialToDate(Math.trunc(serial1));
    const p2 = serialToDate(Math.trunc(serial2));
    let d1 = p1.d;
    let d2 = p2.d;
    if (basis === 4) {
        if (d1 === 31)
            d1 = 30;
        if (d2 === 31)
            d2 = 30;
    }
    else {
        if (d1 === 31 || (p1.m === 2 && d1 === daysInMonth(p1.y, 2)))
            d1 = 30;
        if (d2 === 31 && d1 === 30)
            d2 = 30;
    }
    return (p2.y - p1.y) * 360 + (p2.m - p1.m) * 30 + (d2 - d1);
}
/** basis に応じた 2 日付間の日数。 */
function dayCount(serial1, serial2, basis) {
    if (basis === 0 || basis === 4)
        return days360(serial1, serial2, basis);
    return Math.trunc(serial2) - Math.trunc(serial1);
}
/** basis に応じた 1 年の平均日数 (actual/actual はうるう年を按分)。 */
function yearDays(serial1, serial2, basis) {
    switch (basis) {
        case 0:
        case 2:
        case 4:
            return 360;
        case 3:
            return 365;
        default: {
            // basis 1: actual/actual
            const y1 = serialToDate(Math.trunc(serial1)).y;
            const y2 = serialToDate(Math.trunc(serial2)).y;
            if (y2 < y1)
                return 365;
            return 365 + leapDays(y1, y2 + 1) / (y2 - y1 + 1);
        }
    }
}
/** 日付の端数を年単位で表す (日数 / その期間の 1 年)。 */
function yearFrac(serial1, serial2, basis) {
    return dayCount(serial1, serial2, basis) / yearDays(serial1, serial2, basis);
}
/** シリアル値に月を加算する。日は月末でクランプ (月末日は月末を維持)。 */
function addMonths(serial, months) {
    const { y, m, d } = serialToDate(Math.trunc(serial));
    const idx = y * 12 + (m - 1) + months;
    const yy = Math.floor(idx / 12);
    const mm = idx - yy * 12 + 1;
    const dim = daysInMonth(yy, mm);
    const day = d === daysInMonth(y, m) ? dim : Math.min(d, dim);
    return dateToSerial(yy, mm, day);
}
// ---------------------------------------------------------------------------
// 投資
// ---------------------------------------------------------------------------
/**
 * MIRR(values, finance_rate, reinvest_rate)
 * 負のキャッシュフローは finance_rate で現在価値に、正のキャッシュフローは
 * reinvest_rate で期末価値に割り引き、その比から内部収益率を求める。
 */
export const MIRR = (args) => {
    const vals = numbersFrom(args[0] ?? null);
    if (!Array.isArray(vals))
        return vals;
    const finance = numArg(args, 1);
    if (!isNum(finance))
        return finance;
    const reinvest = numArg(args, 2);
    if (!isNum(reinvest))
        return reinvest;
    const n = vals.length;
    if (n < 2)
        return ERR.DIV0();
    if (!vals.some((v) => v > 0) || !vals.some((v) => v < 0))
        return ERR.DIV0();
    if (finance <= -1 || reinvest <= -1)
        return ERR.NUM();
    let posFV = 0;
    let negPV = 0;
    for (let i = 0; i < n; i++) {
        const v = vals[i];
        if (v > 0)
            posFV += v * Math.pow(1 + reinvest, n - 1 - i);
        else if (v < 0)
            negPV += v / Math.pow(1 + finance, i);
    }
    if (negPV === 0)
        return ERR.DIV0();
    const r = Math.pow(-posFV / negPV, 1 / (n - 1)) - 1;
    return Number.isFinite(r) ? r : ERR.NUM();
};
// ---------------------------------------------------------------------------
// 減価償却
// ---------------------------------------------------------------------------
/** SYD(cost, salvage, life, per) — 級数法 (合計桁数法)。 */
export const SYD = (args) => {
    const cost = numArg(args, 0);
    if (!isNum(cost))
        return cost;
    const salvage = numArg(args, 1);
    if (!isNum(salvage))
        return salvage;
    const life = numArg(args, 2);
    if (!isNum(life))
        return life;
    const per = numArg(args, 3);
    if (!isNum(per))
        return per;
    if (life <= 0)
        return ERR.NUM();
    if (per <= 0 || per > life)
        return ERR.NUM();
    return ((cost - salvage) * (life - per + 1) * 2) / (life * (life + 1));
};
/**
 * VDB(cost, salvage, life, start_period, end_period, [factor], [no_switch])
 * 倍率法 (既定 2) の減価償却。no_switch が偽なら定額法の方が大きくなった
 * 時点で定額法へ切り替える。start/end は端数でもよい。
 */
export const VDB = (args) => {
    const cost = numArg(args, 0);
    if (!isNum(cost))
        return cost;
    const salvage = numArg(args, 1);
    if (!isNum(salvage))
        return salvage;
    const life = numArg(args, 2);
    if (!isNum(life))
        return life;
    const start = numArg(args, 3);
    if (!isNum(start))
        return start;
    const end = numArg(args, 4);
    if (!isNum(end))
        return end;
    const factor = numArg(args, 5, 2);
    if (!isNum(factor))
        return factor;
    const noSwitchRaw = numArg(args, 6, 0);
    if (!isNum(noSwitchRaw))
        return noSwitchRaw;
    const noSwitch = noSwitchRaw !== 0;
    if (cost < 0 || salvage < 0)
        return ERR.NUM();
    if (life <= 0 || factor <= 0)
        return ERR.NUM();
    if (start < 0 || start > end || end > life)
        return ERR.NUM();
    let book = cost;
    let switched = false;
    let total = 0;
    const last = Math.ceil(end);
    for (let p = 1; p <= last; p++) {
        const remaining = life - (p - 1);
        const ddb = book * (factor / life);
        const sln = remaining > 0 ? (book - salvage) / remaining : 0;
        if (!noSwitch && sln > ddb)
            switched = true;
        let dep = switched ? sln : ddb;
        dep = Math.min(dep, book - salvage);
        if (dep < 0)
            dep = 0;
        const lo = Math.max(start, p - 1);
        const hi = Math.min(end, p);
        if (hi > lo)
            total += dep * (hi - lo);
        book -= dep;
        if (book <= salvage)
            book = salvage;
    }
    return total;
};
/**
 * AMORLINC(cost, date_purchased, first_period, salvage, period, rate, [basis])
 * フランス式の定額償却。初回は購入日から最初の期末までの按分。
 */
export const AMORLINC = (args) => {
    const cost = numArg(args, 0);
    if (!isNum(cost))
        return cost;
    const purchased = dateArg(args, 1);
    if (!isNum(purchased))
        return purchased;
    const firstPeriod = dateArg(args, 2);
    if (!isNum(firstPeriod))
        return firstPeriod;
    const salvage = numArg(args, 3);
    if (!isNum(salvage))
        return salvage;
    const periodRaw = numArg(args, 4);
    if (!isNum(periodRaw))
        return periodRaw;
    const rate = numArg(args, 5);
    if (!isNum(rate))
        return rate;
    const basis = basisArg(args, 6);
    if (!isNum(basis))
        return basis;
    const period = Math.trunc(periodRaw);
    if (cost <= 0 || purchased > firstPeriod || salvage < 0 || period < 0 || rate <= 0) {
        return ERR.NUM();
    }
    const cr = cost * rate;
    const v0 = yearFrac(purchased, firstPeriod, basis) * cr;
    if (period === 0)
        return v0;
    const v = cost - salvage - v0;
    const n = Math.trunc(v / cr);
    if (period >= 1 && period <= n)
        return cr;
    if (period === n + 1)
        return v - n * cr;
    return 0;
};
/**
 * AMORDEGRC(cost, date_purchased, first_period, salvage, period, rate, [basis])
 * フランス式の逓減償却。償却率に耐用年数に応じた係数を掛ける。
 */
export const AMORDEGRC = (args) => {
    const cost = numArg(args, 0);
    if (!isNum(cost))
        return cost;
    const purchased = dateArg(args, 1);
    if (!isNum(purchased))
        return purchased;
    const firstPeriod = dateArg(args, 2);
    if (!isNum(firstPeriod))
        return firstPeriod;
    const salvage = numArg(args, 3);
    if (!isNum(salvage))
        return salvage;
    const periodRaw = numArg(args, 4);
    if (!isNum(periodRaw))
        return periodRaw;
    const rate = numArg(args, 5);
    if (!isNum(rate))
        return rate;
    const basis = basisArg(args, 6);
    if (!isNum(basis))
        return basis;
    const period = Math.trunc(periodRaw);
    if (!(cost > salvage) || purchased > firstPeriod || salvage < 0 || period < 0 || rate <= 0) {
        return ERR.NUM();
    }
    const t = Math.ceil(1 / rate);
    if (period >= t)
        return 0;
    let f;
    if (t === 3 || t === 4)
        f = 1.5;
    else if (t === 5 || t === 6)
        f = 2;
    else if (t > 6)
        f = 2.5;
    else
        return ERR.NUM();
    const cap = cost - salvage;
    let r = Math.min(yearFrac(purchased, firstPeriod, basis) * f * cost * rate, cap);
    r = xround(r);
    let rSum = 0;
    for (let i = 3; i < period + 3; i++) {
        rSum += r;
        if (rSum > cap)
            return 0;
        if (i < t) {
            r = f * rate * (cost - rSum);
        }
        else if (i === t) {
            r = (cost - rSum) / 2;
        }
    }
    return xround(r);
};
// ---------------------------------------------------------------------------
// 証券
// ---------------------------------------------------------------------------
/** settlement < maturity を検証する。 */
function settlementMaturity(args, basisIndex) {
    const settlement = dateArg(args, 0);
    if (!isNum(settlement))
        return settlement;
    const maturity = dateArg(args, 1);
    if (!isNum(maturity))
        return maturity;
    const basis = basisArg(args, basisIndex);
    if (!isNum(basis))
        return basis;
    if (settlement >= maturity)
        return ERR.NUM();
    return { settlement, maturity, basis };
}
/**
 * YIELDDISC(settlement, maturity, pr, redemption, [basis])
 * 割引証券 (利息なし) の年利回り。
 */
export const YIELDDISC = (args) => {
    const sm = settlementMaturity(args, 4);
    if (sm instanceof XlError)
        return sm;
    const pr = numArg(args, 2);
    if (!isNum(pr))
        return pr;
    const redemption = numArg(args, 3);
    if (!isNum(redemption))
        return redemption;
    if (pr <= 0 || redemption <= 0)
        return ERR.NUM();
    const dsm = dayCount(sm.settlement, sm.maturity, sm.basis);
    if (dsm <= 0)
        return ERR.NUM();
    return ((redemption / pr - 1) * yearDays(sm.settlement, sm.maturity, sm.basis)) / dsm;
};
/**
 * YIELDMAT(settlement, maturity, issue, rate, pr, [basis])
 * 満期に利息を支払う証券の年利回り。
 */
export const YIELDMAT = (args) => {
    const sm = settlementMaturity(args, 5);
    if (sm instanceof XlError)
        return sm;
    const issue = dateArg(args, 2);
    if (!isNum(issue))
        return issue;
    const rate = numArg(args, 3);
    if (!isNum(rate))
        return rate;
    const pr = numArg(args, 4);
    if (!isNum(pr))
        return pr;
    if (rate < 0 || pr <= 0)
        return ERR.NUM();
    const yim = yearFrac(issue, sm.maturity, sm.basis);
    const yis = yearFrac(issue, sm.settlement, sm.basis);
    const ysm = yearFrac(sm.settlement, sm.maturity, sm.basis);
    if (ysm === 0)
        return ERR.NUM();
    const denom = pr / 100 + rate * yis;
    if (denom === 0)
        return ERR.NUM();
    return ((1 + rate * yim) / denom - 1) / ysm;
};
/**
 * ACCRINTM(issue, settlement, rate, par, [basis])
 * 満期に利息を支払う証券の発行日から決済日までの経過利息。
 *
 * 6 引数で呼ばれた場合は (issue, first_interest, settlement, rate, par, [basis])
 * とも解釈する (満期利息付き証券では first_interest は計算に使わない)。
 */
export const ACCRINTM = (args) => {
    const offset = args.length >= 6 ? 1 : 0;
    const issue = dateArg(args, 0);
    if (!isNum(issue))
        return issue;
    const settlement = dateArg(args, 1 + offset);
    if (!isNum(settlement))
        return settlement;
    const rate = numArg(args, 2 + offset);
    if (!isNum(rate))
        return rate;
    const par = numArg(args, 3 + offset);
    if (!isNum(par))
        return par;
    const basis = basisArg(args, 4 + offset);
    if (!isNum(basis))
        return basis;
    if (issue >= settlement)
        return ERR.NUM();
    if (rate <= 0 || par <= 0)
        return ERR.NUM();
    return par * rate * yearFrac(issue, settlement, basis);
};
// ---------------------------------------------------------------------------
// 奇数期間のクーポン (ODDF* / ODDL*)
// ---------------------------------------------------------------------------
/** 頻度。1, 2, 4 以外は #NUM!。 */
function freqArg(args, i) {
    const v = numArg(args, i);
    if (!isNum(v))
        return v;
    const f = Math.trunc(v);
    return f === 1 || f === 2 || f === 4 ? f : ERR.NUM();
}
/** settlement を含むクーポン期間と残回数を求める。 */
function couponInfo(settlement, maturity, freq, basis) {
    if (settlement >= maturity)
        return ERR.NUM();
    const step = 12 / freq;
    let k = 1;
    while (addMonths(maturity, -k * step) > settlement) {
        k++;
        if (k > 100000)
            return ERR.NUM();
    }
    const pcd = addMonths(maturity, -k * step);
    const ncd = addMonths(maturity, -(k - 1) * step);
    let e;
    switch (basis) {
        case 2:
            e = 360 / freq;
            break;
        case 3:
            e = 365 / freq;
            break;
        case 1:
            e = ncd - pcd;
            break;
        default: // 0, 4
            e = 360 / freq;
            break;
    }
    return { pcd, ncd, n: k, e };
}
/** first_coupon 期の開始日と期間日数。 */
function firstCouponPeriod(firstCoupon, freq, basis) {
    const step = 12 / freq;
    const pcd = addMonths(firstCoupon, -step);
    let e;
    switch (basis) {
        case 2:
            e = 360 / freq;
            break;
        case 3:
            e = 365 / freq;
            break;
        case 1:
            e = firstCoupon - pcd;
            break;
        default:
            e = 360 / freq;
            break;
    }
    return { pcd, e };
}
/** 単調な f の根を符号変化の走査 + 二分法で探す。 */
function solveRoot(f, lo, hi) {
    let a = lo;
    let fa = f(a);
    if (Number.isFinite(fa) && Math.abs(fa) < 1e-12)
        return a;
    const steps = 2000;
    for (let i = 1; i <= steps; i++) {
        const b = lo + ((hi - lo) * i) / steps;
        const fb = f(b);
        if (!Number.isFinite(fb)) {
            a = b;
            fa = fb;
            continue;
        }
        if (Number.isFinite(fa) && fa * fb < 0) {
            let x0 = a;
            let x1 = b;
            let f0 = fa;
            for (let j = 0; j < 200; j++) {
                const m = (x0 + x1) / 2;
                const fm = f(m);
                if (f0 * fm <= 0)
                    x1 = m;
                else {
                    x0 = m;
                    f0 = fm;
                }
            }
            return (x0 + x1) / 2;
        }
        if (fb === 0)
            return b;
        a = b;
        fa = fb;
    }
    return null;
}
/** ODDFPRICE の価格式 (yld を変数とする)。 */
function oddfPriceAt(a, yld) {
    const { settlement, maturity, issue, firstCoupon, rate, redemption, freq, basis } = a;
    const ciSm = couponInfo(settlement, maturity, freq, basis);
    if (ciSm instanceof XlError)
        return ciSm;
    const ciSf = couponInfo(settlement, firstCoupon, freq, basis);
    if (ciSf instanceof XlError)
        return ciSf;
    const fc = firstCouponPeriod(firstCoupon, freq, basis);
    const e = fc.e;
    const dfc = dayCount(issue, firstCoupon, basis);
    const x = 1 + yld / freq;
    if (x <= 0)
        return ERR.NUM();
    const cpt = (100 * rate) / freq;
    if (dfc < e) {
        const n = ciSm.n;
        const dsc = dayCount(settlement, firstCoupon, basis);
        const acc = dayCount(issue, settlement, basis);
        const y = dsc / e;
        let res = redemption / Math.pow(x, n - 1 + y) + (cpt * (dfc / e)) / Math.pow(x, y);
        for (let i = 1; i < n; i++)
            res += cpt / Math.pow(x, i + y);
        res -= (acc / e) * cpt;
        return res;
    }
    const step = 12 / freq;
    let k = 1;
    while (addMonths(firstCoupon, -k * step) > issue)
        k++;
    let dcnl = 0;
    let anl = 0;
    for (let j = k; j >= 1; j--) {
        const start = addMonths(firstCoupon, -j * step);
        const end = addMonths(firstCoupon, -(j - 1) * step);
        const index = k - j; // 0 が最も古い期間
        const nl = basis === 1 ? dayCount(start, end, basis) : e;
        if (nl <= 0)
            return ERR.NUM();
        const dci = index === 0 ? Math.max(0, dayCount(issue, end, basis)) : nl;
        const acc = Math.max(0, dayCount(Math.max(issue, start), Math.min(settlement, end), basis));
        dcnl += dci / nl;
        anl += acc / nl;
    }
    let dsc;
    if (basis === 2 || basis === 3) {
        dsc = dayCount(settlement, ciSf.ncd, basis);
    }
    else {
        dsc = e - dayCount(ciSf.pcd, settlement, basis);
    }
    const nq = ciSf.n - 1;
    const n = couponInfo(firstCoupon, maturity, freq, basis);
    if (n instanceof XlError)
        return n;
    const y = dsc / e;
    let res = redemption / Math.pow(x, nq + n.n + y) + (cpt * dcnl) / Math.pow(x, nq + y);
    for (let i = nq + 1; i <= nq + n.n; i++)
        res += cpt / Math.pow(x, i + y);
    res -= anl * cpt;
    return res;
}
function oddFirstArgs(args) {
    const settlement = dateArg(args, 0);
    if (!isNum(settlement))
        return settlement;
    const maturity = dateArg(args, 1);
    if (!isNum(maturity))
        return maturity;
    const issue = dateArg(args, 2);
    if (!isNum(issue))
        return issue;
    const firstCoupon = dateArg(args, 3);
    if (!isNum(firstCoupon))
        return firstCoupon;
    const rate = numArg(args, 4);
    if (!isNum(rate))
        return rate;
    const redemption = numArg(args, 6);
    if (!isNum(redemption))
        return redemption;
    const freq = freqArg(args, 7);
    if (!isNum(freq))
        return freq;
    const basis = basisArg(args, 8);
    if (!isNum(basis))
        return basis;
    if (!(maturity > firstCoupon && firstCoupon > settlement && settlement > issue)) {
        return ERR.NUM();
    }
    if (rate < 0 || redemption <= 0)
        return ERR.NUM();
    return { settlement, maturity, issue, firstCoupon, rate, redemption, freq, basis };
}
/** ODDFPRICE(settlement, maturity, issue, first_coupon, rate, yld, redemption, frequency, [basis]) */
export const ODDFPRICE = (args) => {
    const a = oddFirstArgs(args);
    if (a instanceof XlError)
        return a;
    const yld = numArg(args, 5);
    if (!isNum(yld))
        return yld;
    if (yld <= 0)
        return ERR.NUM();
    return oddfPriceAt(a, yld);
};
/** ODDFYIELD(settlement, maturity, issue, first_coupon, rate, pr, redemption, frequency, [basis]) */
export const ODDFYIELD = (args) => {
    const a = oddFirstArgs(args);
    if (a instanceof XlError)
        return a;
    const pr = numArg(args, 5);
    if (!isNum(pr))
        return pr;
    if (pr <= 0)
        return ERR.NUM();
    const f = (yld) => {
        const p = oddfPriceAt(a, yld);
        return typeof p === 'number' ? p - pr : Number.NaN;
    };
    const r = solveRoot(f, -a.freq * 0.999, 100);
    return r === null ? ERR.NUM() : r;
};
function oddLastArgs(args) {
    const settlement = dateArg(args, 0);
    if (!isNum(settlement))
        return settlement;
    const maturity = dateArg(args, 1);
    if (!isNum(maturity))
        return maturity;
    const lastInterest = dateArg(args, 2);
    if (!isNum(lastInterest))
        return lastInterest;
    const rate = numArg(args, 3);
    if (!isNum(rate))
        return rate;
    const redemption = numArg(args, 5);
    if (!isNum(redemption))
        return redemption;
    const freq = freqArg(args, 6);
    if (!isNum(freq))
        return freq;
    const basis = basisArg(args, 7);
    if (!isNum(basis))
        return basis;
    if (settlement >= maturity)
        return ERR.NUM();
    if (lastInterest >= settlement)
        return ERR.NUM();
    if (rate < 0 || redemption <= 0)
        return ERR.NUM();
    return { settlement, maturity, lastInterest, rate, redemption, freq, basis };
}
/** ODDLPRICE(settlement, maturity, last_interest, rate, yld, redemption, frequency, [basis]) */
export const ODDLPRICE = (args) => {
    const a = oddLastArgs(args);
    if (a instanceof XlError)
        return a;
    const yld = numArg(args, 4);
    if (!isNum(yld))
        return yld;
    if (yld <= 0)
        return ERR.NUM();
    const dci = yearFrac(a.lastInterest, a.maturity, a.basis);
    const dsci = yearFrac(a.settlement, a.maturity, a.basis);
    const ai = yearFrac(a.lastInterest, a.settlement, a.basis);
    return (a.redemption + 100 * dci * a.rate) / (dsci * yld + 1) - 100 * ai * a.rate;
};
/** ODDLYIELD(settlement, maturity, last_interest, rate, pr, redemption, frequency, [basis]) */
export const ODDLYIELD = (args) => {
    const a = oddLastArgs(args);
    if (a instanceof XlError)
        return a;
    const pr = numArg(args, 4);
    if (!isNum(pr))
        return pr;
    if (pr <= 0)
        return ERR.NUM();
    const dci = yearFrac(a.lastInterest, a.maturity, a.basis);
    const dsci = yearFrac(a.settlement, a.maturity, a.basis);
    const ai = yearFrac(a.lastInterest, a.settlement, a.basis);
    if (dsci === 0)
        return ERR.NUM();
    return ((a.redemption + 100 * dci * a.rate) / (pr + 100 * ai * a.rate) - 1) / dsci;
};
// ---------------------------------------------------------------------------
// 関数表
// ---------------------------------------------------------------------------
export const FINANCIAL3_FUNCTIONS = {
    MIRR,
    SYD,
    VDB,
    AMORDEGRC,
    AMORLINC,
    YIELDDISC,
    YIELDMAT,
    ACCRINTM,
    ODDFPRICE,
    ODDFYIELD,
    ODDLPRICE,
    ODDLYIELD,
};
