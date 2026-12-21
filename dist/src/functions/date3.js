/**
 * 日付・時刻の追加関数 (date.ts / date2.ts を補完するモジュール)。
 *
 * すべての日付は Excel のシリアル値で入出力する。
 * 1900 年うるう年バグは date.ts の serialToDate に合わせる。
 *
 * 実装:
 *   WORKDAY.INTL, NETWORKDAYS.INTL, ISOWEEKNUM, YEARFRAC, DAYS360,
 *   TIME, HOUR, MINUTE, SECOND, TIMEVALUE
 */
import { flatten, firstOf } from '../evaluator.js';
import { ERR, isError, toNumber, XlError } from '../value.js';
import { serialToDate } from './date.js';
const DAY_SECONDS = 86400;
const DAY_MS = 86400000;
/** スカラー引数を数値化する (範囲は左上、欠落は 0)。 */
function scalar(v) {
    return toNumber(firstOf(v ?? null));
}
/** 省略可能な数値引数。省略・空セルは既定値。 */
function optional(v, fallback) {
    if (v === undefined)
        return fallback;
    const raw = firstOf(v);
    if (raw === null)
        return fallback;
    return toNumber(raw);
}
/** 日付シリアルとして妥当か検査する (整数化、負値は #NUM!)。 */
function validSerial(v) {
    if (isError(v))
        return v;
    const s = Math.trunc(v);
    return s < 0 ? ERR.NUM() : s;
}
/**
 * シリアル値 → 年月日。
 * シリアル 0 は Excel では 1900-01-00 なので、そちらに合わせる。
 */
function partsOf(serial) {
    if (serial === 0)
        return { y: 1900, m: 1, d: 0 };
    return serialToDate(serial);
}
/**
 * 曜日 (日曜=0 … 土曜=6)。
 * date2.ts の weekdayOf と同じく、1900 年 3 月以前はうるう年バグで
 * 実際の曜日とずれる (Excel と同じ)。
 */
function weekdaySun0(serial) {
    return (((Math.trunc(serial) - 1) % 7) + 7) % 7;
}
/**
 * weekend 引数を「週末の曜日集合 (日曜=0 … 土曜=6)」に変換する。
 *  - 数値: 1=土日, 2=日月, …, 7=金土, 11=日のみ, 12=月のみ, …, 17=土のみ
 *  - 文字列: 月曜始まりの 7 桁 ("0000011" = 土日)
 */
function weekendSet(v) {
    const out = new Set();
    if (v === undefined) {
        out.add(0);
        out.add(6);
        return out;
    }
    const raw = firstOf(v);
    if (raw === null) {
        out.add(0);
        out.add(6);
        return out;
    }
    if (isError(raw))
        return raw;
    if (typeof raw === 'string') {
        const s = raw.trim();
        if (!/^[01]{7}$/.test(s))
            return ERR.VALUE();
        // 文字列は月曜始まり: index 0 = 月曜 → 日曜基準では (i + 1) % 7
        for (let i = 0; i < 7; i++) {
            if (s[i] === '1')
                out.add((i + 1) % 7);
        }
        return out;
    }
    const n = toNumber(raw);
    if (isError(n))
        return n;
    const code = Math.trunc(n);
    if (code >= 1 && code <= 7) {
        // 1 → 土日, 2 → 日月, … 7 → 金土
        out.add((code + 5) % 7);
        out.add((code + 6) % 7);
        return out;
    }
    if (code >= 11 && code <= 17) {
        // 11 → 日のみ, 12 → 月のみ, … 17 → 土のみ
        out.add((code - 11) % 7);
        return out;
    }
    return ERR.NUM();
}
/** 祝日引数 (範囲可) をシリアル値の集合にする。 */
function collectHolidays(v) {
    const out = new Set();
    if (v === undefined)
        return out;
    for (const cell of flatten(v)) {
        if (cell === null)
            continue;
        const n = toNumber(cell);
        if (isError(n))
            return n;
        out.add(Math.trunc(n));
    }
    return out;
}
/* ------------------------------------------------------------------ */
/* 稼働日                                                              */
/* ------------------------------------------------------------------ */
export const WORKDAY_INTL = (args) => {
    const start = validSerial(scalar(args[0]));
    if (isError(start))
        return start;
    const days = scalar(args[1]);
    if (isError(days))
        return days;
    const weekend = weekendSet(args[2]);
    if (isError(weekend))
        return weekend;
    const holidays = collectHolidays(args[3]);
    if (isError(holidays))
        return holidays;
    // 全ての曜日が週末では稼働日が存在しない
    if (weekend.size >= 7)
        return ERR.NUM();
    const step = Math.trunc(days);
    const dir = step < 0 ? -1 : 1;
    let cur = start;
    let remaining = Math.abs(step);
    while (remaining > 0) {
        cur += dir;
        if (!weekend.has(weekdaySun0(cur)) && !holidays.has(cur))
            remaining--;
    }
    return cur;
};
export const NETWORKDAYS_INTL = (args) => {
    const a = validSerial(scalar(args[0]));
    if (isError(a))
        return a;
    const b = validSerial(scalar(args[1]));
    if (isError(b))
        return b;
    const weekend = weekendSet(args[2]);
    if (isError(weekend))
        return weekend;
    const holidays = collectHolidays(args[3]);
    if (isError(holidays))
        return holidays;
    const forward = a <= b;
    const s = forward ? a : b;
    const e = forward ? b : a;
    const n = e - s + 1;
    const weeks = Math.floor(n / 7);
    let count = weeks * (7 - weekend.size);
    const rem = n % 7;
    const w0 = weekdaySun0(s);
    for (let i = 0; i < rem; i++) {
        if (!weekend.has((w0 + i) % 7))
            count++;
    }
    // 週末にかかる祝日は二重に引かない
    for (const h of holidays) {
        if (h >= s && h <= e && !weekend.has(weekdaySun0(h)))
            count--;
    }
    return forward ? count : -count;
};
/* ------------------------------------------------------------------ */
/* ISO 週番号                                                          */
/* ------------------------------------------------------------------ */
function isoWeekNumber(y, m, d) {
    const ms = Date.UTC(y, m - 1, d);
    const wd = new Date(ms).getUTCDay() || 7; // 月曜=1 … 日曜=7
    const thursday = ms + (4 - wd) * DAY_MS; // その週の木曜日
    const t = new Date(thursday);
    const yearStart = Date.UTC(t.getUTCFullYear(), 0, 1);
    return Math.floor((thursday - yearStart) / (7 * DAY_MS)) + 1;
}
export const ISOWEEKNUM = (args) => {
    const s = validSerial(scalar(args[0]));
    if (isError(s))
        return s;
    // シリアル 0 = 1900-01-00 は実質 1899-12-31 (日曜) とみなす
    const p = s === 0 ? { y: 1899, m: 12, d: 31 } : serialToDate(s);
    return isoWeekNumber(p.y, p.m, p.d);
};
/* ------------------------------------------------------------------ */
/* 30/360 系                                                           */
/* ------------------------------------------------------------------ */
function isLeapYear(y) {
    return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
}
function daysInMonthOf(y, m) {
    const dt = new Date(0);
    dt.setUTCFullYear(y, m, 0); // 翌月の 0 日 = 当月末日
    return dt.getUTCDate();
}
function isEndOfMonth(d, m, y) {
    return d === daysInMonthOf(y, m);
}
function days360(y1, m1, d1, y2, m2, d2) {
    return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1);
}
/**
 * US (NASD) 30/360。YEARFRAC と DAYS360 で共有する。
 * useEom: 開始日が 2 月末のとき 30 日扱いにするか
 *   (YEARFRAC は true、DAYS360 は false という Excel の差異を再現)
 */
function days360Nasd(start, end, method, useEom) {
    const a = partsOf(start);
    const b = partsOf(end);
    let sd = a.d;
    const sm = a.m;
    const sy = a.y;
    let ed = b.d;
    const em = b.m;
    const ey = b.y;
    if (em === 2 && isEndOfMonth(ed, em, ey) &&
        ((sm === 2 && isEndOfMonth(sd, sm, sy)) || method === 3)) {
        ed = 30;
    }
    if (ed === 31 && (sd >= 30 || method === 3)) {
        ed = 30;
    }
    if (sd === 31)
        sd = 30;
    if (useEom && sm === 2 && isEndOfMonth(sd, sm, sy)) {
        sd = 30;
    }
    return days360(sy, sm, sd, ey, em, ed);
}
/** 欧州 30/360。 */
function days360Euro(start, end) {
    const a = partsOf(start);
    const b = partsOf(end);
    const sd = Math.min(a.d, 30);
    const ed = Math.min(b.d, 30);
    return days360(a.y, a.m, sd, b.y, b.m, ed);
}
/**
 * YEARFRAC basis 1 (実日数/実日数) の分母。
 * Excel の実装 (1 年以内は実年日数、それ以上は対象年の平均) を再現する。
 */
function annualBasisActual(start, end) {
    const a = partsOf(start);
    const b = partsOf(end);
    const sy = a.y, sm = a.m, sd = a.d;
    const ey = b.y, em = b.m, ed = b.d;
    if (sy === ey) {
        return isLeapYear(sy) ? 366 : 365;
    }
    if (ey - 1 === sy && (sm > em || (sm === em && sd >= ed))) {
        // 1 年以内
        if (isLeapYear(sy)) {
            return sm < 2 || (sm === 2 && sd <= 29) ? 366 : 365;
        }
        if (isLeapYear(ey)) {
            return em > 2 || (em === 2 && ed === 29) ? 366 : 365;
        }
        return 365;
    }
    // 複数年: 対象年の平均日数
    let total = 0;
    for (let y = sy; y <= ey; y++)
        total += isLeapYear(y) ? 366 : 365;
    return total / (ey - sy + 1);
}
export const YEARFRAC = (args) => {
    let s = validSerial(scalar(args[0]));
    if (isError(s))
        return s;
    let e = validSerial(scalar(args[1]));
    if (isError(e))
        return e;
    const basisArg = optional(args[2], 0);
    if (isError(basisArg))
        return basisArg;
    const basis = Math.trunc(basisArg);
    // 逆順は入れ替えて符号を反転 (Excel/LibreOffice と同じ)
    const sign = e < s ? -1 : 1;
    if (e < s) {
        const t = s;
        s = e;
        e = t;
    }
    let numerator;
    let denominator;
    switch (basis) {
        case 0:
            numerator = days360Nasd(s, e, 0, true);
            denominator = 360;
            break;
        case 1:
            numerator = e - s;
            denominator = annualBasisActual(s, e);
            break;
        case 2:
            numerator = e - s;
            denominator = 360;
            break;
        case 3:
            numerator = e - s;
            denominator = 365;
            break;
        case 4:
            numerator = days360Euro(s, e);
            denominator = 360;
            break;
        default:
            return ERR.NUM();
    }
    return (sign * numerator) / denominator;
};
export const DAYS360 = (args) => {
    const s = validSerial(scalar(args[0]));
    if (isError(s))
        return s;
    const e = validSerial(scalar(args[1]));
    if (isError(e))
        return e;
    const method = optional(args[2], 0);
    if (isError(method))
        return method;
    return method !== 0 ? days360Euro(s, e) : days360Nasd(s, e, 0, false);
};
/* ------------------------------------------------------------------ */
/* 時刻                                                                */
/* ------------------------------------------------------------------ */
export const TIME = (args) => {
    const h = scalar(args[0]);
    if (isError(h))
        return h;
    const m = scalar(args[1]);
    if (isError(m))
        return m;
    const s = scalar(args[2]);
    if (isError(s))
        return s;
    if (h < 0 || m < 0 || s < 0)
        return ERR.NUM();
    const total = Math.trunc(h) * 3600 + Math.trunc(m) * 60 + Math.trunc(s);
    return (total % DAY_SECONDS) / DAY_SECONDS;
};
/** シリアル値の時刻部分を時分秒に分解する。 */
function timeParts(v) {
    const n = scalar(v);
    if (isError(n))
        return n;
    if (n < 0)
        return ERR.NUM();
    let secs = Math.round((n % 1) * DAY_SECONDS);
    secs = ((secs % DAY_SECONDS) + DAY_SECONDS) % DAY_SECONDS;
    return { h: Math.floor(secs / 3600), m: Math.floor((secs % 3600) / 60), s: secs % 60 };
}
export const HOUR = (args) => {
    const t = timeParts(args[0]);
    return t instanceof XlError ? t : t.h;
};
export const MINUTE = (args) => {
    const t = timeParts(args[0]);
    return t instanceof XlError ? t : t.m;
};
export const SECOND = (args) => {
    const t = timeParts(args[0]);
    return t instanceof XlError ? t : t.s;
};
export const TIMEVALUE = (args) => {
    const v = firstOf(args[0] ?? null);
    if (isError(v))
        return v;
    if (v === null)
        return 0;
    if (typeof v !== 'string')
        return ERR.VALUE();
    // "14:30", "14:30:15", "2:30 PM" など (前に日付が付いていても末尾の時刻を拾う)
    const m = /(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*(AM|PM)?\s*$/i.exec(v.trim());
    if (!m)
        return ERR.VALUE();
    let h = Number(m[1]);
    const min = Number(m[2]);
    const sec = m[3] === undefined ? 0 : Number(m[3]);
    const ampm = m[4]?.toUpperCase();
    if (min >= 60 || sec >= 60)
        return ERR.VALUE();
    if (ampm) {
        if (h < 1 || h > 12)
            return ERR.VALUE();
        h = (h % 12) + (ampm === 'PM' ? 12 : 0);
    }
    else if (h > 23) {
        return ERR.VALUE();
    }
    return (h * 3600 + min * 60 + sec) / DAY_SECONDS;
};
export const DATE3_FUNCTIONS = {
    'WORKDAY.INTL': WORKDAY_INTL,
    'NETWORKDAYS.INTL': NETWORKDAYS_INTL,
    ISOWEEKNUM,
    YEARFRAC,
    DAYS360,
    TIME,
    HOUR,
    MINUTE,
    SECOND,
    TIMEVALUE,
};
