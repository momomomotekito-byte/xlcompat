/**
 * 日付の応用関数 (date.ts を補完するモジュール)。
 *
 * すべての日付は Excel のシリアル値で入出力する。
 * 1900 年うるう年バグは date.ts の dateToSerial / serialToDate に合わせる。
 */
import { flatten, firstOf } from '../evaluator.js';
import { ERR, isError, toNumber, toText } from '../value.js';
import { dateToSerial, serialToDate } from './date.js';
/** スカラー引数を数値化する (範囲は左上、欠落は 0)。 */
function scalar(v) {
    return toNumber(firstOf(v ?? null));
}
/** 省略可能な数値引数。 */
function optional(v, fallback) {
    return v === undefined ? fallback : toNumber(firstOf(v));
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
/** 指定年月の日数。1900 年 2 月はうるう年バグで 29 日。 */
function daysInMonth(y, m) {
    const idx = y * 12 + (m - 1);
    const yy = Math.floor(idx / 12);
    const mm = (((idx % 12) + 12) % 12) + 1;
    if (yy === 1900 && mm === 2)
        return 29;
    const dt = new Date(0);
    dt.setUTCFullYear(yy, mm, 0); // 翌月の 0 日 = 当月末日
    return dt.getUTCDate();
}
/** 月を加算し、日は月末でクランプする。 */
function shiftMonths(serial, months) {
    const { y, m, d } = partsOf(serial);
    const idx = y * 12 + (m - 1) + months;
    const ty = Math.floor(idx / 12);
    const tm = (((idx % 12) + 12) % 12) + 1;
    return dateToSerial(ty, tm, Math.min(d, daysInMonth(ty, tm)));
}
/**
 * 曜日番号。
 * type 1: 日曜=1 … 土曜=7 / type 2: 月曜=1 … 日曜=7 / type 3: 月曜=0 … 日曜=6
 * 1900 年 3 月以前は Excel のうるう年バグにより実際の曜日とずれる (Excel と同じ)。
 */
function weekdayOf(serial, type) {
    const sun1 = ((((Math.trunc(serial) - 1) % 7) + 7) % 7) + 1; // 日曜=1
    switch (type) {
        case 1: return sun1;
        case 2: return ((sun1 + 5) % 7) + 1;
        case 3: return (sun1 + 5) % 7;
        default: return null;
    }
}
/** 土日かどうか。 */
function isWeekend(serial) {
    const sun1 = ((((Math.trunc(serial) - 1) % 7) + 7) % 7) + 1;
    return (sun1 + 5) % 7 >= 5;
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
export const EDATE = (args) => {
    const s = validSerial(scalar(args[0]));
    if (isError(s))
        return s;
    const months = scalar(args[1]);
    if (isError(months))
        return months;
    return shiftMonths(s, Math.trunc(months));
};
export const EOMONTH = (args) => {
    const s = validSerial(scalar(args[0]));
    if (isError(s))
        return s;
    const months = scalar(args[1]);
    if (isError(months))
        return months;
    const { y, m } = partsOf(s);
    const idx = y * 12 + (m - 1) + Math.trunc(months);
    const ty = Math.floor(idx / 12);
    const tm = (((idx % 12) + 12) % 12) + 1;
    return dateToSerial(ty, tm, daysInMonth(ty, tm));
};
export const WEEKDAY = (args) => {
    const s = validSerial(scalar(args[0]));
    if (isError(s))
        return s;
    const type = optional(args[1], 1);
    if (isError(type))
        return type;
    const w = weekdayOf(s, Math.trunc(type));
    return w === null ? ERR.NUM() : w;
};
export const WEEKNUM = (args) => {
    const s = validSerial(scalar(args[0]));
    if (isError(s))
        return s;
    const type = optional(args[1], 1);
    if (isError(type))
        return type;
    const t = Math.trunc(type);
    if (t !== 1 && t !== 2)
        return ERR.NUM();
    const jan1 = dateToSerial(serialToDate(s).y, 1, 1);
    const w = weekdayOf(jan1, t) ?? 1;
    return Math.floor((s - jan1 + w - 1) / 7) + 1;
};
export const DATEDIF = (args) => {
    const s = validSerial(scalar(args[0]));
    if (isError(s))
        return s;
    const e = validSerial(scalar(args[1]));
    if (isError(e))
        return e;
    if (e < s)
        return ERR.NUM();
    const unitArg = args[2] === undefined ? null : firstOf(args[2]);
    if (unitArg === null)
        return ERR.VALUE();
    if (isError(unitArg))
        return unitArg;
    const unit = toText(unitArg).toUpperCase();
    const a = serialToDate(s);
    const b = serialToDate(e);
    const totalMonths = (b.y - a.y) * 12 + (b.m - a.m) - (b.d < a.d ? 1 : 0);
    switch (unit) {
        case 'Y': return Math.floor(totalMonths / 12);
        case 'M': return totalMonths;
        case 'D': return e - s;
        case 'MD': {
            let d = b.d - a.d;
            if (d < 0) {
                // 終了日の前月の日数を借りる (Excel の MD と同じ挙動)
                const idx = b.y * 12 + (b.m - 1) - 1;
                const py = Math.floor(idx / 12);
                const pm = (((idx % 12) + 12) % 12) + 1;
                d += daysInMonth(py, pm);
            }
            return d;
        }
        case 'YM': return ((totalMonths % 12) + 12) % 12;
        case 'YD': {
            let anniv = b.y;
            if (b.m < a.m || (b.m === a.m && b.d < a.d))
                anniv--;
            return e - dateToSerial(anniv, a.m, a.d);
        }
        default: return ERR.NUM();
    }
};
export const DAYS = (args) => {
    const e = scalar(args[0]);
    if (isError(e))
        return e;
    const s = scalar(args[1]);
    if (isError(s))
        return s;
    return Math.trunc(e) - Math.trunc(s);
};
export const NETWORKDAYS = (args) => {
    const x = validSerial(scalar(args[0]));
    if (isError(x))
        return x;
    const y = validSerial(scalar(args[1]));
    if (isError(y))
        return y;
    const holidays = collectHolidays(args[2]);
    if (isError(holidays))
        return holidays;
    const forward = x <= y;
    const s = forward ? x : y;
    const e = forward ? y : x;
    const n = e - s + 1;
    const weeks = Math.floor(n / 7);
    let count = weeks * 5;
    const rem = n % 7;
    const sun1 = ((((s - 1) % 7) + 7) % 7) + 1;
    const mon0 = (sun1 + 5) % 7;
    for (let i = 0; i < rem; i++) {
        if ((mon0 + i) % 7 < 5)
            count++;
    }
    for (const h of holidays) {
        if (h >= s && h <= e && !isWeekend(h))
            count--;
    }
    return forward ? count : -count;
};
export const WORKDAY = (args) => {
    const start = validSerial(scalar(args[0]));
    if (isError(start))
        return start;
    const days = scalar(args[1]);
    if (isError(days))
        return days;
    const holidays = collectHolidays(args[2]);
    if (isError(holidays))
        return holidays;
    const step = Math.trunc(days);
    const dir = step < 0 ? -1 : 1;
    let cur = start;
    let remaining = Math.abs(step);
    while (remaining > 0) {
        cur += dir;
        if (!isWeekend(cur) && !holidays.has(cur))
            remaining--;
    }
    return cur;
};
export const DATE2_FUNCTIONS = {
    EDATE, EOMONTH, WEEKDAY, WEEKNUM, DATEDIF, DAYS, NETWORKDAYS, WORKDAY,
};
