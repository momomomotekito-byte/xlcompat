/**
 * 日付・参照の追加関数 (date.ts / date2.ts / date3.ts を補完するモジュール)。
 *
 * 実装:
 *   DATEVALUE, NOW, TODAY, OFFSET
 *
 * - 日付は Excel のシリアル値で入出力する (1900 年うるう年バグは date.ts に合わせる)。
 * - OFFSET は「値ベースの近似」。このエンジンの FunctionImpl には元のシート座標が
 *   渡ってこないため、reference の左上を基準に相対移動し、reference の範囲を
 *   はみ出す場合は #REF! を返す。
 * - INDIRECT / FORMULATEXT / GETPIVOTDATA は参照コンテキスト (元の式やシート座標)
 *   が必要なため実装しない。
 */
import { firstOf, isRange } from '../evaluator.js';
import { ERR, isError, toNumber } from '../value.js';
import { dateToSerial } from './date.js';
const DAY_SECONDS = 86400;
const MONTH_NAMES = new Map([
    ['JAN', 1], ['JANUARY', 1],
    ['FEB', 2], ['FEBRUARY', 2],
    ['MAR', 3], ['MARCH', 3],
    ['APR', 4], ['APRIL', 4],
    ['MAY', 5],
    ['JUN', 6], ['JUNE', 6],
    ['JUL', 7], ['JULY', 7],
    ['AUG', 8], ['AUGUST', 8],
    ['SEP', 9], ['SEPT', 9], ['SEPTEMBER', 9],
    ['OCT', 10], ['OCTOBER', 10],
    ['NOV', 11], ['NOVEMBER', 11],
    ['DEC', 12], ['DECEMBER', 12],
]);
/** スカラー引数を数値化する (範囲は左上、欠落は 0)。 */
function scalar(v) {
    return toNumber(firstOf(v ?? null));
}
/** 省略可能な数値引数。省略・空セルは既定値。 */
function optionalNumber(v, fallback) {
    if (v === undefined)
        return fallback;
    const raw = firstOf(v);
    if (raw === null)
        return fallback;
    return toNumber(raw);
}
/* ------------------------------------------------------------------ */
/* DATEVALUE                                                           */
/* ------------------------------------------------------------------ */
/** 対象年月の日数 (Excel は 1900 年 2 月を 29 日と信じている)。 */
function daysInMonth(y, m) {
    if (m === 2) {
        if (y === 1900)
            return 29; // うるう年バグ
        return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0 ? 29 : 28;
    }
    const table = [31, 0, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    return table[m - 1] ?? 0;
}
/** Excel の 2 桁年の扱い: 0-29 は 2000 年代、30-99 は 1900 年代。 */
function normalizeYear(y) {
    if (y >= 100)
        return y;
    return y < 30 ? 2000 + y : 1900 + y;
}
function monthFromName(name) {
    return MONTH_NAMES.get(name.trim().toUpperCase()) ?? 0;
}
/** 時刻 (h:m:s AM/PM) → 1 日の割合。不正なら #VALUE!。 */
function timeFraction(h, mi, s, ampm) {
    if (mi >= 60 || s >= 60)
        return ERR.VALUE();
    let hour = h;
    if (ampm) {
        if (hour < 1 || hour > 12)
            return ERR.VALUE();
        hour = (hour % 12) + (ampm === 'PM' ? 12 : 0);
    }
    else if (hour > 23) {
        return ERR.VALUE();
    }
    return (hour * 3600 + mi * 60 + s) / DAY_SECONDS;
}
/**
 * 日付文字列をシリアル値にする。
 * 対応形式: "2024-01-15", "2024/1/15", "1/15/2024", "15/1/2024",
 *           "15-Jan-2024", "Jan 15, 2024", "15 Jan 2024" (+ 任意の時刻)。
 */
function parseDateText(input) {
    let s = input.trim();
    if (s === '')
        return ERR.VALUE();
    // 末尾の時刻を分離 (例: "2024-01-15 12:30", "1/15/2024 2:30 PM")
    let frac = 0;
    const tm = /(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*(AM|PM)?$/i.exec(s);
    if (tm) {
        const tf = timeFraction(Number(tm[1]), Number(tm[2]), tm[3] === undefined ? 0 : Number(tm[3]), tm[4]?.toUpperCase());
        if (isError(tf))
            return tf;
        frac = tf;
        s = s.slice(0, tm.index).trim().replace(/[,\s]+$/, '');
    }
    if (s === '')
        return ERR.VALUE();
    let y;
    let m;
    let d;
    // "15-Jan-2024" / "15 Jan 2024"
    const dmyName = /^(\d{1,2})[-\s/]([A-Za-z]+)[-\s/,]*(\d{2,4})$/.exec(s);
    // "Jan 15, 2024" / "January 15 2024"
    const mdyName = /^([A-Za-z]+)[-\s/]+(\d{1,2}),?[-\s/]+(\d{2,4})$/.exec(s);
    if (dmyName) {
        d = Number(dmyName[1]);
        m = monthFromName(dmyName[2]);
        y = Number(dmyName[3]);
        if (m === 0)
            return ERR.VALUE();
    }
    else if (mdyName) {
        m = monthFromName(mdyName[1]);
        d = Number(mdyName[2]);
        y = Number(mdyName[3]);
        if (m === 0)
            return ERR.VALUE();
    }
    else {
        const parts = s.split(/[-\/.\s]+/).filter((p) => p !== '');
        if (parts.length !== 3)
            return ERR.VALUE();
        const nums = parts.map(Number);
        if (nums.some((n) => !Number.isFinite(n)))
            return ERR.VALUE();
        const a = nums[0];
        const b = nums[1];
        const c = nums[2];
        if (parts[0].length === 4) {
            // Y-M-D 形式
            y = a;
            m = b;
            d = c;
        }
        else if (parts[2].length === 4 || parts[2].length === 2) {
            y = c;
            // 既定は M/D/Y (US)。1 つ目が 12 を超えるなら D/M/Y とみなす。
            if (a > 12 && b <= 12) {
                d = a;
                m = b;
            }
            else {
                m = a;
                d = b;
            }
        }
        else {
            return ERR.VALUE();
        }
    }
    y = normalizeYear(y);
    if (!Number.isInteger(m) || m < 1 || m > 12)
        return ERR.VALUE();
    if (!Number.isInteger(d) || d < 1 || d > daysInMonth(y, m))
        return ERR.VALUE();
    if (y < 1900 || y > 9999)
        return ERR.VALUE();
    return dateToSerial(y, m, d) + frac;
}
export const DATEVALUE = (args) => {
    const v = firstOf(args[0] ?? null);
    if (isError(v))
        return v;
    if (typeof v !== 'string')
        return ERR.VALUE();
    return parseDateText(v);
};
/* ------------------------------------------------------------------ */
/* NOW / TODAY                                                         */
/* ------------------------------------------------------------------ */
/** epoch ミリ秒 → Excel シリアル値 (ローカル時刻、時刻部分込み)。 */
function serialFromEpochMs(ms) {
    const dt = new Date(ms);
    const day = dateToSerial(dt.getFullYear(), dt.getMonth() + 1, dt.getDate());
    const secs = dt.getHours() * 3600 + dt.getMinutes() * 60 + dt.getSeconds() + dt.getMilliseconds() / 1000;
    return day + secs / DAY_SECONDS;
}
export const NOW = () => serialFromEpochMs(Date.now());
export const TODAY = () => Math.floor(serialFromEpochMs(Date.now()));
/* ------------------------------------------------------------------ */
/* OFFSET (値ベースの近似)                                               */
/* ------------------------------------------------------------------ */
export const OFFSET = (args) => {
    const refArg = args[0];
    if (refArg === undefined)
        return ERR.VALUE();
    // 参照先が単一のエラー値ならそのエラーを伝播する
    if (!isRange(refArg) && isError(refArg))
        return refArg;
    const matrix = isRange(refArg) ? refArg : [[refArg]];
    const nRows = matrix.length;
    const nCols = Math.max(0, ...matrix.map((r) => r.length));
    const rows = scalar(args[1]);
    if (isError(rows))
        return rows;
    const cols = scalar(args[2]);
    if (isError(cols))
        return cols;
    const heightArg = optionalNumber(args[3], nRows);
    if (isError(heightArg))
        return heightArg;
    const widthArg = optionalNumber(args[4], nCols);
    if (isError(widthArg))
        return widthArg;
    const r0 = Math.trunc(rows);
    const c0 = Math.trunc(cols);
    const height = Math.trunc(heightArg);
    const width = Math.trunc(widthArg);
    // 元のシート座標が無いため、reference の外側は参照できない
    if (height <= 0 || width <= 0)
        return ERR.REF();
    if (r0 < 0 || c0 < 0 || r0 + height > nRows || c0 + width > nCols)
        return ERR.REF();
    const out = [];
    for (let r = 0; r < height; r++) {
        const src = matrix[r0 + r];
        const row = [];
        for (let c = 0; c < width; c++)
            row.push(src[c0 + c] ?? null);
        out.push(row);
    }
    return out;
};
export const DATE4_FUNCTIONS = {
    DATEVALUE,
    NOW,
    TODAY,
    OFFSET,
};
