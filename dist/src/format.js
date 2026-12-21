/**
 * 数値書式エンジン（Excel 互換の表示文字列生成）。
 *
 *   formatValue(value, formatCode) -> string
 *
 * 対応範囲:
 *  - 数値プレースホルダ 0 # ? / 小数点 / 桁区切り / 末尾カンマのスケーリング
 *  - パーセント % / 指数 (0.00E+00) / 分数 (# ?/?)
 *  - 正;負;ゼロ;テキスト の最大 4 セクション
 *  - リテラル ("$")、\ エスケープ、_ (幅スペース)、* (詰め文字は幅不明のため無視)
 *  - [Red] などの色・[>=100] などの条件は無視（ベストエフォート）
 *  - 日付/時刻 (yyyy yy m mm mmm mmmm d dd ddd dddd h hh m mm s ss AM/PM A/P)
 *  - テキスト書式 @
 *  - General
 *
 * 日付変換は既存の src/functions/date.ts の serialToDate を利用する。
 */
import { XlError, numberToText } from './value.js';
import { serialToDate } from './functions/date.js';
// ---------------------------------------------------------------------------
// 共通ユーティリティ
// ---------------------------------------------------------------------------
const MON_ABBR = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MON_FULL = [
    'January', 'February', 'March', 'April', 'May', 'June',
    'July', 'August', 'September', 'October', 'November', 'December',
];
const DAY_ABBR = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const DAY_FULL = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
function pad2(n) {
    return n < 10 ? `0${n}` : String(n);
}
function pad4(n) {
    return String(n).padStart(4, '0');
}
function gcd(a, b) {
    let x = Math.abs(a);
    let y = Math.abs(b);
    while (y) {
        const t = x % y;
        x = y;
        y = t;
    }
    return x || 1;
}
/** 一般書式（General）。 */
function general(v) {
    if (v === null)
        return '';
    if (v instanceof XlError)
        return v.code;
    if (typeof v === 'boolean')
        return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number')
        return numberToText(v);
    return v;
}
/** 書式コードをセクションに分割する（引用符・エスケープ内の ; は無視）。 */
function splitSections(code) {
    const out = [];
    let cur = '';
    let i = 0;
    while (i < code.length) {
        const c = code[i];
        if (c === '"') {
            cur += c;
            i++;
            while (i < code.length) {
                cur += code[i];
                if (code[i] === '"') {
                    i++;
                    break;
                }
                i++;
            }
            continue;
        }
        if (c === '\\' || c === '_' || c === '*') {
            cur += c;
            if (i + 1 < code.length)
                cur += code[i + 1];
            i += 2;
            continue;
        }
        if (c === ';') {
            out.push(cur);
            cur = '';
            i++;
            continue;
        }
        cur += c;
        i++;
    }
    out.push(cur);
    return out;
}
/** 引用符・エスケープ・ブラケットを除いた「素の」書式文字列。 */
function stripLiterals(section) {
    let out = '';
    let i = 0;
    while (i < section.length) {
        const c = section[i];
        if (c === '"') {
            i++;
            while (i < section.length && section[i] !== '"')
                i++;
            i++;
            continue;
        }
        if (c === '\\' || c === '_' || c === '*') {
            i += 2;
            continue;
        }
        if (c === '[') {
            while (i < section.length && section[i] !== ']')
                i++;
            i++;
            continue;
        }
        out += c;
        i++;
    }
    return out;
}
/** 日付/時刻書式かどうか。 */
function isDateFormat(section) {
    const s = stripLiterals(section);
    if (/AM\/PM|A\/P/i.test(s))
        return true;
    return /[ymdhs]/i.test(s);
}
/** 引用符・エスケープ外に @ があるか。 */
function hasAt(section) {
    let i = 0;
    while (i < section.length) {
        const c = section[i];
        if (c === '"') {
            i++;
            while (i < section.length && section[i] !== '"')
                i++;
            i++;
            continue;
        }
        if (c === '\\' || c === '_' || c === '*') {
            i += 2;
            continue;
        }
        if (c === '@')
            return true;
        i++;
    }
    return false;
}
// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------
export function formatValue(value, formatCode) {
    if (formatCode === '' || /^\s*general\s*$/i.test(formatCode))
        return general(value);
    const sections = splitSections(formatCode);
    if (value instanceof XlError)
        return value.code;
    if (value === null)
        return '';
    if (typeof value === 'string')
        return formatTextValue(value, sections);
    if (typeof value === 'boolean')
        return formatTextValue(value ? 'TRUE' : 'FALSE', sections);
    return formatNumberValue(value, sections);
}
// ---------------------------------------------------------------------------
// テキスト
// ---------------------------------------------------------------------------
function formatTextValue(text, sections) {
    let section = null;
    if (sections.length >= 4)
        section = sections[3];
    else if (sections.length === 1)
        section = sections[0];
    if (section === null || !hasAt(section))
        return text;
    return renderTextSection(section, text);
}
function renderTextSection(section, text) {
    let out = '';
    let i = 0;
    while (i < section.length) {
        const c = section[i];
        if (c === '"') {
            i++;
            while (i < section.length && section[i] !== '"') {
                out += section[i];
                i++;
            }
            i++;
            continue;
        }
        if (c === '\\') {
            if (i + 1 < section.length)
                out += section[i + 1];
            i += 2;
            continue;
        }
        if (c === '_') {
            out += ' ';
            i += 2;
            continue;
        }
        if (c === '*') {
            // 幅が不明なため詰め文字は無視する
            i += 2;
            continue;
        }
        if (c === '[') {
            while (i < section.length && section[i] !== ']')
                i++;
            i++;
            continue;
        }
        if (c === '@') {
            out += text;
            i++;
            continue;
        }
        out += c;
        i++;
    }
    return out;
}
// ---------------------------------------------------------------------------
// 数値セクションの選択
// ---------------------------------------------------------------------------
function formatNumberValue(value, sections) {
    const n = sections.length;
    let section;
    let v = value;
    if (n === 1) {
        section = sections[0];
    }
    else if (n === 2) {
        if (value < 0) {
            section = sections[1];
            v = -value;
        }
        else {
            section = sections[0];
        }
    }
    else if (value > 0) {
        section = sections[0];
    }
    else if (value < 0) {
        section = sections[1];
        v = -value;
    }
    else {
        section = sections[2];
    }
    section = section ?? '';
    if (section === '')
        return '';
    if (/^\s*general\s*$/i.test(section))
        return numberToText(v);
    if (isDateFormat(section))
        return formatDate(v, section);
    return formatNumber(v, section);
}
function tokenizeNumber(section) {
    const out = [];
    let i = 0;
    const n = section.length;
    while (i < n) {
        const c = section[i];
        if (c === '"') {
            i++;
            let text = '';
            while (i < n && section[i] !== '"') {
                text += section[i];
                i++;
            }
            i++;
            out.push({ k: 'lit', text });
            continue;
        }
        if (c === '\\') {
            if (i + 1 < n)
                out.push({ k: 'lit', text: section[i + 1] });
            i += 2;
            continue;
        }
        if (c === '_') {
            i += 2;
            out.push({ k: 'space' });
            continue;
        }
        if (c === '*') {
            const ch = i + 1 < n ? section[i + 1] : '';
            i += 2;
            out.push({ k: 'fill', ch });
            continue;
        }
        if (c === '[') {
            while (i < n && section[i] !== ']')
                i++;
            i++;
            continue;
        }
        if (c === '0' || c === '#' || c === '?') {
            out.push({ k: 'digit', ch: c });
            i++;
            continue;
        }
        if (c === '.') {
            out.push({ k: 'dot' });
            i++;
            continue;
        }
        if (c === ',') {
            out.push({ k: 'comma' });
            i++;
            continue;
        }
        if (c === '%') {
            out.push({ k: 'pct' });
            i++;
            continue;
        }
        if (c === '/') {
            out.push({ k: 'slash' });
            i++;
            continue;
        }
        if (c === '@') {
            out.push({ k: 'at' });
            i++;
            continue;
        }
        if (c === '+' || c === '-') {
            out.push({ k: 'sign', ch: c });
            i++;
            continue;
        }
        if (c === 'E' || c === 'e') {
            let j = i + 1;
            if (j < n && (section[j] === '+' || section[j] === '-'))
                j++;
            if (j < n && (section[j] === '0' || section[j] === '#' || section[j] === '?')) {
                out.push({ k: 'exp' });
                i++;
                continue;
            }
        }
        out.push({ k: 'lit', text: c });
        i++;
    }
    return out;
}
function renderTokens(tokens, numberText) {
    let out = '';
    for (const t of tokens) {
        switch (t.k) {
            case 'lit':
                out += t.text;
                break;
            case 'space':
                out += ' ';
                break;
            case 'fill':
                // 幅不明のため詰め文字は無視
                break;
            case 'pct':
                out += '%';
                break;
            case 'at':
                out += numberText ?? '';
                break;
            case 'sign':
                out += t.ch;
                break;
            case 'digit':
                out += t.ch;
                break;
            case 'dot':
                out += '.';
                break;
            case 'comma':
                out += ',';
                break;
            case 'exp':
                out += 'E';
                break;
            case 'slash':
                out += '/';
                break;
        }
    }
    return out;
}
// ---------------------------------------------------------------------------
// 数値のフォーマット
// ---------------------------------------------------------------------------
function groupDigits(s) {
    const m = /^(\s*)(\d+)$/.exec(s);
    if (!m)
        return s;
    return m[1] + m[2].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}
/** 0/#/? プレースホルダに従って固定小数点数を整形する。 */
function formatFixed(value, intPh, decPh, grouping) {
    const decCount = decPh.length;
    const factor = Math.pow(10, decCount);
    // 浮動小数の誤差を吸収しつつ四捨五入（Excel は 0.5 を切り上げ）
    const scaled = Math.round((value + Number.EPSILON) * factor);
    const intPart = Math.floor(scaled / factor);
    const fracPart = scaled - intPart * factor;
    let intStr = String(intPart);
    const minInt = intPh.filter((c) => c === '0').length;
    while (intStr.length < minInt)
        intStr = `0${intStr}`;
    const qInt = intPh.filter((c) => c === '?').length;
    if (qInt > 0 && intStr.length < intPh.length) {
        intStr = ' '.repeat(intPh.length - intStr.length) + intStr;
    }
    if (intPart === 0 && intPh.length > 0 && intPh.every((c) => c === '#'))
        intStr = '';
    if (grouping)
        intStr = groupDigits(intStr);
    if (decCount === 0)
        return intStr;
    const chars = String(fracPart).padStart(decCount, '0').split('');
    for (let i = decCount - 1; i >= 0; i--) {
        if (chars[i] !== '0')
            break;
        const ph = decPh[i];
        if (ph === '#')
            chars[i] = '';
        else if (ph === '?')
            chars[i] = ' ';
        else
            break;
    }
    return `${intStr}.${chars.join('')}`;
}
function bestFraction(x, maxDen) {
    let bn = 0;
    let bd = 1;
    let be = Infinity;
    for (let d = 1; d <= maxDen; d++) {
        const n = Math.round(x * d);
        const e = Math.abs(x - n / d);
        if (e < be - 1e-12) {
            be = e;
            bn = n;
            bd = d;
        }
        if (e < 1e-12)
            break;
    }
    return { n: bn, d: bd };
}
function formatFraction(val, region, slashIdx, prefix, suffix) {
    let numStart = slashIdx;
    while (numStart - 1 >= 0 && region[numStart - 1].k === 'digit')
        numStart--;
    const numPh = [];
    for (let i = numStart; i < slashIdx; i++) {
        const t = region[i];
        if (t.k === 'digit')
            numPh.push(t.ch);
    }
    let denEnd = slashIdx;
    while (denEnd + 1 < region.length && region[denEnd + 1].k === 'digit')
        denEnd++;
    const denPh = [];
    for (let i = slashIdx + 1; i <= denEnd; i++) {
        const t = region[i];
        if (t.k === 'digit')
            denPh.push(t.ch);
    }
    const wholePh = [];
    for (let i = 0; i < numStart; i++) {
        const t = region[i];
        if (t.k === 'digit')
            wholePh.push(t.ch);
    }
    const maxDen = Math.max(1, Math.pow(10, denPh.length) - 1);
    let w = 0;
    let n = 0;
    let d = 1;
    if (wholePh.length > 0) {
        w = Math.floor(val);
        const r = bestFraction(val - w, maxDen);
        n = r.n;
        d = r.d;
        if (n >= d) {
            w += 1;
            n = 0;
            d = 1;
        }
    }
    else {
        const r = bestFraction(val, maxDen);
        n = r.n;
        d = r.d;
    }
    if (n > 0) {
        const g = gcd(n, d);
        n /= g;
        d /= g;
    }
    let wholeStr = '';
    if (wholePh.length > 0) {
        wholeStr = w === 0 && !wholePh.includes('0') ? '' : String(w);
        const minW = wholePh.filter((c) => c === '0').length;
        wholeStr = wholeStr.padStart(minW, '0');
    }
    let sep = '';
    if (wholePh.length > 0) {
        for (let i = 0; i < numStart; i++) {
            const t = region[i];
            if (t.k === 'digit')
                sep = '';
            else if (t.k === 'lit')
                sep += t.text;
            else if (t.k === 'space')
                sep += ' ';
        }
    }
    if (n === 0 && wholePh.length > 0)
        return `${prefix}${wholeStr}${suffix}`;
    let numStr = String(n);
    const minNumZeros = numPh.filter((c) => c === '0').length;
    numStr = numStr.padStart(minNumZeros, '0');
    if (numPh.includes('?'))
        numStr = numStr.padStart(numPh.length, ' ');
    let denStr = String(d);
    const minDenZeros = denPh.filter((c) => c === '0').length;
    denStr = denStr.padStart(minDenZeros, '0');
    if (denPh.includes('?'))
        denStr = denStr.padStart(denPh.length, ' ');
    return `${prefix}${wholeStr}${sep}${numStr}/${denStr}${suffix}`;
}
function formatNumber(v, section) {
    const tokens = tokenizeNumber(section);
    let start = -1;
    let end = -1;
    for (let i = 0; i < tokens.length; i++) {
        const k = tokens[i].k;
        if (k === 'digit' || k === 'dot' || k === 'comma' || k === 'exp' || k === 'slash') {
            if (start < 0)
                start = i;
            end = i;
        }
    }
    const pctCount = tokens.filter((t) => t.k === 'pct').length;
    const negative = v < 0;
    if (start < 0) {
        // 数字プレースホルダが無い → リテラルのみ
        return renderTokens(tokens, numberToText(v));
    }
    const prefix = renderTokens(tokens.slice(0, start));
    const suffix = renderTokens(tokens.slice(end + 1));
    const region = tokens.slice(start, end + 1);
    let dotIdx = -1;
    let expIdx = -1;
    let slashIdx = -1;
    for (let i = 0; i < region.length; i++) {
        const k = region[i].k;
        if (k === 'exp')
            expIdx = i;
        else if (k === 'slash')
            slashIdx = i;
        else if (k === 'dot' && dotIdx < 0 && expIdx < 0)
            dotIdx = i;
    }
    const intEnd = dotIdx >= 0 ? dotIdx : expIdx >= 0 ? expIdx : region.length;
    const decEnd = expIdx >= 0 ? expIdx : region.length;
    const intPh = [];
    let grouping = false;
    let scale = 0;
    for (let i = 0; i < intEnd; i++) {
        const t = region[i];
        if (t.k === 'digit')
            intPh.push(t.ch);
        else if (t.k === 'comma') {
            let later = false;
            for (let j = i + 1; j < intEnd; j++) {
                if (region[j].k === 'digit') {
                    later = true;
                    break;
                }
            }
            if (later)
                grouping = true;
            else
                scale++;
        }
    }
    const decPh = [];
    if (dotIdx >= 0) {
        for (let i = dotIdx + 1; i < decEnd; i++) {
            const t = region[i];
            if (t.k === 'digit')
                decPh.push(t.ch);
        }
    }
    let val = Math.abs(v);
    val = (val / Math.pow(1000, scale)) * Math.pow(100, pctCount);
    const minus = negative && !prefix.includes('-') ? '-' : '';
    if (slashIdx >= 0 && expIdx < 0) {
        return minus + formatFraction(val, region, slashIdx, prefix, suffix);
    }
    if (expIdx >= 0) {
        const expPh = [];
        let expSign = '';
        for (let i = expIdx + 1; i < region.length; i++) {
            const t = region[i];
            if (t.k === 'sign')
                expSign = t.ch;
            else if (t.k === 'digit')
                expPh.push(t.ch);
        }
        let e = 0;
        let mant = val;
        if (val !== 0) {
            e = Math.floor(Math.log10(val));
            mant = val / Math.pow(10, e);
        }
        let body = formatFixed(mant, intPh, decPh, grouping);
        if (Number.parseFloat(body.replace(/,/g, '')) >= 10) {
            mant /= 10;
            e += 1;
            body = formatFixed(mant, intPh, decPh, grouping);
        }
        const minExp = expPh.filter((c) => c === '0').length;
        const expStr = String(Math.abs(e)).padStart(minExp, '0');
        const expOut = `E${e < 0 ? '-' : expSign === '+' ? '+' : ''}${expStr}`;
        return `${minus}${prefix}${body}${expOut}${suffix}`;
    }
    const body = formatFixed(val, intPh, decPh, grouping);
    return `${minus}${prefix}${body}${suffix}`;
}
function tokenizeDate(section) {
    const out = [];
    let i = 0;
    const n = section.length;
    while (i < n) {
        const c = section[i];
        if (c === '"') {
            i++;
            let text = '';
            while (i < n && section[i] !== '"') {
                text += section[i];
                i++;
            }
            i++;
            out.push({ k: 'lit', text });
            continue;
        }
        if (c === '\\') {
            if (i + 1 < n)
                out.push({ k: 'lit', text: section[i + 1] });
            i += 2;
            continue;
        }
        if (c === '_') {
            out.push({ k: 'lit', text: ' ' });
            i += 2;
            continue;
        }
        if (c === '*') {
            i += 2;
            continue;
        }
        if (c === '[') {
            while (i < n && section[i] !== ']')
                i++;
            i++;
            continue;
        }
        const rest = section.slice(i);
        const am = /^AM\/PM/i.exec(rest);
        if (am) {
            out.push({ k: 'ampm', ap: false });
            i += am[0].length;
            continue;
        }
        const ap = /^A\/P/i.exec(rest);
        if (ap) {
            out.push({ k: 'ampm', ap: true });
            i += ap[0].length;
            continue;
        }
        const low = c.toLowerCase();
        if (low === 'y' || low === 'm' || low === 'd' || low === 'h' || low === 's') {
            let j = i;
            while (j < n && section[j].toLowerCase() === low)
                j++;
            out.push({ k: 'field', ch: low, n: j - i });
            i = j;
            continue;
        }
        out.push({ k: 'lit', text: c });
        i++;
    }
    return out;
}
function prevFieldChar(toks, idx) {
    for (let i = idx - 1; i >= 0; i--) {
        const t = toks[i];
        if (t.k === 'field')
            return t.ch;
    }
    return null;
}
function nextFieldChar(toks, idx) {
    for (let i = idx + 1; i < toks.length; i++) {
        const t = toks[i];
        if (t.k === 'field')
            return t.ch;
    }
    return null;
}
function formatDate(serial, section) {
    const toks = tokenizeDate(section);
    const hasAmpm = toks.some((t) => t.k === 'ampm');
    const whole = Math.trunc(serial);
    const frac = serial - whole;
    const { y, m, d } = serialToDate(whole);
    let totalSec = Math.round(frac * 86400);
    if (totalSec >= 86400)
        totalSec = 86399;
    const hh = Math.floor(totalSec / 3600);
    const mi = Math.floor((totalSec % 3600) / 60);
    const ss = totalSec % 60;
    const dow = new Date(Date.UTC(y, m - 1, d)).getUTCDay();
    let out = '';
    for (let idx = 0; idx < toks.length; idx++) {
        const t = toks[idx];
        if (t.k === 'lit') {
            out += t.text;
            continue;
        }
        if (t.k === 'ampm') {
            out += t.ap ? (hh < 12 ? 'A' : 'P') : hh < 12 ? 'AM' : 'PM';
            continue;
        }
        switch (t.ch) {
            case 'y':
                out += t.n <= 2 ? pad2(y % 100) : pad4(y);
                break;
            case 'd':
                if (t.n === 1)
                    out += String(d);
                else if (t.n === 2)
                    out += pad2(d);
                else if (t.n === 3)
                    out += DAY_ABBR[dow];
                else
                    out += DAY_FULL[dow];
                break;
            case 'h': {
                const h = hasAmpm ? hh % 12 || 12 : hh;
                out += t.n === 1 ? String(h) : pad2(h);
                break;
            }
            case 's':
                out += t.n === 1 ? String(ss) : pad2(ss);
                break;
            case 'm': {
                const prev = prevFieldChar(toks, idx);
                const next = nextFieldChar(toks, idx);
                const isMinute = prev === 'h' || next === 's';
                if (isMinute)
                    out += t.n === 1 ? String(mi) : pad2(mi);
                else if (t.n === 1)
                    out += String(m);
                else if (t.n === 2)
                    out += pad2(m);
                else if (t.n === 3)
                    out += MON_ABBR[m - 1];
                else if (t.n === 4)
                    out += MON_FULL[m - 1];
                else
                    out += MON_FULL[m - 1].charAt(0);
                break;
            }
        }
    }
    return out;
}
