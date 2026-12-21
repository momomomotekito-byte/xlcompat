/**
 * 文字列関数の補完モジュール (text.ts / text2.ts をさらに拡張する)。
 *
 *  - ASC / JIS(DBCS): 全角・半角の英数字・記号変換
 *  - PHONETIC: フリガナ (ふりがな情報は持てないので簡易実装)
 *  - REGEXTEST / REGEXEXTRACT / REGEXREPLACE: 正規表現関数
 *  - ENCODEURL: URL エンコード
 *  - NUMBERSTRING: 漢数字表記 (Excel 日本語版)
 *  - YEN: 円記号付き書式
 */
import { flatten, firstOf, isRange } from '../evaluator.js';
import { ERR, isError, toNumber, toText, XlError } from '../value.js';
/** スカラー引数を文字列化する (範囲は左上、欠落は空文字)。 */
function textArg(v) {
    const s = firstOf(v ?? null);
    if (s instanceof XlError)
        return s;
    return toText(s);
}
/** スカラー引数を数値化する。 */
function numArg(v) {
    return toNumber(firstOf(v ?? null));
}
/* ------------------------------------------------------------------ */
/* 全角 ⇔ 半角                                                         */
/* ------------------------------------------------------------------ */
/** 全角英数字・記号 (U+FF01..U+FF5E) と全角空白を半角にする。 */
function toHalfWidth(s) {
    let out = '';
    for (const ch of s) {
        const cp = ch.codePointAt(0);
        if (cp === 0x3000)
            out += ' ';
        else if (cp >= 0xff01 && cp <= 0xff5e)
            out += String.fromCharCode(cp - 0xfee0);
        else
            out += ch;
    }
    return out;
}
/** 半角英数字・記号 (U+0021..U+007E) と半角空白を全角にする。 */
function toFullWidth(s) {
    let out = '';
    for (const ch of s) {
        const cp = ch.codePointAt(0);
        if (cp === 0x20)
            out += '\u3000';
        else if (cp >= 0x21 && cp <= 0x7e)
            out += String.fromCharCode(cp + 0xfee0);
        else
            out += ch;
    }
    return out;
}
export const ASC = (args) => {
    const s = textArg(args[0]);
    return isError(s) ? s : toHalfWidth(s);
};
export const JIS = (args) => {
    const s = textArg(args[0]);
    return isError(s) ? s : toFullWidth(s);
};
/** DBCS は JIS の別名。 */
export const DBCS = JIS;
/* ------------------------------------------------------------------ */
/* PHONETIC                                                            */
/* ------------------------------------------------------------------ */
/**
 * PHONETIC: セルのフリガナ。
 * ふりがな情報 (ルビ) は値モデルに持てないため、数値は文字列化し、
 * 文字列 (漢字など) はそのまま返す。空セルは ""。
 */
export const PHONETIC = (args) => {
    const v = args[0];
    if (v === undefined)
        return '';
    const cells = isRange(v) ? flatten(v) : [v];
    let out = '';
    for (const cell of cells) {
        if (isError(cell))
            return cell;
        if (cell === null)
            continue;
        out += toText(cell);
    }
    return out;
};
/* ------------------------------------------------------------------ */
/* 正規表現                                                            */
/* ------------------------------------------------------------------ */
/** パターンを RegExp にコンパイルする。不正なら #VALUE!。 */
function compile(pattern, flags = '') {
    try {
        return new RegExp(pattern, flags);
    }
    catch {
        return ERR.VALUE();
    }
}
export const REGEXTEST = (args) => {
    const text = textArg(args[0]);
    if (isError(text))
        return text;
    const pattern = textArg(args[1]);
    if (isError(pattern))
        return pattern;
    const re = compile(pattern);
    if (isError(re))
        return re;
    return re.test(text);
};
export const REGEXEXTRACT = (args) => {
    const text = textArg(args[0]);
    if (isError(text))
        return text;
    const pattern = textArg(args[1]);
    if (isError(pattern))
        return pattern;
    const mode = args[2] === undefined ? 0 : numArg(args[2]);
    if (isError(mode))
        return mode;
    const returnMode = Math.trunc(mode);
    if (returnMode !== 0 && returnMode !== 1)
        return ERR.VALUE();
    const re = compile(pattern);
    if (isError(re))
        return re;
    const m = re.exec(text);
    if (!m)
        return ERR.NA();
    if (returnMode === 0)
        return m[0];
    // キャプチャグループ 1 を返す。存在しなければ #N/A。
    return m[1] ?? ERR.NA();
};
/** replacement の $ 記法 ($&, $1, $<name>, $`, $' など) を展開する。 */
function expandReplacement(template, m, text) {
    return template.replace(/\$(\$|&|`|'|\d{1,2}|<[^>]+>)/g, (_whole, token) => {
        if (token === '$')
            return '$';
        if (token === '&')
            return m[0];
        if (token === '`')
            return text.slice(0, m.index);
        if (token === "'")
            return text.slice(m.index + m[0].length);
        if (token.startsWith('<')) {
            const name = token.slice(1, -1);
            return m.groups?.[name] ?? '';
        }
        const n = Number(token);
        return m[n] ?? '';
    });
}
/**
 * REGEXREPLACE(text, pattern, replacement, [occurrence])
 * occurrence: 省略/0=すべて、正=先頭から n 番目、負=末尾から n 番目。
 */
export const REGEXREPLACE = (args) => {
    const text = textArg(args[0]);
    if (isError(text))
        return text;
    const pattern = textArg(args[1]);
    if (isError(pattern))
        return pattern;
    const replacement = textArg(args[2]);
    if (isError(replacement))
        return replacement;
    const occ = args[3] === undefined ? 0 : numArg(args[3]);
    if (isError(occ))
        return occ;
    const occurrence = Math.trunc(occ);
    const base = compile(pattern);
    if (isError(base))
        return base;
    const flags = base.flags.includes('g') ? base.flags : base.flags + 'g';
    const re = new RegExp(base.source, flags);
    // 全一致を列挙する (空一致は lastIndex を進める)。
    const matches = [];
    let m;
    while ((m = re.exec(text)) !== null) {
        matches.push(m);
        if (m[0] === '')
            re.lastIndex++;
    }
    if (matches.length === 0)
        return text;
    let target;
    if (occurrence === 0)
        target = null; // すべて
    else if (occurrence > 0)
        target = occurrence - 1;
    else
        target = matches.length + occurrence;
    if (target !== null && (target < 0 || target >= matches.length))
        return text;
    let out = '';
    let last = 0;
    for (let i = 0; i < matches.length; i++) {
        const mm = matches[i];
        out += text.slice(last, mm.index);
        out += target === null || i === target ? expandReplacement(replacement, mm, text) : mm[0];
        last = mm.index + mm[0].length;
    }
    out += text.slice(last);
    return out;
};
/* ------------------------------------------------------------------ */
/* ENCODEURL                                                           */
/* ------------------------------------------------------------------ */
/**
 * ENCODEURL: URL エンコード。
 * encodeURIComponent は !'()* を残すが、Excel はこれらも %XX にする。
 */
export const ENCODEURL = (args) => {
    const s = textArg(args[0]);
    if (isError(s))
        return s;
    return encodeURIComponent(s).replace(/[!'()*]/g, (c) => '%' + c.charCodeAt(0).toString(16).toUpperCase());
};
/* ------------------------------------------------------------------ */
/* NUMBERSTRING                                                        */
/* ------------------------------------------------------------------ */
const KANJI_DIGITS = {
    1: ['', '一', '二', '三', '四', '五', '六', '七', '八', '九'],
    2: ['', '壱', '弐', '参', '肆', '伍', '陸', '漆', '捌', '玖'],
};
const SMALL_UNITS = {
    1: ['', '十', '百', '千'],
    2: ['', '拾', '百', '千'],
};
const BIG_UNITS = ['', '万', '億', '兆', '京'];
/** 整数を漢数字にする (type 1=通常, 2=大字)。 */
function integerToKanji(n, type) {
    if (n === 0)
        return '零';
    const digits = KANJI_DIGITS[type];
    const units = SMALL_UNITS[type];
    const groups = [];
    let rest = n;
    while (rest > 0) {
        groups.push(rest % 10000);
        rest = Math.floor(rest / 10000);
    }
    let out = '';
    for (let gi = groups.length - 1; gi >= 0; gi--) {
        const g = groups[gi];
        if (g === 0)
            continue;
        let gs = '';
        for (let p = 3; p >= 0; p--) {
            const d = Math.floor(g / 10 ** p) % 10;
            if (d === 0)
                continue;
            gs += digits[d] + units[p];
        }
        out += gs + (BIG_UNITS[gi] ?? '');
    }
    return out;
}
/** 各桁を漢数字にする (type 3)。123 → 一二三 */
function digitsToKanji(n) {
    if (n === 0)
        return '零';
    const map = '〇一二三四五六七八九';
    return String(n)
        .split('')
        .map((d) => map[Number(d)])
        .join('');
}
export const NUMBERSTRING = (args) => {
    const n = numArg(args[0]);
    if (isError(n))
        return n;
    const t = numArg(args[1]);
    if (isError(t))
        return t;
    const type = Math.trunc(t);
    if (type !== 1 && type !== 2 && type !== 3)
        return ERR.VALUE();
    const value = Math.trunc(n);
    const sign = value < 0 ? 'マイナス' : '';
    const abs = Math.abs(value);
    let body = type === 3 ? digitsToKanji(abs) : integerToKanji(abs, type);
    // Excel は位取りの前の「一」を省く (一百二十三 → 百二十三)
    if (type === 1 && body.startsWith('一') && /^[十百千]/.test(body.slice(1)) && body.length > 1) {
        body = body.slice(1);
    }
    return sign + body;
};
/* ------------------------------------------------------------------ */
/* YEN                                                                 */
/* ------------------------------------------------------------------ */
export const YEN = (args) => {
    const n = numArg(args[0]);
    if (isError(n))
        return n;
    const d = args[1] === undefined ? 0 : numArg(args[1]);
    if (isError(d))
        return d;
    const decimals = Math.trunc(d);
    const factor = 10 ** decimals;
    const rounded = Math.round(Math.abs(n) * factor) / factor;
    const fixed = decimals > 0 ? rounded.toFixed(decimals) : String(rounded);
    const [intPart, fracPart] = fixed.split('.');
    const grouped = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    const body = fracPart === undefined ? grouped : `${grouped}.${fracPart}`;
    return (n < 0 ? '¥-' : '¥') + body;
};
/* ------------------------------------------------------------------ */
const THAI_DIGITS = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const THAI_POS = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];
/** 6 桁以下のタイ語表記 */
function thaiGroup(n) {
    let out = '';
    const s = String(n);
    const len = s.length;
    for (let i = 0; i < len; i++) {
        const d = Number(s[i]);
        const pos = len - i - 1;
        if (d === 0)
            continue;
        if (pos === 0) {
            // 1 の位: 直前が十以上なら「เอ็ด」
            out += d === 1 && len > 1 ? 'เอ็ด' : THAI_DIGITS[d];
        }
        else if (pos === 1) {
            out += d === 1 ? 'สิบ' : d === 2 ? 'ยี่สิบ' : THAI_DIGITS[d] + 'สิบ';
        }
        else {
            out += THAI_DIGITS[d] + THAI_POS[pos];
        }
    }
    return out;
}
function thaiNumber(n) {
    if (n === 0)
        return 'ศูนย์';
    const groups = [];
    let x = Math.floor(n);
    while (x > 0) {
        groups.unshift(x % 1_000_000);
        x = Math.floor(x / 1_000_000);
    }
    let out = '';
    groups.forEach((g, idx) => {
        if (g === 0)
            return;
        // 上位グループの直後の 1 は「เอ็ด」(例: 1000001 = หนึ่งล้านเอ็ด)
        out += idx > 0 && g === 1 ? 'เอ็ด' : thaiGroup(g);
        const remaining = groups.length - idx - 1;
        if (remaining > 0)
            out += 'ล้าน'.repeat(remaining);
    });
    return out;
}
export const BAHTTEXT = (args) => {
    const n = numArg(args[0]);
    if (isError(n))
        return n;
    const baht = Math.floor(Math.abs(n));
    const satang = Math.round((Math.abs(n) - baht) * 100);
    let out = (n < 0 ? 'ลบ' : '') + thaiNumber(baht) + 'บาท';
    out += satang === 0 ? 'ถ้วน' : thaiNumber(satang) + 'สตางค์';
    return out;
};
export const TEXT3_FUNCTIONS = {
    ASC, JIS, DBCS, PHONETIC,
    REGEXTEST, REGEXEXTRACT, REGEXREPLACE,
    ENCODEURL, NUMBERSTRING, YEN, BAHTTEXT,
};
