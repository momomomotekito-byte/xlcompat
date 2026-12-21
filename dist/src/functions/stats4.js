/**
 * 統計・参照・情報系関数 (第 4 弾)。
 *
 *  - パーセント順位: PERCENTRANK.EXC
 *  - 検索: LOOKUP
 *  - 参照情報: AREAS / SHEET / SHEETS
 *  - 情報: ISFORMULA
 *  - XML: FILTERXML (最小限の XPath)
 *  - 数学: FACTDOUBLE
 *
 * このエンジンは参照を「値」としてしか受け取らないため、
 * AREAS / SHEET / SHEETS / ISFORMULA は近似実装になっている。
 */
import { compare, firstOf, flatten, isRange } from '../evaluator.js';
import { ERR, isError, toNumber } from '../value.js';
function scalarOf(v) {
    return v === undefined ? null : firstOf(v);
}
function numArg(v) {
    return toNumber(scalarOf(v));
}
function oneDim(v) {
    return isRange(v) ? flatten(v) : [v];
}
/** 比較用の型ランク: 数値(空セル含む) < 文字列 < 論理値 */
function rankOf(v) {
    if (typeof v === 'string')
        return 1;
    if (typeof v === 'boolean')
        return 2;
    return 0;
}
/** 範囲から数値だけを集める (テキスト・論理値・空セルは無視、エラーは伝播)。 */
function numericList(v) {
    const out = [];
    for (const cell of flatten(v)) {
        if (typeof cell === 'number')
            out.push(cell);
        else if (isError(cell))
            return cell;
    }
    return out;
}
// ---------------------------------------------------------------------------
// PERCENTRANK.EXC
// ---------------------------------------------------------------------------
export const PERCENTRANK_EXC = (args) => {
    const arr = args[0];
    if (arr === undefined)
        return ERR.VALUE();
    const nums = numericList(arr);
    if (isError(nums))
        return nums;
    if (nums.length === 0)
        return ERR.NUM();
    if (args[1] === undefined)
        return ERR.VALUE();
    const rawX = scalarOf(args[1]);
    if (isError(rawX))
        return rawX;
    const x = toNumber(rawX);
    if (isError(x))
        return x;
    let sig = 3;
    if (args[2] !== undefined) {
        const s = numArg(args[2]);
        if (isError(s))
            return s;
        sig = Math.trunc(s);
        if (sig < 1)
            return ERR.NUM();
    }
    const sorted = [...nums].sort((a, b) => a - b);
    const n = sorted.length;
    const min = sorted[0];
    const max = sorted[n - 1];
    if (x < min || x > max)
        return ERR.NA();
    // x より小さい要素数
    let below = 0;
    while (below < n && sorted[below] < x)
        below++;
    let rank;
    if (below < n && sorted[below] === x) {
        // 一致: 最初の出現位置を 1 始まりで使う
        rank = (below + 1) / (n + 1);
    }
    else {
        // 補間: 下側 below-1, 上側 below
        const lo = sorted[below - 1];
        const hi = sorted[below];
        const frac = hi === lo ? 0 : (x - lo) / (hi - lo);
        rank = (below + frac) / (n + 1);
    }
    const factor = 10 ** sig;
    return Math.trunc(rank * factor) / factor;
};
// ---------------------------------------------------------------------------
// LOOKUP
// ---------------------------------------------------------------------------
export const LOOKUP = (args) => {
    if (args[0] === undefined || args[1] === undefined)
        return ERR.VALUE();
    const lookup = scalarOf(args[0]);
    if (isError(lookup))
        return lookup;
    const keys = oneDim(args[1]);
    const lookupRank = rankOf(lookup === null ? 0 : lookup);
    let best = -1;
    for (let i = 0; i < keys.length; i++) {
        const k = keys[i] ?? null;
        if (isError(k))
            continue; // エラーは検索対象外
        if (rankOf(k) !== lookupRank)
            continue; // 型が違う要素は無視
        if (compare(k, lookup) <= 0)
            best = i;
    }
    if (best < 0)
        return ERR.NA();
    if (args[2] === undefined)
        return keys[best] ?? null;
    const results = oneDim(args[2]);
    if (best >= results.length)
        return ERR.REF();
    return results[best] ?? null;
};
// ---------------------------------------------------------------------------
// 参照情報 (近似)
// ---------------------------------------------------------------------------
export const AREAS = (args) => {
    if (args[0] === undefined)
        return ERR.VALUE();
    // 参照の和集合はこのエンジンでは表現できないため常に 1
    return 1;
};
export const SHEET = () => 1;
export const SHEETS = () => 1;
export const ISFORMULA = (args) => {
    if (args[0] === undefined)
        return ERR.VALUE();
    // 参照の「元の式」は関数に渡ってこないため、近似として常に FALSE
    return false;
};
// ---------------------------------------------------------------------------
// FACTDOUBLE
// ---------------------------------------------------------------------------
export const FACTDOUBLE = (args) => {
    if (args[0] === undefined)
        return ERR.VALUE();
    const raw = numArg(args[0]);
    if (isError(raw))
        return raw;
    const n = Math.trunc(raw);
    if (n < 0)
        return ERR.NUM();
    let result = 1;
    for (let k = n; k > 1; k -= 2)
        result *= k;
    return result;
};
function decodeEntities(s) {
    return s.replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (_m, body) => {
        if (body[0] === '#') {
            const cp = body[1] === 'x' || body[1] === 'X'
                ? Number.parseInt(body.slice(2), 16)
                : Number.parseInt(body.slice(1), 10);
            return Number.isFinite(cp) ? String.fromCodePoint(cp) : '';
        }
        switch (body) {
            case 'amp': return '&';
            case 'lt': return '<';
            case 'gt': return '>';
            case 'quot': return '"';
            case 'apos': return "'";
            default: return `&${body};`;
        }
    });
}
function localName(name) {
    const i = name.indexOf(':');
    return i >= 0 ? name.slice(i + 1) : name;
}
/** 最小限の XML パーサ。失敗時は null。 */
function parseXml(src) {
    const doc = { name: '#document', attrs: [], children: [], texts: [] };
    const stack = [doc];
    const n = src.length;
    let i = 0;
    const skipTo = (needle, from) => src.indexOf(needle, from);
    while (i < n) {
        if (src[i] !== '<') {
            const next = src.indexOf('<', i);
            const end = next < 0 ? n : next;
            stack[stack.length - 1].texts.push(decodeEntities(src.slice(i, end)));
            i = end;
            continue;
        }
        if (src.startsWith('<?', i)) {
            const e = skipTo('?>', i + 2);
            if (e < 0)
                return null;
            i = e + 2;
            continue;
        }
        if (src.startsWith('<!--', i)) {
            const e = skipTo('-->', i + 4);
            if (e < 0)
                return null;
            i = e + 3;
            continue;
        }
        if (src.startsWith('<![CDATA[', i)) {
            const e = skipTo(']]>', i + 9);
            if (e < 0)
                return null;
            stack[stack.length - 1].texts.push(src.slice(i + 9, e));
            i = e + 3;
            continue;
        }
        if (src.startsWith('<!', i)) {
            const e = skipTo('>', i + 2);
            if (e < 0)
                return null;
            i = e + 1;
            continue;
        }
        if (src[i + 1] === '/') {
            const e = skipTo('>', i + 2);
            if (e < 0)
                return null;
            const name = src.slice(i + 2, e).trim();
            // 一致する要素まで pop
            for (let s = stack.length - 1; s > 0; s--) {
                if (stack[s].name === name) {
                    stack.length = s;
                    break;
                }
            }
            i = e + 1;
            continue;
        }
        // 開始タグ: 引用符内の '>' を無視して閉じ位置を探す
        let j = i + 1;
        let quote = null;
        for (; j < n; j++) {
            const ch = src[j];
            if (quote) {
                if (ch === quote)
                    quote = null;
            }
            else if (ch === '"' || ch === "'") {
                quote = ch;
            }
            else if (ch === '>') {
                break;
            }
        }
        if (j >= n)
            return null;
        let inner = src.slice(i + 1, j).trim();
        const selfClosing = inner.endsWith('/');
        if (selfClosing)
            inner = inner.slice(0, -1).trim();
        const nameMatch = /^[^\s/>]+/.exec(inner);
        if (!nameMatch)
            return null;
        const name = nameMatch[0];
        const attrSrc = inner.slice(name.length);
        const attrs = [];
        const attrRe = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
        let m;
        while ((m = attrRe.exec(attrSrc)) !== null) {
            attrs.push({ name: m[1], value: decodeEntities(m[2] ?? m[3] ?? '') });
        }
        const el = { name, attrs, children: [], texts: [] };
        stack[stack.length - 1].children.push(el);
        if (!selfClosing)
            stack.push(el);
        i = j + 1;
    }
    return doc;
}
function parseXPath(xp) {
    const steps = [];
    let i = 0;
    let axis = 'child';
    if (xp.startsWith('//')) {
        axis = 'descendant';
        i = 2;
    }
    else if (xp.startsWith('/')) {
        i = 1;
    }
    while (i < xp.length) {
        // セグメントを '[' ']' を考慮して読む
        const start = i;
        let depth = 0;
        while (i < xp.length) {
            const ch = xp[i];
            if (ch === '[')
                depth++;
            else if (ch === ']')
                depth--;
            else if (ch === '/' && depth === 0)
                break;
            i++;
        }
        const seg = xp.slice(start, i).trim();
        if (seg === '')
            return null;
        if (seg.startsWith('@')) {
            steps.push({ axis, name: seg.slice(1), index: null, kind: 'attr' });
        }
        else if (seg === 'text()') {
            steps.push({ axis, name: '', index: null, kind: 'text' });
        }
        else {
            const m = /^([^\[]+?)(?:\[(\d+)\])?$/.exec(seg);
            if (!m)
                return null;
            steps.push({
                axis,
                name: m[1],
                index: m[2] === undefined ? null : Number.parseInt(m[2], 10),
                kind: 'element',
            });
        }
        if (i < xp.length) {
            if (xp[i + 1] === '/') {
                axis = 'descendant';
                i += 2;
            }
            else {
                axis = 'child';
                i += 1;
            }
        }
    }
    return steps;
}
function nameMatches(nodeName, seg) {
    return seg === '*' || nodeName === seg || localName(nodeName) === seg;
}
function collectDescendants(node, seg, out) {
    for (const child of node.children) {
        if (nameMatches(child.name, seg))
            out.push(child);
        collectDescendants(child, seg, out);
    }
}
function textContent(node) {
    let s = node.texts.join('');
    for (const child of node.children)
        s += textContent(child);
    return s;
}
export const FILTERXML = (args) => {
    const xmlVal = scalarOf(args[0]);
    const xpathVal = scalarOf(args[1]);
    if (isError(xmlVal))
        return xmlVal;
    if (isError(xpathVal))
        return xpathVal;
    if (typeof xmlVal !== 'string' || typeof xpathVal !== 'string')
        return ERR.VALUE();
    const doc = parseXml(xmlVal);
    if (!doc)
        return ERR.VALUE();
    const steps = parseXPath(xpathVal);
    if (!steps || steps.length === 0)
        return ERR.VALUE();
    let current = [doc];
    let stringResult = null;
    for (const step of steps) {
        if (step.kind === 'attr' || step.kind === 'text') {
            const values = [];
            for (const node of current) {
                if (step.kind === 'text') {
                    values.push(textContent(node));
                }
                else {
                    for (const a of node.attrs) {
                        if (a.name === step.name || localName(a.name) === step.name)
                            values.push(a.value);
                    }
                }
            }
            if (values.length === 0)
                return ERR.VALUE();
            stringResult = values[0];
            current = [];
            break;
        }
        const next = [];
        for (const node of current) {
            if (step.axis === 'child') {
                for (const child of node.children) {
                    if (nameMatches(child.name, step.name))
                        next.push(child);
                }
            }
            else {
                collectDescendants(node, step.name, next);
            }
        }
        current = step.index === null
            ? next
            : (next.length >= step.index ? [next[step.index - 1]] : []);
        if (current.length === 0)
            return ERR.VALUE();
    }
    if (stringResult !== null)
        return coerceXmlValue(stringResult);
    if (current.length === 0)
        return ERR.VALUE();
    return coerceXmlValue(textContent(current[0]));
};
/** Excel の FILTERXML は XML のテキストを数値・真偽値に解釈する。 */
function coerceXmlValue(s) {
    const t = s.trim();
    if (t === '')
        return '';
    const n = Number(t);
    if (Number.isFinite(n))
        return n;
    const up = t.toUpperCase();
    if (up === 'TRUE')
        return true;
    if (up === 'FALSE')
        return false;
    return s;
}
/* ------------------------------------------------------------------ */
/* A 版の分散・標準偏差 (論理値とテキストも数値として扱う)            */
/* ------------------------------------------------------------------ */
function numbersA(args) {
    const out = [];
    for (const arg of args) {
        const cells = isRange(arg) ? flatten(arg) : [arg];
        for (const cell of cells) {
            if (cell === null)
                continue;
            if (isError(cell))
                return cell;
            if (typeof cell === 'number') {
                out.push(cell);
                continue;
            }
            if (typeof cell === 'boolean') {
                out.push(cell ? 1 : 0);
                continue;
            }
            const n = toNumber(cell);
            if (isError(n))
                return n;
            out.push(n);
        }
    }
    return out;
}
function varianceOf(nums, sample) {
    const n = nums.length;
    if (sample ? n < 2 : n < 1)
        return ERR.DIV0();
    const mean = nums.reduce((a, b) => a + b, 0) / n;
    const ss = nums.reduce((a, b) => a + (b - mean) * (b - mean), 0);
    return ss / (sample ? n - 1 : n);
}
export const VARA = (args) => {
    const nums = numbersA(args);
    if (isError(nums))
        return nums;
    return varianceOf(nums, true);
};
export const VARPA = (args) => {
    const nums = numbersA(args);
    if (isError(nums))
        return nums;
    return varianceOf(nums, false);
};
export const STDEVA = (args) => {
    const nums = numbersA(args);
    if (isError(nums))
        return nums;
    const v = varianceOf(nums, true);
    return isError(v) ? v : Math.sqrt(v);
};
export const STDEVPA = (args) => {
    const nums = numbersA(args);
    if (isError(nums))
        return nums;
    const v = varianceOf(nums, false);
    return isError(v) ? v : Math.sqrt(v);
};
export const STATS4_FUNCTIONS = {
    STDEVA,
    STDEVPA,
    VARA,
    VARPA,
    'PERCENTRANK.EXC': PERCENTRANK_EXC,
    LOOKUP,
    AREAS,
    SHEET,
    SHEETS,
    ISFORMULA,
    FILTERXML,
    FACTDOUBLE,
};
