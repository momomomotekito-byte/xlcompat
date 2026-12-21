/**
 * 条件付き集計関数 (SUMIF / SUMIFS / COUNTIF / COUNTIFS / AVERAGEIF)。
 *
 * criteria 文字列は Excel 準拠:
 *  - 比較演算子 (>= <= <> = < >)
 *  - ワイルドカード (* と ?、~ でエスケープ)
 *  - 演算子なしは等価比較
 *  - 数値 criteria は数値文字列のセルとも比較
 */
import { flatten, isRange, firstOf } from '../evaluator.js';
import { ERR, XlError } from '../value.js';
/** 引数を 1 次元のセル列にする (範囲でなければ 1 要素)。 */
function cellsOf(arg) {
    return isRange(arg) ? flatten(arg) : [arg];
}
function criteriaValue(arg) {
    return arg === undefined ? null : firstOf(arg);
}
function makeCriterion(op, kind) {
    return { op, kind, num: 0, text: '', bool: false, wildcard: false };
}
/** criteria を演算子・種別・値に分解する。 */
function parseCriterion(value) {
    if (value instanceof XlError)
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
/** Excel のワイルドカードを正規表現にする (~ は次の 1 文字をエスケープ)。 */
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
/** 等価比較 (= と <> の基礎)。 */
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
    // テキスト criteria
    if (cell === null)
        return false;
    if (typeof cell === 'string')
        return textMatches(cell, c);
    if (typeof cell === 'boolean')
        return textMatches(cell ? 'TRUE' : 'FALSE', c);
    return false;
}
/** 順序比較 (< > <= >=)。数値 criteria は数値セルのみ対象にする (Excel は範囲内のテキストを無視)。 */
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
function matches(cell, c) {
    if (cell instanceof XlError)
        return false;
    if (c.op === '=')
        return equalMatch(cell, c);
    if (c.op === '<>')
        return !equalMatch(cell, c);
    return orderedMatch(cell, c);
}
/** range, criteria の組を順に解釈する。 */
function parsePairs(args, start) {
    if ((args.length - start) % 2 !== 0)
        return ERR.VALUE();
    const out = [];
    for (let i = start; i + 1 < args.length; i += 2) {
        const c = parseCriterion(criteriaValue(args[i + 1]));
        if (c instanceof XlError)
            return c;
        out.push({ cells: cellsOf(args[i]), crit: c });
    }
    return out;
}
function sumWhere(sumCells, matched, len) {
    let total = 0;
    for (let i = 0; i < len; i++) {
        if (!matched(i))
            continue;
        const s = sumCells[i] ?? null;
        if (s instanceof XlError)
            return s;
        if (typeof s === 'number')
            total += s;
    }
    return total;
}
export const SUMIF = (args) => {
    const rangeArg = args[0];
    if (rangeArg === undefined)
        return ERR.VALUE();
    const c = parseCriterion(criteriaValue(args[1]));
    if (c instanceof XlError)
        return c;
    const critCells = cellsOf(rangeArg);
    const sumCells = args[2] === undefined ? critCells : cellsOf(args[2]);
    return sumWhere(sumCells, (i) => matches(critCells[i] ?? null, c), critCells.length);
};
export const SUMIFS = (args) => {
    const sumArg = args[0];
    if (sumArg === undefined)
        return ERR.VALUE();
    const sumCells = cellsOf(sumArg);
    const pairs = parsePairs(args, 1);
    if (pairs instanceof XlError)
        return pairs;
    if (pairs.length === 0)
        return ERR.VALUE();
    const len = sumCells.length;
    if (pairs.some((p) => p.cells.length !== len))
        return ERR.VALUE();
    return sumWhere(sumCells, (i) => pairs.every((p) => matches(p.cells[i] ?? null, p.crit)), len);
};
export const COUNTIF = (args) => {
    const rangeArg = args[0];
    if (rangeArg === undefined)
        return ERR.VALUE();
    const c = parseCriterion(criteriaValue(args[1]));
    if (c instanceof XlError)
        return c;
    let n = 0;
    for (const cell of cellsOf(rangeArg))
        if (matches(cell, c))
            n++;
    return n;
};
export const COUNTIFS = (args) => {
    const pairs = parsePairs(args, 0);
    if (pairs instanceof XlError)
        return pairs;
    if (pairs.length === 0)
        return ERR.VALUE();
    const len = pairs[0].cells.length;
    if (pairs.some((p) => p.cells.length !== len))
        return ERR.VALUE();
    let n = 0;
    for (let i = 0; i < len; i++) {
        if (pairs.every((p) => matches(p.cells[i] ?? null, p.crit)))
            n++;
    }
    return n;
};
export const AVERAGEIF = (args) => {
    const rangeArg = args[0];
    if (rangeArg === undefined)
        return ERR.VALUE();
    const c = parseCriterion(criteriaValue(args[1]));
    if (c instanceof XlError)
        return c;
    const critCells = cellsOf(rangeArg);
    const avgCells = args[2] === undefined ? critCells : cellsOf(args[2]);
    let total = 0;
    let count = 0;
    for (let i = 0; i < critCells.length; i++) {
        if (!matches(critCells[i] ?? null, c))
            continue;
        const v = avgCells[i] ?? null;
        if (v instanceof XlError)
            return v;
        if (typeof v === 'number') {
            total += v;
            count++;
        }
    }
    return count === 0 ? ERR.DIV0() : total / count;
};
export const AVERAGEIFS = (args) => {
    const avgArg = args[0];
    if (avgArg === undefined)
        return ERR.VALUE();
    const avgCells = cellsOf(avgArg);
    const pairs = parsePairs(args, 1);
    if (pairs instanceof XlError)
        return pairs;
    if (pairs.length === 0)
        return ERR.VALUE();
    const len = avgCells.length;
    if (pairs.some((p) => p.cells.length !== len))
        return ERR.VALUE();
    let total = 0;
    let count = 0;
    for (let i = 0; i < len; i++) {
        if (!pairs.every((p) => matches(p.cells[i] ?? null, p.crit)))
            continue;
        const v = avgCells[i] ?? null;
        if (v instanceof XlError)
            return v;
        if (typeof v === 'number') {
            total += v;
            count++;
        }
    }
    return count === 0 ? ERR.DIV0() : total / count;
};
export const CRITERIA_FUNCTIONS = {
    SUMIF,
    SUMIFS,
    COUNTIF,
    COUNTIFS,
    AVERAGEIF,
    AVERAGEIFS,
};
