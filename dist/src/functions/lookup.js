/**
 * 検索・参照関数。
 */
import { firstOf, isRange } from '../evaluator.js';
import { ERR, isError, toNumber, XlError } from '../value.js';
import { compare } from '../evaluator.js';
function table(v) {
    if (v === undefined)
        return ERR.VALUE();
    if (isRange(v))
        return v;
    return [[v]];
}
/**
 * Excel の近似一致は「昇順を前提とした二分探索」で、
 * 昇順でない範囲では直感に反する位置を返す。その挙動を再現する。
 */
function binaryApprox(keys, lookup) {
    let lo = 0;
    let hi = keys.length - 1;
    let result = -1;
    while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        const cmp = compare(keys[mid] ?? null, lookup);
        if (cmp <= 0) {
            result = mid;
            lo = mid + 1;
        }
        else {
            hi = mid - 1;
        }
    }
    return result;
}
/** 降順リストでの MATCH(-1) 用二分探索: lookup 以上の最小値を探す */
function binaryApproxDesc(keys, lookup) {
    let lo = 0;
    let hi = keys.length - 1;
    let result = -1;
    while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        const cmp = compare(keys[mid] ?? null, lookup);
        if (cmp >= 0) {
            result = mid;
            lo = mid + 1;
        }
        else {
            hi = mid - 1;
        }
    }
    return result;
}
/** lookup の正規化: 空セルは数値 0 として扱われる */
function normalizeLookup(v) {
    return v === null ? 0 : v;
}
/**
 * Excel の検索関数は lookup と同じ型の要素だけを対象に検索する
 * (空セルは 0 に正規化される)。元の配列の位置を保持して返す。
 */
function typeFiltered(keys, lookupRaw) {
    const lookup = normalizeLookup(lookupRaw);
    const lt = typeof lookup;
    const vals = [];
    const positions = [];
    keys.forEach((k, i) => {
        if (typeof k === lt) {
            vals.push(k);
            positions.push(i);
        }
    });
    return { vals, positions };
}
function numArg(v) {
    return toNumber(firstOf(v ?? null));
}
export const VLOOKUP = (args) => {
    const lookupRaw = firstOf(args[0] ?? null);
    if (lookupRaw instanceof XlError)
        return lookupRaw;
    const tbl = table(args[1]);
    if (isError(tbl))
        return tbl;
    const colIdx = numArg(args[2]);
    if (isError(colIdx))
        return colIdx;
    const exact = args[3] === undefined
        ? true
        : (() => {
            const b = firstOf(args[3]);
            if (b === null)
                return true;
            if (typeof b === 'boolean')
                return !b; // FALSE=0 -> exact
            const n = toNumber(b);
            return isError(n) ? true : n === 0;
        })();
    const col = Math.trunc(colIdx) - 1;
    if (col < 0)
        return ERR.VALUE();
    const keys = tbl.map((row) => row[0] ?? null);
    const { vals, positions } = typeFiltered(keys, lookupRaw);
    const lookup = normalizeLookup(lookupRaw);
    let matchRow = -1;
    if (exact) {
        const pos = vals.findIndex((x) => compare(x, lookup) === 0);
        if (pos >= 0)
            matchRow = positions[pos];
    }
    else {
        const pos = binaryApprox(vals, lookup);
        if (pos >= 0)
            matchRow = positions[pos];
    }
    if (matchRow < 0)
        return ERR.NA();
    const row = tbl[matchRow];
    if (col >= row.length)
        return ERR.REF();
    return row[col] ?? null;
};
export const HLOOKUP = (args) => {
    const lookupRaw = firstOf(args[0] ?? null);
    if (lookupRaw instanceof XlError)
        return lookupRaw;
    const tbl = table(args[1]);
    if (isError(tbl))
        return tbl;
    const rowIdx = numArg(args[2]);
    if (isError(rowIdx))
        return rowIdx;
    const row = Math.trunc(rowIdx) - 1;
    if (row < 0)
        return ERR.VALUE();
    const header = tbl[0] ?? [];
    const { vals, positions } = typeFiltered(header, lookupRaw);
    const pos = binaryApprox(vals, normalizeLookup(lookupRaw));
    if (pos < 0)
        return ERR.NA();
    const matchCol = positions[pos];
    const target = tbl[row];
    if (!target)
        return ERR.REF();
    return target[matchCol] ?? null;
};
/**
 * Excel の MATCH(1) は空セルを「後ろの最初の非空セルの値」として扱う (実測)。
 * 後ろに非空セルがなければ空のまま (型フィルタで除外される)。
 */
function inheritEmpty(keys) {
    const out = [...keys];
    for (let i = out.length - 1; i >= 0; i--) {
        if (out[i] === null) {
            let j = i + 1;
            while (j < out.length && out[j] === null)
                j++;
            if (j < out.length)
                out[i] = out[j];
        }
    }
    return out;
}
export const MATCH = (args) => {
    const lookupRaw = firstOf(args[0] ?? null);
    if (lookupRaw instanceof XlError)
        return lookupRaw;
    const v = args[1];
    if (v === undefined)
        return ERR.VALUE();
    const list = isRange(v) ? v.flat() : [v];
    const typeArg = args[2] === undefined ? 1 : numArg(args[2]);
    if (isError(typeArg))
        return typeArg;
    const matchType = Math.trunc(typeArg);
    const effective = matchType > 0 ? inheritEmpty(list) : list;
    const { vals, positions } = typeFiltered(effective, lookupRaw);
    const lookup = normalizeLookup(lookupRaw);
    let pos;
    if (matchType === 0) {
        pos = vals.findIndex((x) => compare(x, lookup) === 0);
    }
    else if (matchType > 0) {
        pos = binaryApprox(vals, lookup);
    }
    else {
        // Excel は降順モードで完全一致を最初に探す (実測で 100→110/117 に改善)
        pos = vals.findIndex((x) => compare(x, lookup) === 0);
        if (pos < 0)
            pos = binaryApproxDesc(vals, lookup);
    }
    return pos < 0 ? ERR.NA() : positions[pos] + 1;
};
export const INDEX = (args) => {
    const v = args[0];
    if (v === undefined)
        return ERR.VALUE();
    const arr = isRange(v) ? v : [[v]];
    const rowNum = numArg(args[1]);
    if (isError(rowNum))
        return rowNum;
    const colNum = args[2] === undefined ? 1 : numArg(args[2]);
    if (isError(colNum))
        return colNum;
    const r = Math.trunc(rowNum) - 1;
    const c = Math.trunc(colNum) - 1;
    if (r < 0 || c < 0)
        return ERR.VALUE();
    const row = arr[r];
    if (!row)
        return ERR.REF();
    if (c >= row.length)
        return ERR.REF();
    const cell = row[c];
    // Excel の INDEX は空セルを 0 として返す
    return cell === undefined || cell === null ? 0 : cell;
};
export const CHOOSE = (args) => {
    const idx = numArg(args[0]);
    if (isError(idx))
        return idx;
    const i = Math.trunc(idx);
    if (i < 1 || i >= args.length)
        return ERR.VALUE();
    return firstOf(args[i]);
};
export const LOOKUP_FUNCTIONS = {
    VLOOKUP, HLOOKUP, MATCH, INDEX, CHOOSE,
};
