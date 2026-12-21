/**
 * 検索・参照関数 (第 2 弾): XLOOKUP / XMATCH。
 *
 * lookup_array は 1 次元 (行または列)、return_array は同じ長さの行または列。
 * match_mode: 0=完全一致(既定), -1=完全一致または次に小さい, 1=完全一致または次に大きい, 2=ワイルドカード
 * search_mode: 1=先頭から(既定), -1=末尾から, 2=昇順二分探索, -2=降順二分探索
 */
import { compare, firstOf, isRange } from '../evaluator.js';
import { ERR, isError, toNumber, XlError } from '../value.js';
/** 引数を 1 次元ベクトルに変換する。2 次元の矩形は #VALUE!。 */
function vector(v) {
    if (v === undefined)
        return ERR.VALUE();
    if (!isRange(v))
        return [v];
    if (v.length > 1 && (v[0]?.length ?? 0) > 1)
        return ERR.VALUE();
    return v.flat();
}
/** 省略可能な整数引数。 */
function intArg(v, fallback) {
    if (v === undefined)
        return fallback;
    const n = toNumber(firstOf(v));
    return isError(n) ? n : Math.trunc(n);
}
function escapeRegExp(text) {
    return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
/** Excel のワイルドカード (*, ?, ~ によるエスケープ) を正規表現にする。 */
function wildcardToRegExp(pattern) {
    let body = '';
    for (let i = 0; i < pattern.length; i++) {
        const ch = pattern[i];
        if (ch === '~' && i + 1 < pattern.length) {
            body += escapeRegExp(pattern[++i]);
        }
        else if (ch === '*') {
            body += '.*';
        }
        else if (ch === '?') {
            body += '.';
        }
        else {
            body += escapeRegExp(ch);
        }
    }
    return new RegExp(`^${body}$`, 'i');
}
/**
 * 二分探索。search_mode 2 (昇順) / -2 (降順) 用。
 * 見つからなければ match_mode に応じて隣接要素を返す。
 */
function binarySearch(keys, lookup, matchMode, descending) {
    let lo = 0;
    let hi = keys.length - 1;
    while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        const cmp = compare(keys[mid] ?? null, lookup);
        if (cmp === 0)
            return mid;
        // 昇順: key < lookup なら右へ / 降順: key > lookup なら右へ
        const goRight = descending ? cmp > 0 : cmp < 0;
        if (goRight)
            lo = mid + 1;
        else
            hi = mid - 1;
    }
    if (matchMode === 0)
        return -1;
    if (!descending) {
        // 昇順: [.. hi] は lookup 未満、[lo ..] は lookup 超
        return matchMode === -1 ? (hi >= 0 ? hi : -1) : (lo < keys.length ? lo : -1);
    }
    // 降順: [.. hi] は lookup 超、[lo ..] は lookup 未満
    return matchMode === -1 ? (lo < keys.length ? lo : -1) : (hi >= 0 ? hi : -1);
}
/** 線形探索。search_mode 1 / -1 用。 */
function linearSearch(keys, lookup, matchMode, reverse) {
    const wildcard = matchMode === 2 && typeof lookup === 'string' ? wildcardToRegExp(lookup) : null;
    let best = -1;
    const n = keys.length;
    for (let step = 0; step < n; step++) {
        const i = reverse ? n - 1 - step : step;
        const key = keys[i] ?? null;
        if (wildcard) {
            if (typeof key === 'string' && wildcard.test(key))
                return i;
            continue;
        }
        const cmp = compare(key, lookup);
        if (cmp === 0)
            return i;
        if (matchMode === -1 && cmp < 0) {
            // より近い「次に小さい」値を優先
            if (best < 0 || compare(key, keys[best] ?? null) > 0)
                best = i;
        }
        else if (matchMode === 1 && cmp > 0) {
            // より近い「次に大きい」値を優先
            if (best < 0 || compare(key, keys[best] ?? null) < 0)
                best = i;
        }
    }
    return best;
}
/** 一致位置 (0 始まり) を返す。見つからなければ -1、不正なら XlError。 */
function findIndex(keys, lookup, matchMode, searchMode) {
    if (isError(lookup))
        return lookup;
    const binary = searchMode === 2 || searchMode === -2;
    if (binary && matchMode === 2)
        return ERR.VALUE();
    if (binary)
        return binarySearch(keys, lookup, matchMode, searchMode === -2);
    return linearSearch(keys, lookup, matchMode, searchMode === -1);
}
function parseOptions(args, matchIdx, searchIdx) {
    const matchMode = intArg(args[matchIdx], 0);
    if (isError(matchMode))
        return matchMode;
    const searchMode = intArg(args[searchIdx], 1);
    if (isError(searchMode))
        return searchMode;
    if (matchMode !== 0 && matchMode !== -1 && matchMode !== 1 && matchMode !== 2)
        return ERR.VALUE();
    if (searchMode !== 1 && searchMode !== -1 && searchMode !== 2 && searchMode !== -2)
        return ERR.VALUE();
    return { matchMode, searchMode };
}
export const XLOOKUP = (args) => {
    const lookup = firstOf(args[0] ?? null);
    if (isError(lookup))
        return lookup;
    const keys = vector(args[1]);
    if (keys instanceof XlError)
        return keys;
    const returns = vector(args[2]);
    if (returns instanceof XlError)
        return returns;
    if (keys.length !== returns.length)
        return ERR.VALUE();
    const opts = parseOptions(args, 4, 5);
    if (opts instanceof XlError)
        return opts;
    const idx = findIndex(keys, lookup, opts.matchMode, opts.searchMode);
    if (isError(idx))
        return idx;
    if (idx < 0) {
        return args[3] === undefined ? ERR.NA() : firstOf(args[3]);
    }
    return returns[idx] ?? null;
};
export const XMATCH = (args) => {
    const lookup = firstOf(args[0] ?? null);
    if (isError(lookup))
        return lookup;
    const keys = vector(args[1]);
    if (keys instanceof XlError)
        return keys;
    const opts = parseOptions(args, 2, 3);
    if (opts instanceof XlError)
        return opts;
    const idx = findIndex(keys, lookup, opts.matchMode, opts.searchMode);
    if (isError(idx))
        return idx;
    return idx < 0 ? ERR.NA() : idx + 1;
};
export const LOOKUP2_FUNCTIONS = {
    XLOOKUP, XMATCH,
};
