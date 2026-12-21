/**
 * 集計関数 GROUPBY / PIVOTBY (Excel 365)。
 *
 * GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array])
 * PIVOTBY(row_fields, col_fields, values, function, [field_headers],
 *         [row_total_depth], [col_total_depth], [sort_order])
 *
 * function は今回は文字列 ('SUM' など) のみ対応する。
 * 結果は ExcelValue[][] (スピル範囲) として返す。
 */
import { isRange, firstOf, compare } from '../evaluator.js';
import { ERR, isError, toNumber, toText } from '../value.js';
// ---------------------------------------------------------------------------
// 共通ヘルパー
// ---------------------------------------------------------------------------
function asMatrix(v) {
    if (v === undefined)
        return [];
    if (isRange(v))
        return v;
    return [[v]];
}
function cellAt(m, r, c) {
    return m[r]?.[c] ?? null;
}
function colCount(m) {
    let n = 0;
    for (const row of m)
        if (row.length > n)
            n = row.length;
    return n;
}
/** 型を区別したキー。数値 1 と文字列 "1" は別グループになる。 */
function keyPart(v) {
    if (v === null)
        return 'z:';
    if (typeof v === 'number')
        return `n:${v}`;
    if (typeof v === 'string')
        return `s:${v}`;
    if (typeof v === 'boolean')
        return `b:${v}`;
    return `e:${v.code}`;
}
function keyOf(cells) {
    return cells.map(keyPart).join('\u0001');
}
function intArg(v, def) {
    if (v === undefined)
        return def;
    const n = toNumber(firstOf(v));
    if (isError(n))
        return def;
    return Math.trunc(n);
}
/** 集計方法の文字列を取り出す。文字列以外は #VALUE!。 */
function functionName(v) {
    if (v === undefined)
        return null;
    const x = firstOf(v);
    if (typeof x !== 'string')
        return null;
    return x.trim().toUpperCase();
}
/** 対応している集計方法。 */
const KNOWN_AGGREGATIONS = new Set([
    'SUM', 'COUNT', 'COUNTA', 'COUNTNUM', 'COUNTNUMBERS',
    'AVERAGE', 'MAX', 'MIN', 'PRODUCT', 'MEDIAN',
]);
/** 表示用のキー (単一列なら元の値、複数列なら " / " 連結)。 */
function displayKey(parts) {
    if (parts.length === 1)
        return parts[0] ?? null;
    return parts.map((p) => toText(p)).join(' / ');
}
// ---------------------------------------------------------------------------
// 集計
// ---------------------------------------------------------------------------
function sum(nums) {
    let s = 0;
    for (const n of nums)
        s += n;
    return s;
}
function median(nums) {
    const sorted = [...nums].sort((a, b) => a - b);
    const mid = Math.floor(sorted.length / 2);
    if (sorted.length % 2 === 1)
        return sorted[mid];
    return (sorted[mid - 1] + sorted[mid]) / 2;
}
/**
 * 生のセル列を集計する。
 *  - エラーセルがあれば最初のエラーを伝播
 *  - 数値系は数値セルのみ対象
 *  - COUNT は非空セルを数える
 */
function aggregate(name, raw) {
    for (const v of raw)
        if (isError(v))
            return v;
    const nums = [];
    for (const v of raw)
        if (typeof v === 'number')
            nums.push(v);
    switch (name) {
        case 'SUM':
            return sum(nums);
        case 'COUNT':
        case 'COUNTA':
            return raw.filter((v) => v !== null).length;
        case 'COUNTNUM':
        case 'COUNTNUMBERS':
            return nums.length;
        case 'AVERAGE':
            return nums.length === 0 ? ERR.DIV0() : sum(nums) / nums.length;
        case 'MAX': {
            if (nums.length === 0)
                return 0;
            let m = nums[0];
            for (const n of nums)
                if (n > m)
                    m = n;
            return m;
        }
        case 'MIN': {
            if (nums.length === 0)
                return 0;
            let m = nums[0];
            for (const n of nums)
                if (n < m)
                    m = n;
            return m;
        }
        case 'PRODUCT': {
            if (nums.length === 0)
                return 0;
            let p = 1;
            for (const n of nums)
                p *= n;
            return p;
        }
        case 'MEDIAN':
            return nums.length === 0 ? ERR.NUM() : median(nums);
        default:
            return ERR.VALUE();
    }
}
// ---------------------------------------------------------------------------
// GROUPBY
// ---------------------------------------------------------------------------
export const GROUPBY = (args) => {
    const rowArg = args[0];
    const valArg = args[1];
    if (rowArg === undefined || valArg === undefined)
        return ERR.VALUE();
    const fn = functionName(args[2]);
    if (fn === null || !KNOWN_AGGREGATIONS.has(fn))
        return ERR.VALUE();
    const rowM = asMatrix(rowArg);
    const valM = asMatrix(valArg);
    const keyCols = Math.max(1, colCount(rowM));
    const valCols = Math.max(1, colCount(valM));
    const fieldHeaders = intArg(args[3], 0);
    const totalDepth = intArg(args[4], 0);
    const sortOrder = intArg(args[5], 0);
    const filterM = args[6] === undefined ? null : asMatrix(args[6]);
    const inputHeader = fieldHeaders === 1 || fieldHeaders === 2;
    const outputHeader = fieldHeaders === 1 || fieldHeaders === 3;
    const start = inputHeader ? 1 : 0;
    const nRows = Math.max(rowM.length, valM.length);
    const groups = new Map();
    const includedRows = [];
    for (let r = start; r < nRows; r++) {
        if (filterM !== null) {
            const f = filterM[r]?.[0] ?? filterM[0]?.[r - start] ?? true;
            const include = typeof f === 'boolean' ? f : typeof f === 'number' ? f !== 0 : true;
            if (!include)
                continue;
        }
        const keys = [];
        for (let c = 0; c < keyCols; c++)
            keys.push(cellAt(rowM, r, c));
        // 空行は無視する
        if (keys.every((k) => k === null))
            continue;
        for (const k of keys)
            if (isError(k))
                return k;
        for (let c = 0; c < valCols; c++) {
            const v = cellAt(valM, r, c);
            if (isError(v))
                return v;
        }
        const id = keyOf(keys);
        let g = groups.get(id);
        if (!g) {
            g = { keys, rows: [] };
            groups.set(id, g);
        }
        g.rows.push(r);
        includedRows.push(r);
    }
    // データ行
    let data = [];
    for (const g of groups.values()) {
        const row = [...g.keys];
        for (let c = 0; c < valCols; c++) {
            row.push(aggregate(fn, g.rows.map((r) => cellAt(valM, r, c))));
        }
        data.push(row);
    }
    // 並べ替え (sort_order は 1 始まりの出力列番号、符号で昇順/降順)
    if (sortOrder !== 0) {
        const col = Math.abs(sortOrder) - 1;
        const sign = sortOrder < 0 ? -1 : 1;
        data = data
            .map((row, i) => ({ row, i }))
            .sort((a, b) => {
            const c = compare(a.row[col] ?? null, b.row[col] ?? null) * sign;
            return c !== 0 ? c : a.i - b.i;
        })
            .map((x) => x.row);
    }
    const out = [];
    // ヘッダー
    if (outputHeader) {
        const head = [];
        for (let c = 0; c < keyCols; c++) {
            head.push(inputHeader ? cellAt(rowM, 0, c) : `Row Field ${c + 1}`);
        }
        for (let c = 0; c < valCols; c++) {
            head.push(inputHeader ? cellAt(valM, 0, c) : `Value ${c + 1}`);
        }
        out.push(head);
    }
    out.push(...data);
    // 総計行 (簡易: total_depth >= 1 で 1 行)
    if (totalDepth >= 1) {
        const total = ['Total'];
        for (let c = 1; c < keyCols; c++)
            total.push(null);
        for (let c = 0; c < valCols; c++) {
            total.push(aggregate(fn, includedRows.map((r) => cellAt(valM, r, c))));
        }
        out.push(total);
    }
    return out;
};
// ---------------------------------------------------------------------------
// PIVOTBY
// ---------------------------------------------------------------------------
export const PIVOTBY = (args) => {
    const rowArg = args[0];
    const colArg = args[1];
    const valArg = args[2];
    if (rowArg === undefined || colArg === undefined || valArg === undefined)
        return ERR.VALUE();
    const fn = functionName(args[3]);
    if (fn === null || !KNOWN_AGGREGATIONS.has(fn))
        return ERR.VALUE();
    const rowM = asMatrix(rowArg);
    const colM = asMatrix(colArg);
    const valM = asMatrix(valArg);
    const rowKeyCols = Math.max(1, colCount(rowM));
    const colKeyCols = Math.max(1, colCount(colM));
    const valCols = Math.max(1, colCount(valM));
    const fieldHeaders = intArg(args[4], 0);
    const rowTotalDepth = intArg(args[5], 0);
    const colTotalDepth = intArg(args[6], 0);
    const sortOrder = intArg(args[7], 0);
    const inputHeader = fieldHeaders === 1 || fieldHeaders === 2;
    const start = inputHeader ? 1 : 0;
    const nRows = Math.max(rowM.length, colM.length, valM.length);
    const rowKeys = new Map();
    const colKeys = new Map();
    // セル: 行キー id -> (列キー id -> 行番号配列)
    const cells = new Map();
    const allRows = [];
    for (let r = start; r < nRows; r++) {
        const rk = [];
        const ck = [];
        for (let c = 0; c < rowKeyCols; c++)
            rk.push(cellAt(rowM, r, c));
        for (let c = 0; c < colKeyCols; c++)
            ck.push(cellAt(colM, r, c));
        if (rk.every((k) => k === null) && ck.every((k) => k === null))
            continue;
        for (const k of rk)
            if (isError(k))
                return k;
        for (const k of ck)
            if (isError(k))
                return k;
        for (let c = 0; c < valCols; c++) {
            const v = cellAt(valM, r, c);
            if (isError(v))
                return v;
        }
        const rid = keyOf(rk);
        const cid = keyOf(ck);
        let rg = rowKeys.get(rid);
        if (!rg) {
            rg = { parts: rk, rows: [] };
            rowKeys.set(rid, rg);
        }
        rg.rows.push(r);
        let cg = colKeys.get(cid);
        if (!cg) {
            cg = { parts: ck, rows: [] };
            colKeys.set(cid, cg);
        }
        cg.rows.push(r);
        let line = cells.get(rid);
        if (!line) {
            line = new Map();
            cells.set(rid, line);
        }
        const list = line.get(cid);
        if (list)
            list.push(r);
        else
            line.set(cid, [r]);
        allRows.push(r);
    }
    const rowList = [...rowKeys.entries()];
    const colList = [...colKeys.entries()];
    const aggRows = (rows) => aggregate(fn, rows.map((r) => cellAt(valM, r, 0)));
    // 行の並べ替え (1 始まり: 1 = 行キー, 2 = 最初の値列)
    if (sortOrder !== 0) {
        const col = Math.abs(sortOrder) - 1;
        const sign = sortOrder < 0 ? -1 : 1;
        const valueOf = (entry) => {
            if (col === 0)
                return displayKey(entry[1].parts);
            const line = cells.get(entry[0]);
            const ck = colList[col - 1];
            if (!line || !ck)
                return null;
            const rows = line.get(ck[0]);
            return rows ? aggRows(rows) : null;
        };
        rowList
            .map((e, i) => ({ e, i }))
            .sort((a, b) => {
            const c = compare(valueOf(a.e), valueOf(b.e)) * sign;
            return c !== 0 ? c : a.i - b.i;
        })
            .forEach((x, i) => {
            rowList[i] = x.e;
        });
    }
    const out = [];
    // 1 行目: 左上は空、列キー、必要なら合計列
    const head = [null];
    for (const [, ck] of colList)
        head.push(displayKey(ck.parts));
    if (colTotalDepth >= 1)
        head.push('Total');
    out.push(head);
    // 本文
    for (const [rid, rk] of rowList) {
        const row = [displayKey(rk.parts)];
        const line = cells.get(rid);
        for (const [cid] of colList) {
            const rows = line?.get(cid);
            row.push(rows ? aggRows(rows) : null);
        }
        if (rowTotalDepth >= 1)
            row.push(aggRows(rk.rows));
        out.push(row);
    }
    // 合計行
    if (rowTotalDepth >= 1) {
        const total = ['Total'];
        for (const [, ck] of colList)
            total.push(aggRows(ck.rows));
        if (colTotalDepth >= 1)
            total.push(aggRows(allRows));
        out.push(total);
    }
    return out;
};
export const GROUPBY_FUNCTIONS = {
    GROUPBY,
    PIVOTBY,
};
