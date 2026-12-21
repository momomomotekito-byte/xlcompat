/**
 * ピボット集計。
 *
 * - `computePivot`: 2 次元の値表 (1 行目がフィールド名) を、行/列/値フィールドの
 *   指定に従って集計する。
 * - `parsePivotTable`: xl/pivotTables/pivotTableN.xml を best-effort で読み、
 *   PivotDefinition に変換する。
 *
 * 既存の value.ts / xlsx.ts の API だけを利用し、外部依存は持たない。
 */
import { XlError, toText } from './value.js';
import { parseXml } from './xlsx.js';
// ---------------------------------------------------------------------------
// 共通ヘルパー
// ---------------------------------------------------------------------------
/** 行から値を取り出す。範囲外や欠損は空セル (null) として扱う。 */
function cellAt(row, index) {
    if (!row)
        return null;
    const v = row[index];
    return v === undefined ? null : v;
}
/**
 * グループ化用のキー。
 * 型が違えば別グループになるよう、型ごとの接頭辞を付ける
 * (例: 数値 1 と文字列 "1" は別)。
 */
function keyOf(value) {
    if (value === null)
        return 'empty';
    if (value instanceof XlError)
        return 'err:' + value.code;
    if (typeof value === 'number')
        return 'num:' + (Object.is(value, -0) ? 0 : value);
    if (typeof value === 'boolean')
        return 'bool:' + (value ? 1 : 0);
    return 'str:' + value;
}
function tupleKey(tuple) {
    return tuple.map(keyOf).join('\u0001');
}
/**
 * 並べ替え用の比較。数値 -> 文字列 -> 真偽値 -> エラー -> 空 の順。
 * 空の項目を最後に置く扱いは呼び出し側 (orderedIndices) で行う。
 */
function compareValues(a, b) {
    const rank = (v) => {
        if (v === null || v === '')
            return 4;
        if (typeof v === 'number')
            return 0;
        if (typeof v === 'string')
            return 1;
        if (typeof v === 'boolean')
            return 2;
        return 3; // XlError
    };
    const ra = rank(a);
    const rb = rank(b);
    if (ra !== rb)
        return ra - rb;
    if (ra === 4)
        return 0;
    if (typeof a === 'number' && typeof b === 'number')
        return a - b;
    if (typeof a === 'boolean' && typeof b === 'boolean')
        return (a ? 1 : 0) - (b ? 1 : 0);
    const sa = a instanceof XlError ? a.code : String(a);
    const sb = b instanceof XlError ? b.code : String(b);
    return sa < sb ? -1 : sa > sb ? 1 : 0;
}
/**
 * 値の集計。
 *
 * - `count`: 空セル (null / 空文字列) 以外を数える。エラーも 1 件として数える。
 * - `counta`: null 以外を数える (空文字列も 1 件。Excel の COUNTA に合わせる)。
 * - `sum` / `average` / `min` / `max` / `stdev` / `var`: 数値のみを対象にする。
 *   エラー値が含まれていれば最初のエラーを返す (Excel の伝播に合わせる)。
 *   数値が無い場合、sum は 0、average は #DIV/0!、min/max は null。
 *   stdev / var は標本 (n-1) で、2 件未満は #DIV/0!。
 */
function aggregate(values, fn) {
    if (fn === 'count' || fn === 'counta') {
        let count = 0;
        for (const v of values) {
            if (v === null)
                continue;
            if (fn === 'count' && v === '')
                continue;
            count++;
        }
        return count;
    }
    for (const v of values)
        if (v instanceof XlError)
            return v;
    const nums = [];
    for (const v of values)
        if (typeof v === 'number')
            nums.push(v);
    switch (fn) {
        case 'sum': {
            let total = 0;
            for (const n of nums)
                total += n;
            return total;
        }
        case 'average': {
            if (nums.length === 0)
                return new XlError('#DIV/0!');
            let total = 0;
            for (const n of nums)
                total += n;
            return total / nums.length;
        }
        case 'min': {
            if (nums.length === 0)
                return null;
            let m = nums[0];
            for (const n of nums)
                if (n < m)
                    m = n;
            return m;
        }
        case 'max': {
            if (nums.length === 0)
                return null;
            let m = nums[0];
            for (const n of nums)
                if (n > m)
                    m = n;
            return m;
        }
        case 'var': {
            if (nums.length < 2)
                return new XlError('#DIV/0!');
            let mean = 0;
            for (const n of nums)
                mean += n;
            mean /= nums.length;
            let ss = 0;
            for (const n of nums)
                ss += (n - mean) * (n - mean);
            return ss / (nums.length - 1);
        }
        case 'stdev': {
            const variance = aggregate(values, 'var');
            return typeof variance === 'number' ? Math.sqrt(variance) : variance;
        }
    }
}
// ---------------------------------------------------------------------------
// computePivot
// ---------------------------------------------------------------------------
/**
 * ピボット集計を実行する。
 *
 * `data[0]` はフィールド名の行、`data[1..]` がデータ行。
 * 行フィールドの値の組 (階層) × 列フィールドの値の組ごとに、
 * 値フィールドを集計する。行・列の並び順はデータ中の初出順。
 *
 * `header` は `[行フィールド名..., 列見出し...]`、
 * 各 `rows` 要素は `[行フィールド値..., 集計値...]` で、
 * 列見出しと集計値は「列グループ × 値フィールド」の順に対応する。
 */
export function computePivot(data, def, options = {}) {
    const rowFields = def.fields.filter((f) => f.area === 'row');
    const columnFields = def.fields.filter((f) => f.area === 'column');
    const dataFields = def.fields.filter((f) => f.area === 'data');
    const pageFields = def.fields.filter((f) => f.area === 'page');
    const pageSelections = options.pageSelections ?? {};
    const pageFilters = pageFields
        .filter((f) => Object.prototype.hasOwnProperty.call(pageSelections, f.name))
        .map((f) => ({ field: f, selected: pageSelections[f.name] ?? null }));
    const rowIndex = new Map();
    const columnIndex = new Map();
    const rowTuples = [];
    const columnTuples = [];
    // "行グループ:列グループ" -> 値フィールドごとの生値
    const buckets = new Map();
    function bucketKey(ri, ci) {
        return ri + ':' + ci;
    }
    function ensureBucket(ri, ci) {
        const key = bucketKey(ri, ci);
        let b = buckets.get(key);
        if (!b) {
            b = dataFields.map(() => []);
            buckets.set(key, b);
        }
        return b;
    }
    function bucketAt(ri, ci) {
        return buckets.get(bucketKey(ri, ci)) ?? dataFields.map(() => []);
    }
    function groupIndex(map, tuples, tuple) {
        const key = tupleKey(tuple);
        let idx = map.get(key);
        if (idx === undefined) {
            idx = tuples.length;
            map.set(key, idx);
            tuples.push(tuple);
        }
        return idx;
    }
    // 1 回の走査でグループと値を集める。
    for (let r = 1; r < data.length; r++) {
        const row = data[r];
        if (!row)
            continue;
        // page フィールドの選択値と一致しない行は集計対象から外す。
        let excluded = false;
        for (const { field, selected } of pageFilters) {
            if (keyOf(cellAt(row, field.sourceIndex)) !== keyOf(selected)) {
                excluded = true;
                break;
            }
        }
        if (excluded)
            continue;
        const rowTuple = rowFields.map((f) => cellAt(row, f.sourceIndex));
        const columnTuple = columnFields.map((f) => cellAt(row, f.sourceIndex));
        const ri = groupIndex(rowIndex, rowTuples, rowTuple);
        const ci = groupIndex(columnIndex, columnTuples, columnTuple);
        const bucket = ensureBucket(ri, ci);
        for (let di = 0; di < dataFields.length; di++) {
            bucket[di].push(cellAt(row, dataFields[di].sourceIndex));
        }
    }
    // フィールドが無い場合は空タプル 1 組を用意し、見出しだけは常に出す。
    if (columnFields.length === 0 && columnTuples.length === 0)
        columnTuples.push([]);
    if (rowFields.length === 0 && rowTuples.length === 0)
        rowTuples.push([]);
    /** フィールドの labelFilter / showAll を満たすタプルか。 */
    function tupleVisible(fields, tuple) {
        for (let i = 0; i < fields.length; i++) {
            const field = fields[i];
            const value = tuple[i] ?? null;
            if (field.showAll === false && (value === null || value === ''))
                return false;
            if (field.labelFilter !== undefined && field.labelFilter !== '') {
                const needle = field.labelFilter.toLowerCase();
                if (!toText(value).toLowerCase().includes(needle))
                    return false;
            }
        }
        return true;
    }
    /** フィールドの sort を優先順に適用したインデックス列。 */
    function orderedIndices(count, tuples, fields) {
        const indices = Array.from({ length: count }, (_, i) => i);
        const sortFields = fields
            .map((field, i) => ({ field, i }))
            .filter((x) => x.field.sort !== undefined);
        if (sortFields.length === 0)
            return indices;
        indices.sort((a, b) => {
            const ta = tuples[a] ?? [];
            const tb = tuples[b] ?? [];
            for (const { field, i } of sortFields) {
                const va = ta[i] ?? null;
                const vb = tb[i] ?? null;
                // 空の項目は昇順・降順どちらでも最後に置く。
                const aEmpty = va === null || va === '';
                const bEmpty = vb === null || vb === '';
                if (aEmpty !== bEmpty)
                    return aEmpty ? 1 : -1;
                const c = compareValues(va, vb);
                if (c !== 0)
                    return field.sort === 'desc' ? -c : c;
            }
            return a - b;
        });
        return indices;
    }
    const activeRows = orderedIndices(rowTuples.length, rowTuples, rowFields)
        .filter((ri) => tupleVisible(rowFields, rowTuples[ri] ?? []));
    const activeColumns = orderedIndices(columnTuples.length, columnTuples, columnFields)
        .filter((ci) => tupleVisible(columnFields, columnTuples[ci] ?? []));
    const wantGrand = options.grandTotals === true;
    const addTotalColumn = wantGrand && columnFields.length > 0;
    const addTotalRow = wantGrand && rowFields.length > 0;
    /** ri/ci に null を渡すと、その軸 (フィルタ後の項目) 全体を合算した生値を返す。 */
    function valuesFor(ri, ci, di) {
        if (ri !== null && ci !== null)
            return bucketAt(ri, ci)[di] ?? [];
        const out = [];
        const rs = ri === null ? activeRows : [ri];
        const cs = ci === null ? activeColumns : [ci];
        for (const r of rs) {
            for (const c of cs)
                out.push(...(bucketAt(r, c)[di] ?? []));
        }
        return out;
    }
    function columnLabel(tuple, isTotal, df) {
        if (columnFields.length === 0 && !isTotal)
            return df.name;
        const base = isTotal ? 'Total' : tuple.map((v) => toText(v)).join(' / ');
        if (dataFields.length > 1)
            return base ? `${base} ${df.name}` : df.name;
        return base;
    }
    const header = rowFields.map((f) => f.name);
    for (const ci of activeColumns) {
        const tuple = columnTuples[ci] ?? [];
        for (const df of dataFields)
            header.push(columnLabel(tuple, false, df));
    }
    if (addTotalColumn) {
        for (const df of dataFields)
            header.push(columnLabel([], true, df));
    }
    const rows = [];
    for (const ri of activeRows) {
        const tuple = rowTuples[ri] ?? [];
        const cells = [];
        for (const ci of activeColumns) {
            for (let di = 0; di < dataFields.length; di++) {
                const df = dataFields[di];
                cells.push(aggregate(valuesFor(ri, ci, di), df.function ?? 'sum'));
            }
        }
        if (addTotalColumn) {
            for (let di = 0; di < dataFields.length; di++) {
                const df = dataFields[di];
                cells.push(aggregate(valuesFor(ri, null, di), df.function ?? 'sum'));
            }
        }
        rows.push([...tuple, ...cells]);
    }
    if (addTotalRow) {
        const cells = [];
        for (const ci of activeColumns) {
            for (let di = 0; di < dataFields.length; di++) {
                const df = dataFields[di];
                cells.push(aggregate(valuesFor(null, ci, di), df.function ?? 'sum'));
            }
        }
        if (addTotalColumn) {
            for (let di = 0; di < dataFields.length; di++) {
                const df = dataFields[di];
                cells.push(aggregate(valuesFor(null, null, di), df.function ?? 'sum'));
            }
        }
        const label = rowFields.map((_, i) => (i === 0 ? 'Total' : null));
        rows.push([...label, ...cells]);
    }
    return { header, rows };
}
// ---------------------------------------------------------------------------
// parsePivotTable
// ---------------------------------------------------------------------------
function localName(name) {
    const i = name.indexOf(':');
    return i >= 0 ? name.slice(i + 1) : name;
}
function childElements(el, name) {
    const out = [];
    for (const c of el.children) {
        if (typeof c === 'string')
            continue;
        if (name === undefined || localName(c.name) === name)
            out.push(c);
    }
    return out;
}
function collectElements(el, name) {
    const out = [];
    const walk = (node) => {
        for (const c of node.children) {
            if (typeof c === 'string')
                continue;
            if (localName(c.name) === name)
                out.push(c);
            walk(c);
        }
    };
    walk(el);
    return out;
}
function axisArea(axis) {
    switch (axis) {
        case 'axisRow':
            return 'row';
        case 'axisCol':
            return 'column';
        case 'axisPage':
            return 'page';
        default:
            return undefined;
    }
}
function aggregateFromSubtotal(subtotal) {
    switch ((subtotal ?? 'sum').toLowerCase()) {
        case 'count':
        case 'countnums':
            return 'count';
        case 'counta':
            return 'counta';
        case 'average':
            return 'average';
        case 'min':
            return 'min';
        case 'max':
            return 'max';
        case 'stddev':
        case 'stdev':
            return 'stdev';
        case 'var':
            return 'var';
        default:
            return 'sum';
    }
}
/**
 * xl/pivotTables/pivotTableN.xml を best-effort で読む。
 *
 * 読み取る要素:
 * - `<pivotTableDefinition>` (ルート、または子孫)
 * - `<pivotFields><pivotField axis="axisRow|axisCol|axisPage" name="...">`
 * - `<rowFields><field x="..."/>` / `<colFields>` / `<pageFields><pageField fld="..."/>`
 * - `<dataFields><dataField name="..." subtotal="sum" fld="..." baseField="..."/>`
 *
 * `baseField` / `baseItem` (値の表示方法) は PivotField に対応先が無いため無視する。
 * XML が壊れている、またはピボット定義が無ければ undefined。
 */
export function parsePivotTable(xml) {
    let root;
    try {
        root = parseXml(xml);
    }
    catch {
        return undefined;
    }
    const defs = localName(root.name) === 'pivotTableDefinition'
        ? [root]
        : collectElements(root, 'pivotTableDefinition');
    const def = defs[0];
    if (!def)
        return undefined;
    /** pivotField の sortType 属性 -> 並び順。manual などは undefined。 */
    function sortFromXml(sortType) {
        switch ((sortType ?? '').toLowerCase()) {
            case 'ascending':
                return 'asc';
            case 'descending':
                return 'desc';
            default:
                return undefined;
        }
    }
    const entries = [];
    const pivotFieldsEl = childElements(def, 'pivotFields')[0];
    if (pivotFieldsEl) {
        const pfs = childElements(pivotFieldsEl, 'pivotField');
        for (let i = 0; i < pfs.length; i++) {
            const pf = pfs[i];
            const entry = {
                index: i,
                name: pf.attrs['name'],
                axis: pf.attrs['axis'],
                isDataPlaceholder: pf.attrs['dataField'] === '1',
            };
            const sort = sortFromXml(pf.attrs['sortType']);
            if (sort !== undefined)
                entry.sort = sort;
            // showAll と multipleItemSelectionAllowed は「全項目を表示」の意味で扱う。
            if (pf.attrs['showAll'] === '1' || pf.attrs['multipleItemSelectionAllowed'] === '1') {
                entry.showAll = true;
            }
            entries.push(entry);
        }
    }
    function fieldOrder(container, child, attr) {
        const el = childElements(def, container)[0];
        if (!el)
            return [];
        const out = [];
        for (const f of childElements(el, child)) {
            const raw = f.attrs[attr];
            if (raw === undefined)
                continue;
            const n = Number(raw);
            if (Number.isInteger(n) && n >= 0)
                out.push(n);
        }
        return out;
    }
    const rowOrder = fieldOrder('rowFields', 'field', 'x');
    const colOrder = fieldOrder('colFields', 'field', 'x');
    const pageOrder = fieldOrder('pageFields', 'pageField', 'fld');
    // ソースフィールド番号 -> 名前/配置/並び順など
    const byIndex = new Map();
    for (const e of entries) {
        if (e.isDataPlaceholder)
            continue;
        const info = {
            name: e.name ?? `Field${e.index}`,
            area: axisArea(e.axis) ?? 'hidden',
        };
        if (e.sort !== undefined)
            info.sort = e.sort;
        if (e.showAll !== undefined)
            info.showAll = e.showAll;
        byIndex.set(e.index, info);
    }
    function applyOrder(order, area) {
        for (const idx of order) {
            const cur = byIndex.get(idx);
            if (cur)
                cur.area = area;
            else
                byIndex.set(idx, { name: `Field${idx}`, area });
        }
    }
    applyOrder(rowOrder, 'row');
    applyOrder(colOrder, 'column');
    applyOrder(pageOrder, 'page');
    const dataFields = [];
    const dataFieldsEl = childElements(def, 'dataFields')[0];
    if (dataFieldsEl) {
        for (const df of childElements(dataFieldsEl, 'dataField')) {
            const rawFld = df.attrs['fld'];
            const fld = rawFld === undefined ? dataFields.length : Number(rawFld);
            if (!Number.isInteger(fld) || fld < 0)
                continue;
            dataFields.push({
                sourceIndex: fld,
                name: df.attrs['name'] ?? `Field${fld}`,
                area: 'data',
                function: aggregateFromSubtotal(df.attrs['subtotal']),
            });
        }
    }
    const fields = [];
    function pushField(idx, entry, area) {
        const field = { sourceIndex: idx, name: entry.name, area };
        if (entry.sort !== undefined)
            field.sort = entry.sort;
        if (entry.showAll !== undefined)
            field.showAll = entry.showAll;
        fields.push(field);
    }
    function pushArea(area, order) {
        const seen = new Set();
        for (const idx of order) {
            const entry = byIndex.get(idx);
            if (!entry || entry.area !== area || seen.has(idx))
                continue;
            seen.add(idx);
            pushField(idx, entry, area);
        }
        for (const [idx, entry] of byIndex) {
            if (entry.area !== area || seen.has(idx))
                continue;
            seen.add(idx);
            pushField(idx, entry, area);
        }
    }
    pushArea('row', rowOrder);
    pushArea('column', colOrder);
    pushArea('page', pageOrder);
    fields.push(...dataFields);
    pushArea('hidden', []);
    if (fields.length === 0)
        return undefined;
    return { fields };
}
