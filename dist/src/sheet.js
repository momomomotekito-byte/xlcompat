/**
 * シート (セルの集合) と参照ユーティリティ。
 */
/** "$A$1" → "A1"、小文字 → 大文字 */
export function normalizeRef(ref) {
    // 高速パス: $ も小文字も含まなければそのまま返す (参照解決のホットパス)
    let needsWork = false;
    for (let i = 0; i < ref.length; i++) {
        const c = ref.charCodeAt(i);
        if (c === 36 /* $ */ || (c >= 97 && c <= 122) /* a-z */) {
            needsWork = true;
            break;
        }
    }
    if (!needsWork)
        return ref;
    return ref.replace(/\$/g, '').toUpperCase();
}
/** "A1" → { col: 0, row: 0 } */
export function parseRef(ref) {
    const m = /^([A-Z]+)([0-9]+)$/.exec(normalizeRef(ref));
    if (!m)
        throw new Error(`Invalid cell reference: ${ref}`);
    let col = 0;
    for (const ch of m[1])
        col = col * 26 + (ch.charCodeAt(0) - 64);
    const row = Number(m[2]);
    // Excel の行・列は 1 始まり (A0 や 0 行目は存在しない)
    if (row < 1)
        throw new Error(`Invalid cell reference: ${ref}`);
    return { col: col - 1, row: row - 1 };
}
/** { col: 0, row: 0 } → "A1" */
export function formatRef(col, row) {
    let n = col + 1;
    let letters = '';
    while (n > 0) {
        const rem = (n - 1) % 26;
        letters = String.fromCharCode(65 + rem) + letters;
        n = Math.floor((n - 1) / 26);
    }
    return `${letters}${row + 1}`;
}
/** "Sheet1!$A$1:$C$10" -> "A1:C10" (シート名と $ を落とし大文字化)。 */
function normalizePrintArea(value) {
    const bang = value.lastIndexOf('!');
    const range = bang >= 0 ? value.slice(bang + 1) : value;
    return range.replace(/\$/g, '').toUpperCase();
}
/** "A1:C3" (単一セル "A1" も可) を 0 始まりの矩形に変換する。 */
function parseRange(range) {
    const parts = normalizeRef(range).split(':');
    const a = parseRef(parts[0]);
    const b = parts.length > 1 ? parseRef(parts[1]) : a;
    return {
        r0: Math.min(a.row, b.row),
        r1: Math.max(a.row, b.row),
        c0: Math.min(a.col, b.col),
        c1: Math.max(a.col, b.col),
    };
}
/** 並べ替え用の値比較。数値 -> 真偽値 -> 文字列 -> その他の順。 */
function compareCellValues(a, b) {
    const rank = (v) => {
        if (typeof v === 'number')
            return 0;
        if (typeof v === 'boolean')
            return 1;
        if (typeof v === 'string')
            return 2;
        return 3;
    };
    const ra = rank(a);
    const rb = rank(b);
    if (ra !== rb)
        return ra - rb;
    if (typeof a === 'number' && typeof b === 'number')
        return a - b;
    if (typeof a === 'boolean' && typeof b === 'boolean')
        return Number(a) - Number(b);
    const sa = String(a);
    const sb = String(b);
    return sa < sb ? -1 : sa > sb ? 1 : 0;
}
export class Sheet {
    name;
    cells = new Map();
    formulas = new Map();
    formats = new Map();
    fonts = new Map();
    fills = new Map();
    alignments = new Map();
    borders = new Map();
    columnWidths = new Map();
    rowHeights = new Map();
    merged = [];
    commentList = [];
    hyperlinkList = [];
    conditionalFormatList = [];
    dataValidationList = [];
    protectionDef;
    tabColorValue;
    hiddenValue = false;
    freezePanesValue;
    pageSetupValue = {};
    richTexts = new Map();
    hiddenRows = new Set();
    hiddenColumns = new Set();
    rowOutlineLevels = new Map();
    autoFilterValue;
    constructor(name = 'Sheet1') {
        this.name = name;
    }
    set(ref, value) {
        this.cells.set(normalizeRef(ref), value);
    }
    /** セルの数式 (=SUM(A1:A2) 形式) を登録する。 */
    setFormula(ref, formula) {
        this.formulas.set(normalizeRef(ref), formula);
    }
    getFormula(ref) {
        return this.formulas.get(normalizeRef(ref));
    }
    formulaEntries() {
        return [...this.formulas.entries()];
    }
    /** セルの数値書式コード (例: "#,##0.00") を登録する。 */
    setFormat(ref, formatCode) {
        this.formats.set(normalizeRef(ref), formatCode);
    }
    getFormat(ref) {
        return this.formats.get(normalizeRef(ref));
    }
    formatEntries() {
        return [...this.formats.entries()];
    }
    /** セルのフォント (太字・斜体・下線・サイズ・名前・色) を登録する。 */
    setFont(ref, font) {
        this.fonts.set(normalizeRef(ref), { ...font });
    }
    getFont(ref) {
        const font = this.fonts.get(normalizeRef(ref));
        return font === undefined ? undefined : { ...font };
    }
    fontEntries() {
        return [...this.fonts.entries()].map(([ref, font]) => [ref, { ...font }]);
    }
    /** セル内の部分書式 (リッチテキスト) を設定する。 */
    setRichText(ref, runs) {
        this.richTexts.set(normalizeRef(ref), runs.map((run) => ({ ...run })));
    }
    /** 設定済みのリッチテキスト (コピー)。未設定なら undefined。 */
    getRichText(ref) {
        const runs = this.richTexts.get(normalizeRef(ref));
        return runs === undefined ? undefined : runs.map((run) => ({ ...run }));
    }
    richTextEntries() {
        return [...this.richTexts.entries()].map(([ref, runs]) => [
            ref,
            runs.map((run) => ({ ...run })),
        ]);
    }
    /** セルの塗りつぶし色 (RRGGBB) を登録する。 */
    setFill(ref, fill) {
        this.fills.set(normalizeRef(ref), { ...fill });
    }
    getFill(ref) {
        const fill = this.fills.get(normalizeRef(ref));
        return fill === undefined ? undefined : { ...fill };
    }
    fillEntries() {
        return [...this.fills.entries()].map(([ref, fill]) => [ref, { ...fill }]);
    }
    /** セルの配置 (左右揃え・上下揃え・折り返し) を登録する。 */
    setAlignment(ref, alignment) {
        this.alignments.set(normalizeRef(ref), { ...alignment });
    }
    getAlignment(ref) {
        const alignment = this.alignments.get(normalizeRef(ref));
        return alignment === undefined ? undefined : { ...alignment };
    }
    alignmentEntries() {
        return [...this.alignments.entries()].map(([ref, alignment]) => [ref, { ...alignment }]);
    }
    /** セルの罫線を登録する。各辺は "thin:FF0000" 形式。 */
    setBorder(ref, border) {
        this.borders.set(normalizeRef(ref), { ...border });
    }
    getBorder(ref) {
        const border = this.borders.get(normalizeRef(ref));
        return border === undefined ? undefined : { ...border };
    }
    borderEntries() {
        return [...this.borders.entries()].map(([ref, border]) => [ref, { ...border }]);
    }
    /** 列幅を設定する (col は 0 始まり)。 */
    setColumnWidth(col, width) {
        this.columnWidths.set(col, width);
    }
    getColumnWidth(col) {
        return this.columnWidths.get(col);
    }
    columnWidthEntries() {
        return [...this.columnWidths.entries()];
    }
    /** 列を非表示にする (col は 0 始まり)。 */
    setColumnHidden(col, hidden) {
        if (hidden)
            this.hiddenColumns.add(col);
        else
            this.hiddenColumns.delete(col);
    }
    /** 列が非表示かどうか。 */
    isColumnHidden(col) {
        return this.hiddenColumns.has(col);
    }
    /** 非表示列の一覧 (昇順)。 */
    hiddenColumnEntries() {
        return [...this.hiddenColumns].sort((a, b) => a - b);
    }
    /**
     * 各列の最大文字列長から列幅を自動調整する。
     * 幅は「最大長 + 2」を [min, max] に丸めた値 (既定 min=8, max=255)。
     */
    autofitColumns(options = {}) {
        const min = options.min ?? 8;
        const max = options.max ?? 255;
        if (!Number.isFinite(min) || !Number.isFinite(max) || min < 0 || max < min) {
            throw new Error(`Invalid autofit range: min=${min}, max=${max}`);
        }
        const longest = new Map();
        const note = (col, text) => {
            const prev = longest.get(col) ?? 0;
            if (text.length > prev)
                longest.set(col, text.length);
        };
        for (const [ref, value] of this.cells) {
            if (value === null)
                continue;
            note(parseRef(ref).col, typeof value === 'string' ? value : String(value));
        }
        for (const [ref, runs] of this.richTexts) {
            note(parseRef(ref).col, runs.map((run) => run.text).join(''));
        }
        for (const [col, length] of longest) {
            this.setColumnWidth(col, Math.min(max, Math.max(min, length + 2)));
        }
    }
    /** 行の高さを設定する (row は 0 始まり)。 */
    setRowHeight(row, height) {
        this.rowHeights.set(row, height);
    }
    getRowHeight(row) {
        return this.rowHeights.get(row);
    }
    rowHeightEntries() {
        return [...this.rowHeights.entries()];
    }
    /** 行を非表示にする (row は 0 始まり)。 */
    setRowHidden(row, hidden) {
        if (hidden)
            this.hiddenRows.add(row);
        else
            this.hiddenRows.delete(row);
    }
    /** 行が非表示かどうか。 */
    isRowHidden(row) {
        return this.hiddenRows.has(row);
    }
    /** 非表示行の一覧 (昇順)。 */
    hiddenRowEntries() {
        return [...this.hiddenRows].sort((a, b) => a - b);
    }
    /** 行のアウトライン (グループ) レベルを設定する。0 で解除。 */
    setRowOutlineLevel(row, level) {
        if (!Number.isInteger(level) || level < 0 || level > 7) {
            throw new Error(`Invalid outline level: ${level}`);
        }
        if (level === 0)
            this.rowOutlineLevels.delete(row);
        else
            this.rowOutlineLevels.set(row, level);
    }
    /** 行のアウトライン (グループ) レベル。未設定なら 0。 */
    getRowOutlineLevel(row) {
        return this.rowOutlineLevels.get(row) ?? 0;
    }
    /** アウトラインレベルを持つ行 (level 降順でない昇順の [row, level])。 */
    rowOutlineEntries() {
        return [...this.rowOutlineLevels.entries()].sort((a, b) => a[0] - b[0]);
    }
    /** 結合セル範囲 ("A1:B2") を追加する。 */
    addMergedRange(from, to) {
        const range = `${normalizeRef(from)}:${normalizeRef(to)}`;
        if (!this.merged.includes(range))
            this.merged.push(range);
    }
    /** 追加済みの結合セル範囲 ("A1:B2" 形式、コピー)。 */
    get mergedRanges() {
        return [...this.merged];
    }
    cellEntries() {
        return [...this.cells.entries()];
    }
    get(ref) {
        const v = this.cells.get(normalizeRef(ref));
        return v === undefined ? null : v;
    }
    /** 矩形範囲を 2 次元配列で返す (行優先) */
    // -------------------------------------------------------------------------
    // 付加情報 (コメント・ハイパーリンク・条件付き書式・データ検証・保護)
    // -------------------------------------------------------------------------
    /** セルコメントを追加する。 */
    addComment(comment) {
        this.commentList.push({ ...comment });
    }
    /** 追加済みのコメント (コピー)。 */
    get comments() {
        return this.commentList.map((comment) => ({ ...comment }));
    }
    /** ハイパーリンクを追加する。 */
    addHyperlink(link) {
        this.hyperlinkList.push({ ...link });
    }
    /** 追加済みのハイパーリンク (コピー)。 */
    get hyperlinks() {
        return this.hyperlinkList.map((link) => ({ ...link }));
    }
    /** 条件付き書式の規則を追加する。 */
    addConditionalFormat(rule) {
        this.conditionalFormatList.push({ ...rule, formulas: [...rule.formulas] });
    }
    /** 追加済みの条件付き書式 (コピー)。 */
    get conditionalFormats() {
        return this.conditionalFormatList.map((rule) => ({ ...rule, formulas: [...rule.formulas] }));
    }
    /** データ検証の定義を追加する。 */
    addDataValidation(def) {
        this.dataValidationList.push({ ...def });
    }
    /** 追加済みのデータ検証 (コピー)。 */
    get dataValidations() {
        return this.dataValidationList.map((def) => ({ ...def }));
    }
    /** シート保護を設定する。 */
    setProtection(def) {
        this.protectionDef = { ...def };
    }
    /** 設定済みのシート保護 (コピー)。未設定なら undefined。 */
    get protection() {
        return this.protectionDef === undefined ? undefined : { ...this.protectionDef };
    }
    /** タブの色 (RRGGBB、# 省略可) を設定する。 */
    setTabColor(color) {
        const raw = color.replace(/^#/, '');
        if (!/^[0-9a-fA-F]{6}$/.test(raw))
            throw new Error(`Invalid tab color: ${color}`);
        this.tabColorValue = raw.toUpperCase();
    }
    /** タブの色 (RRGGBB)。未設定なら undefined。 */
    getTabColor() {
        return this.tabColorValue;
    }
    /** シートを非表示にする (workbook.xml の state="hidden")。 */
    setHidden(hidden) {
        this.hiddenValue = hidden;
    }
    /** シートが非表示かどうか。 */
    isHidden() {
        return this.hiddenValue;
    }
    /**
     * ウィンドウ枠の固定位置を設定する ("B2" = A 列と 1 行を固定)。
     * 不正な参照は例外。
     */
    setFreezePanes(ref) {
        parseRef(ref);
        this.freezePanesValue = normalizeRef(ref);
    }
    /** 固定位置 ("B2" 形式)。未設定なら undefined。 */
    getFreezePanes() {
        return this.freezePanesValue;
    }
    /** ページ設定を設定する。既存の指定項目はマージされる。 */
    setPageSetup(setup) {
        const next = { ...this.pageSetupValue };
        if (setup.orientation !== undefined) {
            if (setup.orientation !== 'portrait' && setup.orientation !== 'landscape') {
                throw new Error(`Invalid page orientation: ${String(setup.orientation)}`);
            }
            next.orientation = setup.orientation;
        }
        if (setup.paperSize !== undefined) {
            if (!Number.isInteger(setup.paperSize) || setup.paperSize <= 0) {
                throw new Error(`Invalid paper size: ${setup.paperSize}`);
            }
            next.paperSize = setup.paperSize;
        }
        if (setup.fitToWidth !== undefined) {
            if (!Number.isInteger(setup.fitToWidth) || setup.fitToWidth < 0) {
                throw new Error(`Invalid fitToWidth: ${setup.fitToWidth}`);
            }
            next.fitToWidth = setup.fitToWidth;
        }
        if (setup.printArea !== undefined) {
            next.printArea = normalizePrintArea(setup.printArea);
        }
        this.pageSetupValue = next;
    }
    /** 現在のページ設定 (コピー)。 */
    getPageSetup() {
        return { ...this.pageSetupValue };
    }
    /** オートフィルタの範囲 ("A1:C3") を設定する。undefined で解除。 */
    setAutoFilter(range) {
        if (range === undefined) {
            this.autoFilterValue = undefined;
            return;
        }
        const parsed = parseRange(range);
        this.autoFilterValue = `${formatRef(parsed.c0, parsed.r0)}:${formatRef(parsed.c1, parsed.r1)}`;
    }
    /** オートフィルタの範囲 ("A1:C3")。未設定なら undefined。 */
    getAutoFilter() {
        return this.autoFilterValue;
    }
    /**
     * 範囲の行を 1 列で並べ替える。
     * sortColumn は範囲内の 0 始まり列。空セルは常に最後に置く。
     */
    sortRange(range, sortColumn, order) {
        if (order !== 'asc' && order !== 'desc') {
            throw new Error(`Invalid sort order: ${String(order)}`);
        }
        const { r0, r1, c0, c1 } = parseRange(range);
        if (!Number.isInteger(sortColumn) || sortColumn < 0 || sortColumn > c1 - c0) {
            throw new Error(`Sort column out of range: ${sortColumn}`);
        }
        const read = (row, col) => {
            const ref = formatRef(col, row);
            return {
                value: this.cells.get(ref),
                formula: this.formulas.get(ref),
                format: this.formats.get(ref),
                font: this.fonts.get(ref),
                fill: this.fills.get(ref),
                alignment: this.alignments.get(ref),
                border: this.borders.get(ref),
                richText: this.richTexts.get(ref),
            };
        };
        const write = (row, col, snap) => {
            const ref = formatRef(col, row);
            const apply = (map, value) => {
                if (value === undefined)
                    map.delete(ref);
                else
                    map.set(ref, value);
            };
            apply(this.cells, snap.value);
            apply(this.formulas, snap.formula);
            apply(this.formats, snap.format);
            apply(this.fonts, snap.font);
            apply(this.fills, snap.fill);
            apply(this.alignments, snap.alignment);
            apply(this.borders, snap.border);
            apply(this.richTexts, snap.richText);
        };
        const rows = [];
        for (let row = r0; row <= r1; row++) {
            const cells = [];
            for (let col = c0; col <= c1; col++)
                cells.push(read(row, col));
            rows.push({ row, cells });
        }
        const keyOf = (entry) => {
            const value = entry.cells[sortColumn].value;
            return value === undefined ? null : value;
        };
        const isEmpty = (value) => value === null || value === undefined;
        rows.sort((a, b) => {
            const va = keyOf(a);
            const vb = keyOf(b);
            const ea = isEmpty(va);
            const eb = isEmpty(vb);
            if (ea || eb)
                return ea && eb ? 0 : ea ? 1 : -1;
            const cmp = compareCellValues(va, vb);
            return order === 'asc' ? cmp : -cmp;
        });
        rows.forEach((entry, i) => {
            const row = r0 + i;
            entry.cells.forEach((snap, j) => write(row, c0 + j, snap));
        });
    }
    getRange(from, to) {
        const a = parseRef(from);
        const b = parseRef(to);
        const r0 = Math.min(a.row, b.row);
        const r1 = Math.max(a.row, b.row);
        const c0 = Math.min(a.col, b.col);
        const c1 = Math.max(a.col, b.col);
        const out = [];
        for (let r = r0; r <= r1; r++) {
            const row = [];
            for (let c = c0; c <= c1; c++)
                row.push(this.get(formatRef(c, r)));
            out.push(row);
        }
        return out;
    }
}
