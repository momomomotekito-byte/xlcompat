/**
 * シート (セルの集合) と参照ユーティリティ。
 */
import type { ExcelValue } from './value.ts';
import type { CellComment, ConditionalFormatRule, DataValidationDef, Hyperlink, ProtectionDef } from './sheet-extras-writer.ts';
/**
 * セル単位のフォント情報。
 * color は "RRGGBB" (6 桁 HEX、# は付けない)。
 */
export interface CellFont {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    size?: number;
    name?: string;
    color?: string;
}
/** セル単位の塗りつぶし情報。color は "RRGGBB" (6 桁 HEX)。 */
export interface CellFill {
    color: string;
}
/** セル単位の配置情報。vertical の 'middle' は OOXML の 'center' に対応する。 */
export interface CellAlignment {
    horizontal?: 'left' | 'center' | 'right';
    vertical?: 'top' | 'middle' | 'bottom';
    wrapText?: boolean;
}
/**
 * セル単位の罫線情報。
 * 各辺は "thin:FF0000" 形式 (style:色 RRGGBB)。色を省略して "thin" だけでもよい。
 */
export interface CellBorder {
    top?: string;
    bottom?: string;
    left?: string;
    right?: string;
}
/**
 * リッチテキスト (セル内の部分書式) の 1 区間。
 * color は "RRGGBB" (6 桁 HEX、# 省略可)、size はポイント数。
 */
export interface RichTextRun {
    text: string;
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    size?: number;
    font?: string;
    color?: string;
}
/** シートのページ設定。指定した項目だけが保持・書き出しされる。 */
export interface PageSetup {
    orientation?: 'portrait' | 'landscape';
    /** OOXML の用紙サイズ番号 (例: 9 = A4)。 */
    paperSize?: number;
    /** 横方向のページ数に収める (1 = 1 ページ幅)。 */
    fitToWidth?: number;
    /** 印刷範囲 ("A1:C10" 形式)。 */
    printArea?: string;
}
/** "$A$1" → "A1"、小文字 → 大文字 */
export declare function normalizeRef(ref: string): string;
/** "A1" → { col: 0, row: 0 } */
export declare function parseRef(ref: string): {
    col: number;
    row: number;
};
/** { col: 0, row: 0 } → "A1" */
export declare function formatRef(col: number, row: number): string;
export declare class Sheet {
    readonly name: string;
    private readonly cells;
    private readonly formulas;
    private readonly formats;
    private readonly fonts;
    private readonly fills;
    private readonly alignments;
    private readonly borders;
    private readonly columnWidths;
    private readonly rowHeights;
    private readonly merged;
    private readonly commentList;
    private readonly hyperlinkList;
    private readonly conditionalFormatList;
    private readonly dataValidationList;
    private protectionDef;
    private tabColorValue;
    private hiddenValue;
    private freezePanesValue;
    private pageSetupValue;
    private readonly richTexts;
    private readonly hiddenRows;
    private readonly hiddenColumns;
    private readonly rowOutlineLevels;
    private autoFilterValue;
    constructor(name?: string);
    set(ref: string, value: ExcelValue): void;
    /** セルの数式 (=SUM(A1:A2) 形式) を登録する。 */
    setFormula(ref: string, formula: string): void;
    getFormula(ref: string): string | undefined;
    formulaEntries(): [string, string][];
    /** セルの数値書式コード (例: "#,##0.00") を登録する。 */
    setFormat(ref: string, formatCode: string): void;
    getFormat(ref: string): string | undefined;
    formatEntries(): [string, string][];
    /** セルのフォント (太字・斜体・下線・サイズ・名前・色) を登録する。 */
    setFont(ref: string, font: CellFont): void;
    getFont(ref: string): CellFont | undefined;
    fontEntries(): [string, CellFont][];
    /** セル内の部分書式 (リッチテキスト) を設定する。 */
    setRichText(ref: string, runs: RichTextRun[]): void;
    /** 設定済みのリッチテキスト (コピー)。未設定なら undefined。 */
    getRichText(ref: string): RichTextRun[] | undefined;
    richTextEntries(): [string, RichTextRun[]][];
    /** セルの塗りつぶし色 (RRGGBB) を登録する。 */
    setFill(ref: string, fill: CellFill): void;
    getFill(ref: string): CellFill | undefined;
    fillEntries(): [string, CellFill][];
    /** セルの配置 (左右揃え・上下揃え・折り返し) を登録する。 */
    setAlignment(ref: string, alignment: CellAlignment): void;
    getAlignment(ref: string): CellAlignment | undefined;
    alignmentEntries(): [string, CellAlignment][];
    /** セルの罫線を登録する。各辺は "thin:FF0000" 形式。 */
    setBorder(ref: string, border: CellBorder): void;
    getBorder(ref: string): CellBorder | undefined;
    borderEntries(): [string, CellBorder][];
    /** 列幅を設定する (col は 0 始まり)。 */
    setColumnWidth(col: number, width: number): void;
    getColumnWidth(col: number): number | undefined;
    columnWidthEntries(): [number, number][];
    /** 列を非表示にする (col は 0 始まり)。 */
    setColumnHidden(col: number, hidden: boolean): void;
    /** 列が非表示かどうか。 */
    isColumnHidden(col: number): boolean;
    /** 非表示列の一覧 (昇順)。 */
    hiddenColumnEntries(): number[];
    /**
     * 各列の最大文字列長から列幅を自動調整する。
     * 幅は「最大長 + 2」を [min, max] に丸めた値 (既定 min=8, max=255)。
     */
    autofitColumns(options?: {
        min?: number;
        max?: number;
    }): void;
    /** 行の高さを設定する (row は 0 始まり)。 */
    setRowHeight(row: number, height: number): void;
    getRowHeight(row: number): number | undefined;
    rowHeightEntries(): [number, number][];
    /** 行を非表示にする (row は 0 始まり)。 */
    setRowHidden(row: number, hidden: boolean): void;
    /** 行が非表示かどうか。 */
    isRowHidden(row: number): boolean;
    /** 非表示行の一覧 (昇順)。 */
    hiddenRowEntries(): number[];
    /** 行のアウトライン (グループ) レベルを設定する。0 で解除。 */
    setRowOutlineLevel(row: number, level: number): void;
    /** 行のアウトライン (グループ) レベル。未設定なら 0。 */
    getRowOutlineLevel(row: number): number;
    /** アウトラインレベルを持つ行 (level 降順でない昇順の [row, level])。 */
    rowOutlineEntries(): [number, number][];
    /** 結合セル範囲 ("A1:B2") を追加する。 */
    addMergedRange(from: string, to: string): void;
    /** 追加済みの結合セル範囲 ("A1:B2" 形式、コピー)。 */
    get mergedRanges(): string[];
    cellEntries(): [string, ExcelValue][];
    get(ref: string): ExcelValue;
    /** 矩形範囲を 2 次元配列で返す (行優先) */
    /** セルコメントを追加する。 */
    addComment(comment: CellComment): void;
    /** 追加済みのコメント (コピー)。 */
    get comments(): CellComment[];
    /** ハイパーリンクを追加する。 */
    addHyperlink(link: Hyperlink): void;
    /** 追加済みのハイパーリンク (コピー)。 */
    get hyperlinks(): Hyperlink[];
    /** 条件付き書式の規則を追加する。 */
    addConditionalFormat(rule: ConditionalFormatRule): void;
    /** 追加済みの条件付き書式 (コピー)。 */
    get conditionalFormats(): ConditionalFormatRule[];
    /** データ検証の定義を追加する。 */
    addDataValidation(def: DataValidationDef): void;
    /** 追加済みのデータ検証 (コピー)。 */
    get dataValidations(): DataValidationDef[];
    /** シート保護を設定する。 */
    setProtection(def: ProtectionDef): void;
    /** 設定済みのシート保護 (コピー)。未設定なら undefined。 */
    get protection(): ProtectionDef | undefined;
    /** タブの色 (RRGGBB、# 省略可) を設定する。 */
    setTabColor(color: string): void;
    /** タブの色 (RRGGBB)。未設定なら undefined。 */
    getTabColor(): string | undefined;
    /** シートを非表示にする (workbook.xml の state="hidden")。 */
    setHidden(hidden: boolean): void;
    /** シートが非表示かどうか。 */
    isHidden(): boolean;
    /**
     * ウィンドウ枠の固定位置を設定する ("B2" = A 列と 1 行を固定)。
     * 不正な参照は例外。
     */
    setFreezePanes(ref: string): void;
    /** 固定位置 ("B2" 形式)。未設定なら undefined。 */
    getFreezePanes(): string | undefined;
    /** ページ設定を設定する。既存の指定項目はマージされる。 */
    setPageSetup(setup: PageSetup): void;
    /** 現在のページ設定 (コピー)。 */
    getPageSetup(): PageSetup;
    /** オートフィルタの範囲 ("A1:C3") を設定する。undefined で解除。 */
    setAutoFilter(range: string | undefined): void;
    /** オートフィルタの範囲 ("A1:C3")。未設定なら undefined。 */
    getAutoFilter(): string | undefined;
    /**
     * 範囲の行を 1 列で並べ替える。
     * sortColumn は範囲内の 0 始まり列。空セルは常に最後に置く。
     */
    sortRange(range: string, sortColumn: number, order: 'asc' | 'desc'): void;
    getRange(from: string, to: string): ExcelValue[][];
}
