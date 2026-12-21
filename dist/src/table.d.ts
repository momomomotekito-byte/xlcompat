/**
 * Excel のテーブル (ListObject) 定義。
 *
 * テーブルはシート上の矩形範囲を名前付きで表す。`ref` はヘッダー行・
 * データ行・集計行を含む全体の範囲 (例: "A1:C5")。
 */
export interface TableDefinition {
    /** テーブル名 (数式から参照する名前)。英数字と _ のみ、先頭は英字。 */
    name: string;
    /** 表示名。通常は name と同じ。 */
    displayName: string;
    /** 全体範囲 (例: "A1:C5")。 */
    ref: string;
    /** ヘッダー行数 (通常 1)。 */
    headerRowCount: number;
    /** 集計行数 (通常 0)。 */
    totalsRowCount: number;
    /** 列名 (左から順)。 */
    columns: string[];
    /** テーブルが置かれたシート名。 */
    sheet: string;
}
/** Excel のテーブル名として有効か (英字で始まり、英数字と _ のみ)。 */
export declare function isValidTableName(name: string): boolean;
/**
 * 構造化参照 (`Table1[Amount]` の `Amount` 部分) を、シート上の実際の
 * セル範囲へ解決する。未対応・不正な参照は undefined。
 */
export declare function resolveTableSelection(def: TableDefinition, selector: string): {
    from: string;
    to: string;
} | undefined;
