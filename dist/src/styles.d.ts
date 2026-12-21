/**
 * xl/styles.xml のセルスタイルリーダー。
 *
 * - cellXfs の xf 順序をスタイル ID として扱う
 * - numFmtId はカスタム書式 (numFmts) を優先し、無ければ組み込み書式に解決する
 * - font / fill は ID で参照されるため、それぞれの配列を先に読む
 *
 * 外部依存なし (XML 解析は xlsx.ts の parseXml を利用)。
 */
export interface CellStyle {
    numFmtId: number;
    formatCode: string;
    fontId: number;
    fillId: number;
    borderId: number;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    fontSize: number;
    fontName: string;
    fontColor: string | null;
    fillColor: string | null;
    horizontal: string | null;
    vertical: string | null;
    wrapText: boolean;
    borderTop: string | null;
    borderBottom: string | null;
    borderLeft: string | null;
    borderRight: string | null;
}
/**
 * xl/styles.xml を解析してセルスタイルを返す。
 *
 * @param stylesXml styles.xml の文字列全体
 * @returns `styles` は cellXfs の順序に対応する配列、`byId` はスタイル ID 引き当て関数
 */
export declare function parseStyles(stylesXml: string): {
    styles: CellStyle[];
    byId: (s: number) => CellStyle | undefined;
};
/**
 * <c> 要素の属性からスタイル ID (`s`) を取り出す。無ければ 0。
 */
export declare function cellStyleId(cellAttrs: Record<string, string>): number;
