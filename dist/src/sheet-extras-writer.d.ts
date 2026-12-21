/**
 * シートの付加情報 (コメント・ハイパーリンク・条件付き書式・データ検証・保護)
 * の書き込み用 XML 生成。
 *
 * いずれも worksheet XML (または関連パーツ) に差し込む断片を文字列で返す。
 * データは引数で受け取り、Sheet などの既存クラスには依存しない。
 * 外部依存なし。
 */
export interface CellComment {
    ref: string;
    author: string;
    text: string;
}
export interface Hyperlink {
    ref: string;
    target: string;
    display?: string;
}
export interface ConditionalFormatRule {
    sqref: string;
    type: string;
    operator?: string;
    formulas: string[];
    priority: number;
    dxfId?: number;
}
export interface DataValidationDef {
    sqref: string;
    type: string;
    operator?: string;
    formula1?: string;
    formula2?: string;
    allowBlank?: boolean;
    error?: string;
    prompt?: string;
}
export interface ProtectionDef {
    sheet?: boolean;
    passwordHash?: string;
}
/**
 * コメントパーツを生成する。
 *
 * `legacyDrawingRelId` を渡すと、VML 描画への参照
 * (`<legacyDrawing r:id="..."/>`) を commentList の後ろに添える。
 * 通常はシート XML 側に書く要素だが、パッケージ単位でまとめたい呼び出し元の
 * ためにここでも生成できるようにしてある。
 */
export declare function renderCommentsXml(comments: CellComment[], legacyDrawingRelId?: string): string;
/**
 * シート XML に差し込む `<hyperlinks>` 断片を生成する。
 *
 * 外部リンクには出現順に rId1, rId2, ... を振る (内部リンクは消費しない)。
 * 内部リンクは `location` 属性で表す。
 */
export declare function renderHyperlinksXml(links: Hyperlink[]): string;
/**
 * ハイパーリンク用の rels 断片 (`<Relationship>` 要素の連結) を生成する。
 *
 * 既存の `<Relationships>` 要素の中にそのまま差し込めるよう、ラッパーは付けない。
 * 外部リンクのみを対象とし、rId は renderHyperlinksXml と同じ規則で振る。
 */
export declare function renderHyperlinksRels(links: Hyperlink[]): string;
/** sqref ごとにまとめた `<conditionalFormatting>` 断片を生成する。 */
export declare function renderConditionalFormattingXml(rules: ConditionalFormatRule[]): string;
/** `<dataValidations>` 断片を生成する。 */
export declare function renderDataValidationsXml(defs: DataValidationDef[]): string;
/** `<sheetProtection>` 断片を生成する。保護もパスワードも無ければ空文字列。 */
export declare function renderSheetProtectionXml(def: ProtectionDef): string;
