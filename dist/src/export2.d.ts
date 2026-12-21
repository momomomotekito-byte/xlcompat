/**
 * 追加のエクスポート形式。
 *
 * - toMarkdown:       シートを Markdown の見出し + テーブルにする
 * - toTsv:            シートをタブ区切りテキストにする
 * - toSpreadsheetML:  Excel 2003 XML (SpreadsheetML) にする
 *
 * どれも「使用範囲」(値または数式が入っている最大行・最大列) を基準に、
 * A1 から矩形に出力する。既存ファイルは変更せず、このファイルだけで完結する。
 */
import type { Workbook } from './workbook.ts';
export interface ToMarkdownOptions {
    /** このシートだけを出力する。省略時は全シート。 */
    sheet?: string;
}
export interface ToTsvOptions {
    /** このシートだけを出力する。省略時は全シート。 */
    sheet?: string;
}
/**
 * ワークブックを Markdown にする。
 * 各シートは「## シート名」の見出しとテーブルで出力し、シート間は空行で区切る。
 * テーブルは 1 行目をヘッダー行、2 行目を区切り線 (---) とする。
 */
export declare function toMarkdown(workbook: Workbook, options?: ToMarkdownOptions): string;
/**
 * ワークブックをタブ区切りテキストにする。
 * 行区切りは CRLF。タブ・改行・ダブルクォートを含むセルは "" でクォートする。
 * 複数シートは空行 (CRLF + CRLF) で区切って順に連結する。
 */
export declare function toTsv(workbook: Workbook, options?: ToTsvOptions): string;
/**
 * ワークブックを Excel 2003 XML (SpreadsheetML) にする。
 * 数値は Number、文字列は String、論理値は Boolean (1/0)、
 * エラーは Error、数式は ss:Formula (R1C1) として出力する。
 */
export declare function toSpreadsheetML(workbook: Workbook): string;
