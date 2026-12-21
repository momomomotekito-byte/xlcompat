/**
 * HTML / JSON へのエクスポート。
 *
 * - toHtml: シートを HTML の <table> (または <tr>/<td> のみ) にする
 * - toJson: シートごとに { "Sheet1": { "A1": 1, ... }, ... } の JSON 文字列にする
 *
 * どちらも複数シートを扱える。
 */
import type { Workbook } from './workbook.ts';
export interface ToHtmlOptions {
    /** このシートだけを出力する。省略時は全シート。 */
    sheet?: string;
    /** false なら <tr>/<td> のみ (ヘッダー・見出しなし)。既定は true。 */
    table?: boolean;
}
export interface ToJsonOptions {
    /** このシートだけを出力する。省略時は全シート。 */
    sheet?: string;
    /** true なら 2 スペースインデント。既定は false。 */
    pretty?: boolean;
}
/** HTML の特殊文字をエスケープする。 */
export declare function escapeHtml(text: string): string;
/**
 * ワークブックを HTML にする。
 * table が true (既定) なら DOCTYPE / head / body とシート見出し (<h2>) を付け、
 * false なら <tr>/<td> のみを返す。
 */
export declare function toHtml(workbook: Workbook, options?: ToHtmlOptions): string;
/**
 * ワークブックを JSON 文字列にする。
 * { "Sheet1": { "A1": 1, "B2": "text" }, ... } の形で、空セルは省略する。
 */
export declare function toJson(workbook: Workbook, options?: ToJsonOptions): string;
