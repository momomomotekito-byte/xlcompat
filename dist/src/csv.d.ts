/**
 * CSV の読み書き。
 *
 * 読み込みは RFC 4180 に準拠する:
 *  - フィールドはダブルクォートで囲める ("a,b")
 *  - クォート内の "" は 1 個のダブルクォート
 *  - クォート内には改行 (CRLF / LF) を含められる
 *  - レコード区切りは CRLF / LF の両方
 *  - 先頭の BOM (U+FEFF) は除去する
 *
 * フィールドの解釈 (既定):
 *  - 空文字 → null
 *  - 数値に見えるもの → number (ただし先頭が 0 の数値文字列は文字列のまま)
 *  - TRUE / FALSE (大文字小文字を区別しない) → boolean
 *  - クォートされたフィールド → string
 *  - それ以外 → string (元の文字列をそのまま保持)
 */
import { Sheet } from './sheet.ts';
import type { ExcelValue } from './value.ts';
export interface ParseCsvOptions {
    /** フィールド区切り。既定は "," */
    delimiter?: string;
    /** 型推論を行うか。既定は true。false なら全フィールドを string で返す (空文字は '') */
    inferTypes?: boolean;
    /** 空フィールドの扱い。既定は 'null'。'empty' は ''、'zero' は 0 */
    emptyAs?: 'null' | 'empty' | 'zero';
    /** true なら #VALUE! などのエラーリテラルを XlError にする。既定は false */
    errorLiterals?: boolean;
}
export interface ToCsvOptions {
    /** フィールド区切り。既定は "," */
    delimiter?: string;
    /** レコード区切り。既定は "\r\n" (RFC 4180) */
    eol?: string;
}
/**
 * CSV テキストを ExcelValue の 2 次元配列 (行優先) に変換する。
 * 行末の空行は無視する。
 */
export declare function parseCsv(text: string, options?: ParseCsvOptions): ExcelValue[][];
/**
 * CSV テキストから Sheet を作る。セルは A1 起点で左上から順に配置する。
 */
export declare function sheetFromCsv(text: string, name?: string, options?: ParseCsvOptions): Sheet;
/**
 * ExcelValue の 2 次元配列を CSV テキストに変換する。
 *  - null → 空文字
 *  - boolean → TRUE / FALSE
 *  - エラー → コード文字列 (#DIV/0! など)
 *  - 区切り・ダブルクォート・改行を含むフィールドはクォートする
 */
export declare function toCsv(rows: ExcelValue[][], options?: ToCsvOptions): string;
/**
 * Sheet の指定範囲 (A1:B3 形式) を CSV 化する。
 */
export declare function sheetToCsv(sheet: Sheet, range: {
    from: string;
    to: string;
}, options?: ToCsvOptions): string;
