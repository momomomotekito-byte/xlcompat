/**
 * 最小限の .ods (OpenDocument Spreadsheet) ライター。
 *
 * - ZIP は Node の zlib (deflateRaw) だけで組む。mimetype だけは
 *   ODF の規定どおり先頭に STORED で入れる
 * - content.xml を文字列連結で生成し、XML 特殊文字をエスケープする
 * - 数値・文字列・真偽値・エラー・数式を書き出す
 * - 空セル・空行は number-columns-repeated / number-rows-repeated で
 *   位置を保ったまま圧縮する (読み戻しで行・列がずれないように)
 *
 * 外部依存なし。
 */
import type { Workbook } from './workbook.ts';
/**
 * Excel 形式の数式 (=A1+A2, =SUM(A1:A3), =Sheet2!B1) を
 * ODF 形式 (of:=[.A1]+[.A2]) に best-effort で変換する。
 * 文字列リテラル ("..." 内) は変換しない。
 */
export declare function excelFormulaToOdf(formula: string): string;
/** Workbook を .ods のバイト列に変換する。 */
export declare function writeOdsBuffer(workbook: Workbook): Buffer;
/** Workbook を .ods としてファイルに保存する。 */
export declare function writeOds(workbook: Workbook, path: string): void;
