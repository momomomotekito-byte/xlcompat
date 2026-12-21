/**
 * 最小限の .xlsx (OOXML) ライター。
 *
 * - ZIP は Node の zlib (deflateRaw) だけで組む (ローカルヘッダ/セントラル
 *   ディレクトリ/EOCD を自前で書き、CRC32 も自前計算)
 * - XML は文字列連結で生成し、特殊文字をエスケープする
 * - 数値・文字列・真偽値・エラー・数式 (キャッシュ値付き) を書き出す
 * - 名前付き範囲と date1904 も workbook.xml に反映する
 *
 * 外部依存なし。
 */
import type { Workbook } from './workbook.ts';
/** Workbook を .xlsx のバイト列に変換する。 */
export declare function writeXlsxBuffer(workbook: Workbook): Buffer;
/** Workbook を .xlsx としてファイルに保存する。 */
export declare function writeXlsx(workbook: Workbook, path: string): void;
