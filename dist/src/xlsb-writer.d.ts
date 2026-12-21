/**
 * 最小限の .xlsb (Excel バイナリブック / BIFF12) ライター。
 *
 * - ZIP は Node の zlib (deflateRaw) だけで組む (ローカル/セントラル/EOCD 自前)
 * - 各 .bin は「ID (1-2 バイト) + 可変長データ長 + データ」の BIFF12 レコード列
 * - 数値・文字列 (共有文字列)・真偽値・エラーを書き出す
 * - 数式セルは BrtFmla* レコード (結果値 + rgce) として書き出す
 * - readXlsb / readXlsbBuffer で読み戻せることを目標とする
 *
 * 外部依存なし。
 */
import type { Workbook } from './workbook.ts';
/** Workbook を .xlsb のバイト列に変換する。 */
export declare function writeXlsbBuffer(workbook: Workbook): Buffer;
/** Workbook を .xlsb としてファイルに保存する。 */
export declare function writeXlsb(workbook: Workbook, path: string): void;
