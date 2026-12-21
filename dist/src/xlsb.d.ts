/**
 * 最小限の .xlsb (Excel バイナリブック / BIFF12) リーダー。
 *
 * - ZIP 展開は既存の xlsx.ts の readZip を利用
 * - レコードは「ID (1-2 バイト) + 可変長データ長 + データ」の列
 * - workbook.bin の BrtBundleSh からシート名とリレーション ID を取得
 * - xl/_rels/workbook.bin.rels でシートの .bin を解決
 * - sharedStrings.bin の BrtSSTItem を共有文字列として読み込む
 * - シートは BrtRowHdr で行を切り替えながらセルレコードを読む
 *
 * 数式 (BrtFmla*) は結果値と rgce (数式トークン列) の両方を読み、
 * トークン列を AST -> 数式文字列へ復元して `formulas` マップと Sheet に登録する。
 * 復元に失敗した場合はトークン列の hex 表記を残す。
 *
 * 外部依存なし。
 */
import { Workbook } from './workbook.ts';
import { Sheet } from './sheet.ts';
export interface BiffRecord {
    id: number;
    data: Buffer;
}
export interface XlsbSheetMeta {
    name: string;
    relId: string;
    sheetId: number;
}
export interface XlsbWorkbook {
    workbook: Workbook;
    sheet: Sheet;
    formulas: Map<string, string>;
}
export declare function readXlsb(path: string): XlsbWorkbook;
export declare function readXlsbBuffer(buf: Buffer): XlsbWorkbook;
