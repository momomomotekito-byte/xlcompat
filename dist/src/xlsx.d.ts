/**
 * 最小限の .xlsx (OOXML) リーダー。
 *
 * - ZIP は Node の zlib (inflateRaw) だけで展開する
 * - XML はこの用途に必要な範囲だけの簡易パーサで読む
 * - 最初のシートのセル値と数式を取り出す
 *
 * 外部依存なし。
 */
import { Sheet } from './sheet.ts';
import { Workbook } from './workbook.ts';
export declare function readZip(buf: Buffer): Map<string, Buffer>;
export interface XmlElement {
    name: string;
    attrs: Record<string, string>;
    children: XmlNode[];
}
export type XmlNode = XmlElement | string;
export declare function parseXml(text: string): XmlElement;
export interface XlsxWorkbook {
    /** ブック全体 (複数シート・名前付き範囲・日付システム) */
    workbook: Workbook;
    /** 最初のシート (後方互換) */
    sheet: Sheet;
    /** 最初のシートの "A1" -> "=SUM(...)" (後方互換) */
    formulas: Map<string, string>;
    /** "Sheet1!A1" -> スタイル ID (s 属性) */
    styleIds: Map<string, number>;
    /** .xlsm の VBA プロジェクト (xl/vbaProject.bin)。無ければ undefined。 */
    vbaProject?: Buffer;
}
export declare function readXlsx(path: string): XlsxWorkbook;
export declare function readXlsxBuffer(buf: Buffer): XlsxWorkbook;
