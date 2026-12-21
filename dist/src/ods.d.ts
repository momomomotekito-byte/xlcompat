/**
 * 最小限の .ods (OpenDocument Spreadsheet) リーダー。
 *
 * - ZIP と XML の展開は xlsx リーダーの readZip / parseXml を再利用する
 * - content.xml の table:table / table:table-row / table:table-cell を走査する
 * - 値 (float / percentage / currency / string / boolean / date) と数式を読む
 * - ODF 形式の数式 (of:=SUM([.A1:.A3])) は可能な範囲で Excel 形式に直す
 *
 * 外部依存なし。
 */
import { Workbook } from './workbook.ts';
import { Sheet } from './sheet.ts';
export interface OdsWorkbook {
    /** ブック全体 (複数シート・日付システム) */
    workbook: Workbook;
    /** 最初のシート */
    sheet: Sheet;
    /** 最初のシートの "A1" -> "=SUM(...)" */
    formulas: Map<string, string>;
}
export declare function readOds(path: string): OdsWorkbook;
export declare function readOdsBuffer(buf: Buffer): OdsWorkbook;
/** ISO 8601 の日付/日時を Excel のシリアル値にする。 */
export declare function dateValueToSerial(value: string, date1904?: boolean): number | undefined;
/**
 * ODF 数式を Excel 形式に変換する。完全な変換は狙わず、
 * 参照 ([.A1], [.A1:.A3], [Sheet2.A1]) と引数区切り (; -> ,) を直す。
 */
export declare function odfFormulaToExcel(formula: string): string | undefined;
