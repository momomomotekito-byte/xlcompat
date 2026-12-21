/**
 * 最小限の .xls (Excel 97-2003, BIFF8) リーダー。
 *
 * 構造:
 *  - CFB (Compound File Binary, OLE2) コンテナを読み、ルートディレクトリから
 *    "Workbook" ストリームを抽出する。通常ストリームとミニストリーム (< 4096B) の
 *    両方に対応。
 *  - Workbook ストリーム (BIFF8) をレコード列として解釈する。
 *    - グローバル: BOF, DATEMODE, BOUNDSHEET, SST (+ CONTINUE)
 *    - シート:     BOF, NUMBER, RK, MULRK, LABELSST, LABEL, BOOLERR,
 *                  FORMULA (+ STRING), EOF
 *
 * 数式 (FORMULA) は「計算済みの結果」だけを読み取る。数式トークン列から
 * 数式文字列を復元することはしない。`formulas` マップにはセル参照ごとに
 * トークン列の生バイトを hex 文字列で格納する。
 *
 * 外部依存なし (Node.js 標準のみ)。
 */
import { Workbook } from './workbook.ts';
import type { Sheet } from './sheet.ts';
export interface XlsReadResult {
    workbook: Workbook;
    /** 先頭 (アクティブ) シート */
    sheet: Sheet;
    /** セル参照 -> FORMULA のトークン列 (hex)。数式文字列の復元は未対応。 */
    formulas: Map<string, string>;
}
/** .xls (BIFF8) のバイト列を読み込む。 */
export declare function readXlsBuffer(buf: Buffer): XlsReadResult;
/** .xls (BIFF8) ファイルを読み込む。 */
export declare function readXls(path: string): XlsReadResult;
