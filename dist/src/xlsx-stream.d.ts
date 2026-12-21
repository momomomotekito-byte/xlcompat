/**
 * ストリーミング .xlsx リーダー。
 *
 * - ZIP はセントラルディレクトリだけを先に読み、必要なエントリのみ展開する
 * - シート XML はチャンクごとにデコードし、<c> 要素を 1 個ずつ処理する
 *   (シート XML の DOM は作らない)
 * - sharedStrings は文字列テーブルなので読み切ってよい
 *
 * 外部依存なし。
 */
import type { ExcelValue } from './value.ts';
export interface StreamCell {
    /** シート名 (workbook.xml の順序どおり) */
    sheet: string;
    /** セル参照 (例: "A1") */
    ref: string;
    /** セル値 (数式セルはキャッシュ値。キャッシュが無ければ null) */
    value: ExcelValue;
    /** 数式 (例: "=SUM(A1:A2)")。数式でなければ null */
    formula: string | null;
}
/**
 * .xlsx を読み、セルごとに onCell を呼ぶ。
 *
 * シートは workbook.xml に書かれた順に処理され、セルは行優先で現れる。
 * シート XML の DOM は作らず、ZIP も必要なエントリだけを展開する。
 */
export declare function readXlsxStream(path: string, onCell: (cell: StreamCell) => void): void;
