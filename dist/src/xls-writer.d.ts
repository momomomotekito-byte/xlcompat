/**
 * 最小限の .xls (Excel 97-2003, BIFF8) ライター。
 *
 * 構造:
 *  - CFB (Compound File Binary, OLE2) コンテナ
 *    - 512 バイトセクタ、ヘッダ、FAT、ディレクトリ、ミニ FAT / ミニストリーム
 *    - ストリーム名 "Workbook"
 *  - Workbook ストリーム (BIFF8)
 *    - グローバル: BOF, COUNTRY, DATEMODE, FONT, XF x16, BOUNDSHEET, SST, EOF
 *    - 各シート: BOF, DIMENSIONS, ROW, セルレコード, EOF
 *
 * セル:
 *  - 数値     -> NUMBER   (0x0203)
 *  - 文字列   -> LABELSST (0x00FD) + SST (0x00FC)
 *  - 真偽値   -> BOOLERR  (0x0205)
 *  - エラー値 -> BOOLERR  (0x0205)
 *  - 数式     -> FORMULA  (0x0006) + Ptg トークン列
 *                (文字列結果なら STRING (0x0207) を続ける)
 *  - 空 (null) は書き出さない
 *
 * 数式が Ptg に変換できない場合 (未知の関数・名前・シート修飾参照など) は
 * 数式を諦め、通常のセルとして値を書き出す (安全側)。
 *
 * 外部依存なし。
 */
import type { Workbook } from './workbook.ts';
/** ワークブックを .xls (BIFF8, CFB) のバイト列にする。 */
export declare function writeXlsBuffer(workbook: Workbook): Buffer;
/** ワークブックを .xls ファイルに書き出す。 */
export declare function writeXls(workbook: Workbook, path: string): void;
