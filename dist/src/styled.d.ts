/**
 * スタイル情報つきの .xlsx 読み込み。
 *
 * readXlsx のセル値・数式と、styles.xml の書式情報を組み合わせる。
 */
import type { CellStyle } from './styles.ts';
import type { Workbook } from './workbook.ts';
export interface StyledWorkbook {
    workbook: Workbook;
    /** シート名とセル参照からスタイルを引く。未設定なら undefined。 */
    styleOf(sheet: string, ref: string): CellStyle | undefined;
}
export declare function readStyledXlsx(path: string): StyledWorkbook;
/**
 * .xlsx の styles.xml を直接読み、セルスタイルの表を返す。
 * セルごとのスタイルは readStyledXlsx の styleOf を使う。
 */
export declare function readStyles(path: string): {
    styles: CellStyle[];
    byId: (id: number) => CellStyle | undefined;
};
