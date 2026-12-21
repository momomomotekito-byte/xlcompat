/**
 * 参照・位置情報系の関数。
 *
 *  - ROW / COLUMN: 参照の行番号・列番号
 *  - ROWS / COLUMNS: 範囲の行数・列数
 *  - ADDRESS: セル参照文字列 ("A1" / "R1C1")
 *  - CELL: セルのメタ情報
 *  - INFO: 環境情報 (固定値)
 *  - ISREF: 参照かどうか
 *  - HYPERLINK: リンク (値としては表示文字列)
 *
 * 注意: FunctionImpl に渡るのは評価済みの値だけで、参照の座標情報は
 * 含まれない (ArgMeta は fromRef のみ)。そのため ROW / COLUMN や
 * CELL の address/col/row は、範囲の左上を「1 行目・1 列目」として返す。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const ROW: FunctionImpl;
export declare const ROWS: FunctionImpl;
export declare const COLUMN: FunctionImpl;
export declare const COLUMNS: FunctionImpl;
export declare const ADDRESS: FunctionImpl;
export declare const CELL: FunctionImpl;
export declare const INFO: FunctionImpl;
export declare const ISREF: FunctionImpl;
export declare const HYPERLINK: FunctionImpl;
export declare const REF_FUNCTIONS: Record<string, FunctionImpl>;
