/**
 * 統計関数。
 *
 * Excel の規則:
 *  - 範囲: 数値だけを使う (テキスト・論理値・空セルは無視)
 *  - 直接引数: 数値、論理値、数値に変換できるテキストを使う
 *  - エラー値は伝播する
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const MEDIAN: FunctionImpl;
export declare const MODE_SNGL: FunctionImpl;
export declare const STDEV_S: FunctionImpl;
export declare const STDEV_P: FunctionImpl;
export declare const VAR_S: FunctionImpl;
export declare const VAR_P: FunctionImpl;
export declare const LARGE: FunctionImpl;
export declare const SMALL: FunctionImpl;
export declare const RANK_EQ: FunctionImpl;
export declare const PERCENTILE_INC: FunctionImpl;
export declare const QUARTILE_INC: FunctionImpl;
export declare const GEOMEAN: FunctionImpl;
export declare const STATS_FUNCTIONS: Record<string, FunctionImpl>;
