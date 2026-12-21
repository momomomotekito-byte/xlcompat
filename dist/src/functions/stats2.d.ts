/**
 * 統計・集計関数 (第 2 弾)。
 *
 * Excel の規則:
 *  - 範囲: 数値だけを使う (テキスト・論理値・空セルは無視)
 *  - 直接引数: 数値、論理値、数値に変換できるテキストを使う
 *  - エラー値は伝播する (AGGREGATE のエラー無視オプションを除く)
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const TRIMMEAN: FunctionImpl;
export declare const HARMEAN: FunctionImpl;
export declare const MODE_MULT: FunctionImpl;
export declare const FREQUENCY: FunctionImpl;
export declare const PEARSON: FunctionImpl;
export declare const RSQ: FunctionImpl;
export declare const STEYX: FunctionImpl;
export declare const STANDARDIZE: FunctionImpl;
export declare const Z_TEST: FunctionImpl;
export declare const RANK_AVG: FunctionImpl;
export declare const PERCENTILE_EXC: FunctionImpl;
export declare const QUARTILE_EXC: FunctionImpl;
export declare const PERCENTRANK_INC: FunctionImpl;
export declare const SUBTOTAL: FunctionImpl;
export declare const AGGREGATE: FunctionImpl;
export declare const STATS2_FUNCTIONS: Record<string, FunctionImpl>;
