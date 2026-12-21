/**
 * 統計・集計関数 (第 3 弾)。
 *
 *  - 条件付き最大最小: MAXIFS / MINIFS
 *  - 確率・回帰: PROB / TREND / GROWTH / LINEST / LOGEST
 *  - 検定: F.TEST / T.TEST / CHISQ.TEST
 *  - 歪度: SKEW.P
 *
 * Excel の規則:
 *  - 範囲引数は数値だけを使う (テキスト・論理値・空セルは無視)
 *  - エラー値は伝播する
 *  - 検定の p 値は ../math-special.ts の不完全ベータ・不完全ガンマで計算する
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const MAXIFS: FunctionImpl;
export declare const MINIFS: FunctionImpl;
export declare const PROB: FunctionImpl;
export declare const TREND: FunctionImpl;
export declare const GROWTH: FunctionImpl;
export declare const LINEST: FunctionImpl;
export declare const LOGEST: FunctionImpl;
export declare const F_TEST: FunctionImpl;
export declare const T_TEST: FunctionImpl;
export declare const CHISQ_TEST: FunctionImpl;
export declare const SKEW_P: FunctionImpl;
export declare const STATS3_FUNCTIONS: Record<string, FunctionImpl>;
