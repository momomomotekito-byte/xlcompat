/**
 * 数学・配列・統計関数 (第 2 弾)。
 *
 * Excel の規則:
 *  - 範囲: 数値だけを使う (テキスト・論理値・空セルは無視)
 *  - 直接引数: 数値、論理値、数値に変換できるテキストを使う
 *  - エラー値は伝播する
 *  - 該当なし・定義域外は #NUM! など
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const SUMPRODUCT: FunctionImpl;
export declare const SUMSQ: FunctionImpl;
export declare const SUMX2MY2: FunctionImpl;
export declare const SUMX2PY2: FunctionImpl;
export declare const SUMXMY2: FunctionImpl;
export declare const CORREL: FunctionImpl;
export declare const COVARIANCE_P: FunctionImpl;
export declare const COVARIANCE_S: FunctionImpl;
export declare const SLOPE: FunctionImpl;
export declare const INTERCEPT: FunctionImpl;
export declare const FORECAST_LINEAR: FunctionImpl;
export declare const DEVSQ: FunctionImpl;
export declare const AVEDEV: FunctionImpl;
export declare const SKEW: FunctionImpl;
export declare const KURT: FunctionImpl;
export declare const MAXA: FunctionImpl;
export declare const MINA: FunctionImpl;
export declare const COUNTBLANK: FunctionImpl;
export declare const GCD: FunctionImpl;
export declare const LCM: FunctionImpl;
export declare const FACT: FunctionImpl;
export declare const COMBIN: FunctionImpl;
export declare const PERMUT: FunctionImpl;
export declare const MROUND: FunctionImpl;
export declare const CEILING_MATH: FunctionImpl;
export declare const FLOOR_MATH: FunctionImpl;
export declare const ROMAN: FunctionImpl;
export declare const ARABIC: FunctionImpl;
export declare const BASE: FunctionImpl;
export declare const DECIMAL: FunctionImpl;
export declare const BITAND: FunctionImpl;
export declare const BITOR: FunctionImpl;
export declare const BITXOR: FunctionImpl;
export declare const QUOTIENT: FunctionImpl;
export declare const SQRTPI: FunctionImpl;
export declare const EXP: FunctionImpl;
export declare const LN: FunctionImpl;
export declare const LOG: FunctionImpl;
export declare const LOG10: FunctionImpl;
export declare const SIN: FunctionImpl;
export declare const COS: FunctionImpl;
export declare const TAN: FunctionImpl;
export declare const ASIN: FunctionImpl;
export declare const ACOS: FunctionImpl;
export declare const ATAN: FunctionImpl;
export declare const ATAN2: FunctionImpl;
export declare const SINH: FunctionImpl;
export declare const COSH: FunctionImpl;
export declare const TANH: FunctionImpl;
export declare const RADIANS: FunctionImpl;
export declare const DEGREES: FunctionImpl;
export declare const MATH2_FUNCTIONS: Record<string, FunctionImpl>;
