/**
 * 統計・参照・情報系関数 (第 4 弾)。
 *
 *  - パーセント順位: PERCENTRANK.EXC
 *  - 検索: LOOKUP
 *  - 参照情報: AREAS / SHEET / SHEETS
 *  - 情報: ISFORMULA
 *  - XML: FILTERXML (最小限の XPath)
 *  - 数学: FACTDOUBLE
 *
 * このエンジンは参照を「値」としてしか受け取らないため、
 * AREAS / SHEET / SHEETS / ISFORMULA は近似実装になっている。
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const PERCENTRANK_EXC: FunctionImpl;
export declare const LOOKUP: FunctionImpl;
export declare const AREAS: FunctionImpl;
export declare const SHEET: FunctionImpl;
export declare const SHEETS: FunctionImpl;
export declare const ISFORMULA: FunctionImpl;
export declare const FACTDOUBLE: FunctionImpl;
export declare const FILTERXML: FunctionImpl;
export declare const VARA: FunctionImpl;
export declare const VARPA: FunctionImpl;
export declare const STDEVA: FunctionImpl;
export declare const STDEVPA: FunctionImpl;
export declare const STATS4_FUNCTIONS: Record<string, FunctionImpl>;
