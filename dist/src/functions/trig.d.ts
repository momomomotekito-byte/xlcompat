/**
 * 三角関数・双曲線関数 (拡張)。
 *
 * Excel の規則:
 *  - 引数は 1 つ。範囲なら左上セルを使う
 *  - 数値化できないテキストは #VALUE!
 *  - エラー値は伝播する
 *  - 定義域外は #NUM!、0 除算は #DIV/0!
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const ASINH: FunctionImpl;
/** ACOSH: 定義域は x >= 1。 */
export declare const ACOSH: FunctionImpl;
/** ATANH: 定義域は |x| < 1。 */
export declare const ATANH: FunctionImpl;
/** SEC(x) = 1 / cos(x)。 */
export declare const SEC: FunctionImpl;
/** CSC(x) = 1 / sin(x)。x = 0 は #DIV/0!。 */
export declare const CSC: FunctionImpl;
/** COT(x) = 1 / tan(x)。x = 0 は #DIV/0!。 */
export declare const COT: FunctionImpl;
/** SECH(x) = 1 / cosh(x)。cosh は常に 1 以上なので 0 除算は起きない。 */
export declare const SECH: FunctionImpl;
/** CSCH(x) = 1 / sinh(x)。x = 0 は #DIV/0!。 */
export declare const CSCH: FunctionImpl;
/** COTH(x) = 1 / tanh(x)。x = 0 は #DIV/0!。 */
export declare const COTH: FunctionImpl;
export declare const TRIG_FUNCTIONS: Record<string, FunctionImpl>;
