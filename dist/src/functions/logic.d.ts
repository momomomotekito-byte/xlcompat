/**
 * 論理関数。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const IF: FunctionImpl;
export declare const AND: FunctionImpl;
export declare const OR: FunctionImpl;
export declare const XOR: FunctionImpl;
export declare const NOT: FunctionImpl;
export declare const IFERROR: FunctionImpl;
export declare const IFNA: FunctionImpl;
export declare const TRUE_FN: FunctionImpl;
export declare const FALSE_FN: FunctionImpl;
export declare const IFS: FunctionImpl;
export declare const SWITCH: FunctionImpl;
export declare const LOGIC_FUNCTIONS: Record<string, FunctionImpl>;
