/**
 * 文字列関数の補完モジュール (text.ts を拡張する)。
 *
 *  - PROPER / REPLACE / CHAR / CODE / UNICHAR / UNICODE
 *  - NUMBERVALUE / TEXTBEFORE / TEXTAFTER
 *  - FIXED / DOLLAR / T / CLEAN
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const PROPER: FunctionImpl;
export declare const REPLACE: FunctionImpl;
export declare const CHAR: FunctionImpl;
export declare const CODE: FunctionImpl;
export declare const UNICHAR: FunctionImpl;
export declare const UNICODE: FunctionImpl;
export declare const CLEAN: FunctionImpl;
export declare const T: FunctionImpl;
export declare const NUMBERVALUE: FunctionImpl;
export declare const TEXTBEFORE: FunctionImpl;
export declare const TEXTAFTER: FunctionImpl;
export declare const FIXED: FunctionImpl;
export declare const DOLLAR: FunctionImpl;
export declare const TEXT2_FUNCTIONS: Record<string, FunctionImpl>;
