/**
 * 動的配列関数。
 *
 * これらは ExcelValue[][] (範囲) を返す。呼び出し側のコンテキストで
 * 2 次元配列として扱われる。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const SEQUENCE: FunctionImpl;
export declare const UNIQUE: FunctionImpl;
export declare const SORT: FunctionImpl;
export declare const SORTBY: FunctionImpl;
export declare const FILTER: FunctionImpl;
export declare const TRANSPOSE: FunctionImpl;
export declare const HSTACK: FunctionImpl;
export declare const VSTACK: FunctionImpl;
export declare const TOCOL: FunctionImpl;
export declare const TOROW: FunctionImpl;
export declare const TAKE: FunctionImpl;
export declare const DROP: FunctionImpl;
export declare const CHOOSEROWS: FunctionImpl;
export declare const CHOOSECOLS: FunctionImpl;
export declare const ARRAY_FUNCTIONS: Record<string, FunctionImpl>;
