/**
 * 行列演算関数。
 *
 * MDETERM / MINVERSE / MMULT / MUNIT を実装する。
 * 範囲 (ExcelValue[][]) を数値行列に変換し、非数値セルは #VALUE!、
 * エラーセルはそのエラーを伝播させる。空セルは 0 として扱う。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const MDETERM: FunctionImpl;
export declare const MINVERSE: FunctionImpl;
export declare const MMULT: FunctionImpl;
export declare const MUNIT: FunctionImpl;
export declare const MATRIX_FUNCTIONS: Record<string, FunctionImpl>;
