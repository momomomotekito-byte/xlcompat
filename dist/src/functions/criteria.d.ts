/**
 * 条件付き集計関数 (SUMIF / SUMIFS / COUNTIF / COUNTIFS / AVERAGEIF)。
 *
 * criteria 文字列は Excel 準拠:
 *  - 比較演算子 (>= <= <> = < >)
 *  - ワイルドカード (* と ?、~ でエスケープ)
 *  - 演算子なしは等価比較
 *  - 数値 criteria は数値文字列のセルとも比較
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const SUMIF: FunctionImpl;
export declare const SUMIFS: FunctionImpl;
export declare const COUNTIF: FunctionImpl;
export declare const COUNTIFS: FunctionImpl;
export declare const AVERAGEIF: FunctionImpl;
export declare const AVERAGEIFS: FunctionImpl;
export declare const CRITERIA_FUNCTIONS: Record<string, FunctionImpl>;
