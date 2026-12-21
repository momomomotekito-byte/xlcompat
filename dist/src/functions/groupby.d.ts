/**
 * 集計関数 GROUPBY / PIVOTBY (Excel 365)。
 *
 * GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array])
 * PIVOTBY(row_fields, col_fields, values, function, [field_headers],
 *         [row_total_depth], [col_total_depth], [sort_order])
 *
 * function は今回は文字列 ('SUM' など) のみ対応する。
 * 結果は ExcelValue[][] (スピル範囲) として返す。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const GROUPBY: FunctionImpl;
export declare const PIVOTBY: FunctionImpl;
export declare const GROUPBY_FUNCTIONS: Record<string, FunctionImpl>;
