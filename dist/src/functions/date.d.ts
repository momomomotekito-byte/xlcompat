/**
 * 日付・時刻関数。
 *
 * Excel は 1900 年 1 月 1 日を 1 とするシリアル値を使い、
 * 1900 年をうるう年と誤認している (存在しない 1900-02-29 = 60)。
 * このモジュールはその挙動を再現する。
 */
import { type FunctionImpl } from '../evaluator.ts';
/** (y, m, d) → Excel シリアル値。m, d は 0 以下や 13 以上でもよい。 */
export declare function dateToSerial(y0: number, m0: number, d0: number): number;
/** Excel シリアル値 → (y, m, d) */
export declare function serialToDate(serial: number): {
    y: number;
    m: number;
    d: number;
};
export declare const DATE: FunctionImpl;
export declare const YEAR: FunctionImpl;
export declare const MONTH: FunctionImpl;
export declare const DAY: FunctionImpl;
export declare const DATE_FUNCTIONS: Record<string, FunctionImpl>;
