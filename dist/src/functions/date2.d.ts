/**
 * 日付の応用関数 (date.ts を補完するモジュール)。
 *
 * すべての日付は Excel のシリアル値で入出力する。
 * 1900 年うるう年バグは date.ts の dateToSerial / serialToDate に合わせる。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const EDATE: FunctionImpl;
export declare const EOMONTH: FunctionImpl;
export declare const WEEKDAY: FunctionImpl;
export declare const WEEKNUM: FunctionImpl;
export declare const DATEDIF: FunctionImpl;
export declare const DAYS: FunctionImpl;
export declare const NETWORKDAYS: FunctionImpl;
export declare const WORKDAY: FunctionImpl;
export declare const DATE2_FUNCTIONS: Record<string, FunctionImpl>;
