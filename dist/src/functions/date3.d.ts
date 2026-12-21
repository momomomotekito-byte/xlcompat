/**
 * 日付・時刻の追加関数 (date.ts / date2.ts を補完するモジュール)。
 *
 * すべての日付は Excel のシリアル値で入出力する。
 * 1900 年うるう年バグは date.ts の serialToDate に合わせる。
 *
 * 実装:
 *   WORKDAY.INTL, NETWORKDAYS.INTL, ISOWEEKNUM, YEARFRAC, DAYS360,
 *   TIME, HOUR, MINUTE, SECOND, TIMEVALUE
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const WORKDAY_INTL: FunctionImpl;
export declare const NETWORKDAYS_INTL: FunctionImpl;
export declare const ISOWEEKNUM: FunctionImpl;
export declare const YEARFRAC: FunctionImpl;
export declare const DAYS360: FunctionImpl;
export declare const TIME: FunctionImpl;
export declare const HOUR: FunctionImpl;
export declare const MINUTE: FunctionImpl;
export declare const SECOND: FunctionImpl;
export declare const TIMEVALUE: FunctionImpl;
export declare const DATE3_FUNCTIONS: Record<string, FunctionImpl>;
