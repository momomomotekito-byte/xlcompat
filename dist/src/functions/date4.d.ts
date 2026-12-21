/**
 * 日付・参照の追加関数 (date.ts / date2.ts / date3.ts を補完するモジュール)。
 *
 * 実装:
 *   DATEVALUE, NOW, TODAY, OFFSET
 *
 * - 日付は Excel のシリアル値で入出力する (1900 年うるう年バグは date.ts に合わせる)。
 * - OFFSET は「値ベースの近似」。このエンジンの FunctionImpl には元のシート座標が
 *   渡ってこないため、reference の左上を基準に相対移動し、reference の範囲を
 *   はみ出す場合は #REF! を返す。
 * - INDIRECT / FORMULATEXT / GETPIVOTDATA は参照コンテキスト (元の式やシート座標)
 *   が必要なため実装しない。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const DATEVALUE: FunctionImpl;
export declare const NOW: FunctionImpl;
export declare const TODAY: FunctionImpl;
export declare const OFFSET: FunctionImpl;
export declare const DATE4_FUNCTIONS: Record<string, FunctionImpl>;
