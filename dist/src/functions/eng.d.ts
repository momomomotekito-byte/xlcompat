/**
 * エンジニアリング関数 (基数変換) とデータベース関数。
 *
 * 基数変換 (Excel 準拠):
 *  - 入力は最大 10 桁。最上位ビットが立っていれば 2 の補数の負数として解釈する
 *    (2 進 = 10 bit, 8 進 = 30 bit, 16 進 = 40 bit)。
 *  - 負数の出力は常に 10 桁の 2 の補数表記。places は無視される。
 *  - places は省略時「必要な最小桁数」。0 以下・10 超・桁不足は #NUM!。
 *  - 変換先の範囲を外れると #NUM!。
 *
 * データベース関数:
 *  - database の 1 行目がフィールド名、2 行目以降がレコード。
 *  - field はフィールド名 (大文字小文字無視) か 1 始まりの列番号。
 *  - criteria は 1 行目がフィールド名、2 行目以降が条件。
 *    1 行内の複数セルは AND、複数行は OR (Excel と同じ)。
 *  - 条件セルが空ならその条件は無視 (任意)。">5" などの演算子に対応。
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const DELTA: FunctionImpl;
export declare const GESTEP: FunctionImpl;
export declare const ENG_FUNCTIONS: Record<string, FunctionImpl>;
