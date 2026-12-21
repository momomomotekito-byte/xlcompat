/**
 * 数学関数 (第 3 弾)。
 *
 *  - 級数・組合せ: SERIESSUM / MULTINOMIAL / COMBINA / PERMUTATIONA
 *  - 丸め: CEILING / FLOOR / CEILING.PRECISE / FLOOR.PRECISE / ISO.CEILING
 *  - 標準正規: GAUSS / PHI
 *  - 乱数: RAND / RANDBETWEEN
 *
 * Excel の規則:
 *  - 範囲: 数値だけを使う (テキスト・論理値・空セルは無視)
 *  - 直接引数: 数値、論理値、数値に変換できるテキストを使う
 *  - エラー値は伝播する
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const SERIESSUM: FunctionImpl;
export declare const MULTINOMIAL: FunctionImpl;
export declare const COMBINA: FunctionImpl;
export declare const PERMUTATIONA: FunctionImpl;
/**
 * CEILING: 0 から遠ざかる方向へ切り上げる。
 *  - number が正で significance が負 → #NUM!
 *  - significance が 0 → 0
 *  - 負数では significance と同符号なら 0 から遠ざかる (Excel)
 */
export declare const CEILING: FunctionImpl;
/**
 * FLOOR: 0 に向かう方向へ切り下げる (負数では 0 から遠ざかる)。
 *  - number が正で significance が負 → #NUM!
 *  - significance が 0 → #DIV/0!
 */
export declare const FLOOR: FunctionImpl;
export declare const CEILING_PRECISE: FunctionImpl;
export declare const ISO_CEILING: FunctionImpl;
/** FLOOR.PRECISE: 常に -∞ 方向へ切り下げる。 */
export declare const FLOOR_PRECISE: FunctionImpl;
/** GAUSS(z) = 標準正規累積分布 - 0.5 */
export declare const GAUSS: FunctionImpl;
/** PHI(z) = 標準正規密度 */
export declare const PHI: FunctionImpl;
/** RAND(): 0 以上 1 未満の一様乱数 */
export declare const RAND: FunctionImpl;
/** RANDARRAY([rows], [cols], [min], [max], [whole_number]) */
export declare const RANDARRAY: FunctionImpl;
/** RANDBETWEEN(bottom, top): bottom 以上 top 以下の整数乱数 */
export declare const RANDBETWEEN: FunctionImpl;
export declare const MATH3_FUNCTIONS: Record<string, FunctionImpl>;
