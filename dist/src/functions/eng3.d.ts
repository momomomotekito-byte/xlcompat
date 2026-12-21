/**
 * エンジニアリング関数 (第 3 弾)。
 *
 *  - 誤差関数: ERF, ERF.PRECISE, ERFC, ERFC.PRECISE
 *  - ベッセル関数: BESSELI, BESSELJ, BESSELK, BESSELY
 *  - 複素三角関数: IMTAN, IMSEC, IMCSC, IMCOT, IMSINH, IMCOSH, IMSECH, IMCSCH
 *
 * ベッセル関数は x が小さい領域では級数展開、大きい領域では漸近展開を使い、
 * 次数方向は漸化式で求める (整数次専用)。近似精度は実用上十分な程度。
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const ENG3_FUNCTIONS: Record<string, FunctionImpl>;
