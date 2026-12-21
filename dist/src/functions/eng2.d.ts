/**
 * エンジニアリング関数 (第 2 弾)。
 *
 *  - CONVERT: 単位変換 (長さ・重さ・時間・温度・体積・面積・速度・情報量)
 *  - BITLSHIFT / BITRSHIFT: ビットシフト
 *  - 複素数関数 (COMPLEX, IM*)
 *
 * 複素数は内部では { re, im } で計算し、Excel の表示形式
 * ("3+4i", "3-4i", "3", "4i", "i", "-i") に戻す。
 */
import type { FunctionImpl } from '../evaluator.ts';
export declare const ENG2_FUNCTIONS: Record<string, FunctionImpl>;
