/**
 * 統計・分布関数 (第 5 弾)。
 *
 *  - F 分布の右裾: F.DIST.RT / F.INV.RT
 *  - t 分布の右裾: T.DIST.RT
 *  - カイ二乗分布の右裾逆関数: CHISQ.INV.RT
 *  - 対数ガンマ: GAMMALN.PRECISE
 *
 * 既存の dist2.ts の特殊関数は非公開なので、このファイル内で
 * 不完全ガンマ・不完全ベータ (Lentz 法) を自前実装する。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const F_DIST_RT: FunctionImpl;
export declare const F_INV_RT: FunctionImpl;
export declare const T_DIST_RT: FunctionImpl;
export declare const CHISQ_INV_RT: FunctionImpl;
export declare const GAMMALN_PRECISE: FunctionImpl;
export declare const STATS5_FUNCTIONS: Record<string, FunctionImpl>;
