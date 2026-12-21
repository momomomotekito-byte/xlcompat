/**
 * 分布関数 (第 2 群)。
 *
 *  - ベータ分布: BETA.DIST / BETA.INV
 *  - カイ二乗分布: CHISQ.DIST / CHISQ.INV / CHISQ.DIST.RT
 *  - F 分布: F.DIST / F.INV
 *  - t 分布: T.DIST / T.INV / T.DIST.2T / T.INV.2T
 *  - ガンマ分布: GAMMA.DIST / GAMMA.INV
 *  - 超幾何分布: HYPGEOM.DIST
 *  - 対数正規分布: LOGNORM.DIST / LOGNORM.INV
 *  - 負の二項分布: NEGBINOM.DIST
 *  - ワイブル分布: WEIBULL.DIST
 *  - 二項分布 (区間): BINOM.DIST.RANGE
 *  - 信頼区間: CONFIDENCE.NORM / CONFIDENCE.T
 *
 * 数値は近似でよいが、Excel と同じ定義域チェックを行う。
 * 特殊関数 (lgamma / 不完全ベータ / 不完全ガンマ) は ../math-special.ts を使う。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const BETA_DIST: FunctionImpl;
export declare const BETA_INV: FunctionImpl;
export declare const CHISQ_DIST: FunctionImpl;
export declare const CHISQ_INV: FunctionImpl;
export declare const CHISQ_DIST_RT: FunctionImpl;
export declare const F_DIST: FunctionImpl;
export declare const F_INV: FunctionImpl;
export declare const T_DIST: FunctionImpl;
export declare const T_INV: FunctionImpl;
export declare const T_DIST_2T: FunctionImpl;
export declare const T_INV_2T: FunctionImpl;
export declare const GAMMA_DIST: FunctionImpl;
export declare const GAMMA_INV: FunctionImpl;
export declare const HYPGEOM_DIST: FunctionImpl;
export declare const LOGNORM_DIST: FunctionImpl;
export declare const LOGNORM_INV: FunctionImpl;
export declare const NEGBINOM_DIST: FunctionImpl;
export declare const WEIBULL_DIST: FunctionImpl;
export declare const BINOM_DIST_RANGE: FunctionImpl;
export declare const CONFIDENCE_NORM: FunctionImpl;
export declare const CONFIDENCE_T: FunctionImpl;
export declare const DIST2_FUNCTIONS: Record<string, FunctionImpl>;
