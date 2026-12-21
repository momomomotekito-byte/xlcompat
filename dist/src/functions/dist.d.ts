/**
 * 分布・統計補助・新しい動的配列関数。
 *
 *  - 正規分布: NORM.S.DIST / NORM.S.INV / NORM.DIST / NORM.INV
 *  - 指数分布: EXPON.DIST
 *  - ポアソン分布: POISSON.DIST
 *  - 二項分布: BINOM.DIST / BINOM.INV
 *  - その他: FISHER / FISHERINV / GAMMALN / GAMMA
 *  - 365 新関数: TEXTSPLIT / WRAPROWS / WRAPCOLS / EXPAND /
 *    ARRAYTOTEXT / VALUETOTEXT / ISOMITTED
 *
 * 数値は近似でよいが、Excel と同じ定義域チェックと丸めを行う。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const NORM_S_DIST: FunctionImpl;
export declare const NORM_S_INV: FunctionImpl;
export declare const NORM_DIST: FunctionImpl;
export declare const NORM_INV: FunctionImpl;
export declare const EXPON_DIST: FunctionImpl;
export declare const POISSON_DIST: FunctionImpl;
export declare const BINOM_DIST: FunctionImpl;
export declare const BINOM_INV: FunctionImpl;
export declare const FISHER: FunctionImpl;
export declare const FISHERINV: FunctionImpl;
export declare const GAMMALN: FunctionImpl;
export declare const GAMMA: FunctionImpl;
export declare const TEXTSPLIT: FunctionImpl;
export declare const WRAPROWS: FunctionImpl;
export declare const WRAPCOLS: FunctionImpl;
export declare const EXPAND: FunctionImpl;
export declare const ARRAYTOTEXT: FunctionImpl;
export declare const VALUETOTEXT: FunctionImpl;
export declare const ISOMITTED: FunctionImpl;
export declare const DIST_FUNCTIONS: Record<string, FunctionImpl>;
