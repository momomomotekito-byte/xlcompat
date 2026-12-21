/**
 * 文字列関数 (バイト単位) と分布関数の旧互換名。
 *
 *  - DBCS バイト関数: LENB / LEFTB / RIGHTB / MIDB / FINDB / SEARCHB / REPLACEB
 *    全角文字は 2 バイト、半角文字 (ASCII・半角カナ) は 1 バイトとして数える。
 *    マルチバイト文字の途中で切れた場合は Excel と同様に空白で埋める。
 *  - 旧互換名: BETADIST / BETAINV / BINOMDIST / CHIDIST / CHIINV / FDIST / FINV /
 *    TDIST / TINV / NORMSDIST / NORMSINV / NORMDIST / NORMINV / EXPONDIST /
 *    POISSON / GAMMADIST / GAMMAINV / LOGNORMDIST / LOGINV / HYPGEOMDIST /
 *    NEGBINOMDIST / WEIBULL / CONFIDENCE
 *
 * 分布の計算は ../math-special.ts の共通実装を使う。数値は近似でよいが、
 * Excel と同じ定義域検査を行う。
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const LENB: FunctionImpl;
export declare const LEFTB: FunctionImpl;
export declare const RIGHTB: FunctionImpl;
export declare const MIDB: FunctionImpl;
export declare const FINDB: FunctionImpl;
export declare const SEARCHB: FunctionImpl;
export declare const REPLACEB: FunctionImpl;
export declare const NORMSDIST: FunctionImpl;
export declare const NORMSINV: FunctionImpl;
export declare const NORMDIST: FunctionImpl;
export declare const NORMINV: FunctionImpl;
export declare const EXPONDIST: FunctionImpl;
export declare const POISSON: FunctionImpl;
export declare const BINOMDIST: FunctionImpl;
export declare const BETADIST: FunctionImpl;
export declare const BETAINV: FunctionImpl;
export declare const CHIDIST: FunctionImpl;
export declare const CHIINV: FunctionImpl;
export declare const FDIST: FunctionImpl;
export declare const FINV: FunctionImpl;
export declare const TDIST: FunctionImpl;
export declare const TINV: FunctionImpl;
export declare const GAMMADIST: FunctionImpl;
export declare const GAMMAINV: FunctionImpl;
export declare const LOGNORMDIST: FunctionImpl;
export declare const LOGINV: FunctionImpl;
export declare const HYPGEOMDIST: FunctionImpl;
export declare const NEGBINOMDIST: FunctionImpl;
export declare const WEIBULL: FunctionImpl;
export declare const CONFIDENCE: FunctionImpl;
export declare const TEXT4_FUNCTIONS: Record<string, FunctionImpl>;
