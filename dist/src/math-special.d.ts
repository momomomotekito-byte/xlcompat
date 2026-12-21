/**
 * 数学的特殊関数の共通実装。
 *
 * dist.ts / dist2.ts / text4.ts / math3.ts / stats3.ts に重複していた
 * 実装をここに集約する。数値は各ファイルにあった実装と同じ定義・同じ反復を
 * 使う (精度・戻り値を変えない)。
 *
 *  - 誤差関数: erf / erfc
 *  - 標準正規: normalCdf / normalPdf / normalInv
 *  - ガンマ: lgamma / gammaP / gammaQ
 *  - ベータ: betaI
 */
/**
 * erf の高精度実装。
 * |x| < 2 はマクローリン級数、それ以外は erfc の連分数 (Lentz 法)。
 */
export declare function erf(x: number): number;
/** 相補誤差関数 erfc(x) = 1 - erf(x) (大きな x でも精度を保つ)。 */
export declare function erfc(x: number): number;
/** 標準正規分布の累積分布関数。 */
export declare function normalCdf(z: number): number;
/** 標準正規分布の確率密度関数。 */
export declare function normalPdf(z: number): number;
/** 近似値に Newton 法を 1 回かけた標準正規逆累積。 */
export declare function normalInv(p: number): number;
/**
 * 対数ガンマ関数 (Lanczos 近似, g=7, n=9)。
 * Excel の GAMMALN 同様、自然対数を返す。
 */
export declare function lgamma(x: number): number;
/** 正則化不完全ガンマ P(a, x) (級数展開と連分数の使い分け)。 */
export declare function gammaP(a: number, x: number): number;
/** 正則化不完全ガンマ Q(a, x) = 1 - P(a, x)。 */
export declare function gammaQ(a: number, x: number): number;
/** 正則化不完全ベータ I_x(a, b) (対称性で収束の良い側を使う)。 */
export declare function betaI(a: number, b: number, x: number): number;
