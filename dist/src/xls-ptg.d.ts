/**
 * BIFF8 (.xls) の数式トークン列 (Ptg) エンコーダ。
 *
 * parser.ts の AST (Node) を FORMULA レコードの rgce フィールドに埋め込める
 * バイト列へ変換する。Excel の関数インデックスや演算子 Ptg の仕様に従う。
 *
 * 座標の規約:
 *  - セル参照の行・列は 1 始まりで格納する (A1 -> row 1, col 1)。
 *    これは仕様上「列 1 = 0x0001 ... 列 256 = 0x0100」と定められているため、
 *    行も同じ 1 始まりに揃えている。
 *  - FORMULA レコード自体の row/col ヘッダは他のセルレコードと同じ 0 始まり。
 *
 * 未対応の構文 (名前、シート修飾参照、未知の関数、配列適用など) は
 * null を返す。呼び出し側は数式を諦めて値だけを書く (安全側)。
 */
import type { Node } from './parser.ts';
export declare const PTG: {
    readonly tAdd: 3;
    readonly tSub: 4;
    readonly tMul: 5;
    readonly tDiv: 6;
    readonly tPower: 7;
    readonly tConcat: 8;
    readonly tLT: 9;
    readonly tLE: 10;
    readonly tEQ: 11;
    readonly tGE: 12;
    readonly tGT: 13;
    readonly tNE: 14;
    readonly tUplus: 18;
    readonly tUminus: 19;
    readonly tPercent: 20;
    readonly tParen: 21;
    readonly tStr: 23;
    readonly tErr: 28;
    readonly tBool: 29;
    readonly tNum: 31;
    readonly tFuncVar: 34;
    readonly tFuncVarV: 66;
    readonly tRef: 36;
    readonly tArea: 37;
    readonly tRefV: 68;
    readonly tAreaV: 69;
};
/**
 * Excel の関数インデックス (BIFF8)。
 * すべては網羅せず、よく使われるものだけを収録している。
 */
export declare const FUNCTION_IDS: Readonly<Record<string, number>>;
/** Excel のエラー名 -> BIFF8 のエラーコード。 */
export declare const ERROR_CODES: Readonly<Record<string, number>>;
/**
 * AST を Ptg 列へ変換する。未対応なら null。
 * @param valueMode true なら参照系を V クラス (tRefV/tAreaV/tFuncVarV) にする。
 */
export declare function encodePtgs(node: Node, valueMode?: boolean): Buffer | null;
/** Ptg 列を AST に戻す。 */
export declare function decodePtgs(rgce: Buffer): Node;
