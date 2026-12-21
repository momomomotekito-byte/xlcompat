/**
 * Excel の値モデル。
 *
 * Excel のセル値は次のどれか:
 *  - number
 *  - string
 *  - boolean
 *  - error (#VALUE! など)
 *  - 空 (null)
 *
 * ここでは「配列 (range)」は ExcelValue[][] として別に扱う。
 */
export type ExcelErrorCode = '#NULL!' | '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#NUM!' | '#N/A' | '#SPILL!';
/** Excel のエラー値。コードだけを持つ不変オブジェクト。 */
export declare class XlError {
    readonly code: ExcelErrorCode;
    constructor(code: ExcelErrorCode);
    toString(): string;
}
export type ExcelValue = number | string | boolean | XlError | null;
export declare const ERR: {
    readonly NULL: () => XlError;
    readonly DIV0: () => XlError;
    readonly VALUE: () => XlError;
    readonly REF: () => XlError;
    readonly NAME: () => XlError;
    readonly NUM: () => XlError;
    readonly NA: () => XlError;
};
export declare function isError(v: ExcelValue): v is XlError;
export declare function parseErrorLiteral(text: string): XlError | null;
/**
 * 数値への強制変換（Excel の暗黙変換）。
 * boolean は 1/0、空セルは 0、数値に見える文字列は数値、それ以外は #VALUE!。
 */
export declare function toNumber(v: ExcelValue): number | XlError;
/** 文字列への変換（Excel の表示規則に寄せる）。 */
export declare function toText(v: ExcelValue): string;
/**
 * 数値 → テキスト（一般書式）。
 * Excel は最大 15 桁の有効数字で表示する。
 */
export declare function numberToText(n: number): string;
/** 論理値への変換。 */
export declare function toBool(v: ExcelValue): boolean | XlError;
