/**
 * Excel 数式のトークナイザ。
 *
 * 対応:
 *  - 数値: 123, 1.5, 1e10, .5
 *  - 文字列: "abc" (" のエスケープは "" で1個の " になる)
 *  - 参照: A1, $A$1, XFD1048576
 *  - 名前: TRUE, FALSE, その他の識別子 (関数名は後続の '(' で判定)
 *  - 演算子: + - * / ^ & % : = <> < > <= >=
 *  - 括弧 , ;
 *  - エラーリテラル: #N/A など
 *
 * 性能上の注意:
 *  - ループ内で input.slice(i) を作らず、sticky (y) 正規表現を
 *    lastIndex = i で実行する。これにより入力長 n に対して O(n) を保つ。
 */
export type TokenType = 'number' | 'string' | 'boolean' | 'ref' | 'name' | 'error' | 'op' | 'lparen' | 'rparen' | 'lbracket' | 'rbracket' | 'lbrace' | 'rbrace' | 'comma' | 'eof';
export interface Token {
    type: TokenType;
    value: string;
    pos: number;
}
export declare class TokenizeError extends Error {
    readonly pos: number;
    constructor(message: string, pos: number);
}
export declare function tokenize(input: string): Token[];
