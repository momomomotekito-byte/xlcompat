/**
 * Excel 数式のパーサ (precedence climbing)。
 *
 * 優先順位 (低い → 高い):
 *   1. 比較演算子  =  <>  <  >  <=  >=
 *   2. 文字列連結   &
 *   3. 加減        +  -
 *   4. 乗除        *  /
 *   5. 累乗        ^   (右結合)
 *   6. 単項        -  +
 *   7. パーセント   %   (後置)
 *   8. 範囲        :
 */
export type Node = {
    kind: 'number';
    value: number;
} | {
    kind: 'string';
    value: string;
} | {
    kind: 'boolean';
    value: boolean;
} | {
    kind: 'error';
    code: string;
} | {
    kind: 'ref';
    ref: string;
    sheet?: string;
    book?: string;
} | {
    kind: 'range';
    from: string;
    to: string;
    sheet?: string;
    book?: string;
} | {
    kind: 'name';
    name: string;
} | {
    kind: 'structured';
    table: string;
    selector: string;
} | {
    kind: 'array';
    rows: Node[][];
} | {
    kind: 'spill';
    ref: Node;
} | {
    kind: 'implicit';
    expr: Node;
} | {
    kind: 'missing';
} | {
    kind: 'func';
    name: string;
    args: Node[];
} | {
    kind: 'apply';
    callee: Node;
    args: Node[];
} | {
    kind: 'unary';
    op: '-' | '+';
    expr: Node;
} | {
    kind: 'percent';
    expr: Node;
} | {
    kind: 'binary';
    op: string;
    left: Node;
    right: Node;
};
export declare class ParseError extends Error {
    readonly pos: number;
    constructor(message: string, pos: number);
}
export declare function parseFormula(input: string): Node;
