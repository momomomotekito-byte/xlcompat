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
import { tokenize } from './tokenizer.js';
export class ParseError extends Error {
    pos;
    constructor(message, pos) {
        super(message);
        this.pos = pos;
    }
}
const BINARY_PREC = {
    '=': 1,
    '<>': 1,
    '<': 1,
    '>': 1,
    '<=': 1,
    '>=': 1,
    '&': 2,
    '+': 3,
    '-': 3,
    '*': 4,
    '/': 4,
    '^': 5,
};
// Excel の累乗は左結合: =2^3^2 は (2^3)^2 = 64
const RIGHT_ASSOC = new Set();
class Parser {
    pos = 0;
    tokens;
    constructor(tokens) {
        this.tokens = tokens;
    }
    peek() {
        return this.tokens[this.pos];
    }
    next() {
        return this.tokens[this.pos++];
    }
    expect(type, value) {
        const t = this.peek();
        if (t.type !== type || (value !== undefined && t.value !== value)) {
            throw new ParseError(`Expected ${type}${value ? ` '${value}'` : ''} but got ${t.type} '${t.value}'`, t.pos);
        }
        return this.next();
    }
    parse() {
        const node = this.parseExpression(1);
        this.expect('eof');
        return node;
    }
    parseExpression(minPrec) {
        let left = this.parseUnary();
        for (;;) {
            const t = this.peek();
            if (t.type !== 'op')
                break;
            const prec = BINARY_PREC[t.value];
            if (prec === undefined || prec < minPrec)
                break;
            this.next();
            const nextMin = RIGHT_ASSOC.has(t.value) ? prec : prec + 1;
            const right = this.parseExpression(nextMin);
            left = { kind: 'binary', op: t.value, left, right };
        }
        return left;
    }
    parseUnary() {
        const t = this.peek();
        if (t.type === 'op' && (t.value === '-' || t.value === '+')) {
            this.next();
            return { kind: 'unary', op: t.value, expr: this.parseUnary() };
        }
        // 暗黙の交差: @A1:B3 は範囲全体に @ をかける (@ は範囲より弱い)
        if (t.type === 'op' && t.value === '@') {
            this.next();
            return { kind: 'implicit', expr: this.parseUnary() };
        }
        return this.parsePostfix();
    }
    parsePostfix() {
        let node = this.parsePrimary();
        for (;;) {
            const t = this.peek();
            if (t.type === 'op' && t.value === '%') {
                this.next();
                node = { kind: 'percent', expr: node };
                continue;
            }
            // スピル演算子: ref の直後の # のみ (構造化参照の [#All] は括弧内で消費済み)
            if (t.type === 'op' && t.value === '#' && node.kind === 'ref') {
                this.next();
                node = { kind: 'spill', ref: node };
                continue;
            }
            // 関数値の適用: LAMBDA(...)(...) / 名前付き LAMBDA
            if (t.type === 'lparen') {
                this.next();
                const args = [];
                if (this.peek().type !== 'rparen') {
                    for (;;) {
                        args.push(this.parseExpression(1));
                        if (this.peek().type === 'comma') {
                            this.next();
                            continue;
                        }
                        break;
                    }
                }
                this.expect('rparen');
                node = { kind: 'apply', callee: node, args };
                continue;
            }
            break;
        }
        return node;
    }
    parsePrimary() {
        const t = this.next();
        switch (t.type) {
            case 'number':
                return { kind: 'number', value: Number(t.value) };
            case 'string':
                return { kind: 'string', value: t.value };
            case 'boolean':
                return { kind: 'boolean', value: t.value === 'TRUE' };
            case 'error':
                return { kind: 'error', code: t.value };
            case 'lparen': {
                const inner = this.parseExpression(1);
                this.expect('rparen');
                return inner;
            }
            case 'lbrace':
                return this.parseArrayConstant();
            case 'ref':
                return this.parseRefTail(t.value);
            case 'lbracket': {
                // 外部ブック参照: [Book1.xlsx]Sheet1!A1
                const bookTok = this.next();
                if (bookTok.type !== 'name' && bookTok.type !== 'number' && bookTok.type !== 'string') {
                    throw new ParseError(`Expected workbook name after '[' but got ${bookTok.type}`, bookTok.pos);
                }
                this.expect('rbracket');
                let sheetName;
                if (this.peek().type === 'name')
                    sheetName = this.next().value;
                if (this.peek().type === 'op' && this.peek().value === '!')
                    this.next();
                const refTok = this.expect('ref');
                return this.parseRefTail(refTok.value, sheetName, bookTok.value);
            }
            case 'name': {
                // シート修飾: Sheet1!A1 / 'My Sheet'!A1
                if (this.peek().type === 'op' && this.peek().value === '!') {
                    this.next();
                    const refTok = this.next();
                    if (refTok.type !== 'ref') {
                        throw new ParseError(`Expected cell reference after '!' but got ${refTok.type}`, refTok.pos);
                    }
                    // '[Book 1.xlsx]Sheet 1'!A1 のようにクォート内にブック名とシート名が入る場合を分解する
                    let sheetName = t.value;
                    let book;
                    const m = /^\[([^\]]+)\](.*)$/.exec(t.value);
                    if (m) {
                        book = m[1];
                        sheetName = m[2];
                    }
                    return this.parseRefTail(refTok.value, sheetName, book);
                }
                // 構造化参照: Table1[Amount]
                if (this.peek().type === 'lbracket') {
                    return this.parseStructuredRef(t.value);
                }
                // 関数呼び出し?
                if (this.peek().type === 'lparen') {
                    return this.parseFuncCall(t.value);
                }
                return { kind: 'name', name: t.value };
            }
            default:
                throw new ParseError(`Unexpected token ${t.type} '${t.value}'`, t.pos);
        }
    }
    /** 配列定数 {1,2;3,4}: 列はカンマ、行はセミコロン区切り */
    parseArrayConstant() {
        const rows = [];
        if (this.peek().type === 'rbrace') {
            this.next();
            return { kind: 'array', rows };
        }
        let row = [];
        for (;;) {
            row.push(this.parseExpression(1));
            const t = this.peek();
            if (t.type === 'comma') {
                this.next();
                if (t.value === ';') {
                    rows.push(row);
                    row = [];
                }
                continue;
            }
            if (t.type === 'rbrace') {
                this.next();
                break;
            }
            throw new ParseError(`Expected ',' or '}' in array constant but got ${t.type} '${t.value}'`, t.pos);
        }
        rows.push(row);
        return { kind: 'array', rows };
    }
    /** A1 の後ろに : が続けば範囲 */
    parseRefTail(first, sheet, book) {
        if (this.peek().type === 'lbracket') {
            return this.parseStructuredRef(first);
        }
        if (this.peek().type === 'op' && this.peek().value === ':') {
            this.next();
            const second = this.expect('ref');
            return { kind: 'range', from: first, to: second.value, sheet, book };
        }
        return { kind: 'ref', ref: first, sheet, book };
    }
    /**
     * Table1[Amount] / Table1[[#Headers],[Amount]] の [ ... ] 部分を読み、
     * 内側の生テキストを selector として保持する。
     */
    parseStructuredRef(table) {
        this.expect('lbracket');
        let depth = 1;
        const parts = [];
        while (depth > 0) {
            const t = this.next();
            if (t.type === 'eof') {
                throw new ParseError('Unterminated structured reference', t.pos);
            }
            if (t.type === 'lbracket') {
                depth++;
                parts.push('[');
            }
            else if (t.type === 'rbracket') {
                depth--;
                if (depth > 0)
                    parts.push(']');
            }
            else if (t.type === 'comma') {
                parts.push(',');
            }
            else {
                parts.push(t.value);
            }
        }
        return { kind: 'structured', table, selector: parts.join('') };
    }
    parseFuncCall(name) {
        this.expect('lparen');
        const args = [];
        if (this.peek().type !== 'rparen') {
            for (;;) {
                // 空引数 (SUM(1,,2) の真ん中など)
                if (this.peek().type === 'comma' || this.peek().type === 'rparen') {
                    args.push({ kind: 'missing' });
                }
                else {
                    args.push(this.parseExpression(1));
                }
                if (this.peek().type === 'comma') {
                    this.next();
                    continue;
                }
                break;
            }
        }
        this.expect('rparen');
        return { kind: 'func', name: name.toUpperCase(), args };
    }
}
export function parseFormula(input) {
    // 先頭の = は除去
    const src = input.startsWith('=') ? input.slice(1) : input;
    return new Parser(tokenize(src)).parse();
}
