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
export class TokenizeError extends Error {
    pos;
    constructor(message, pos) {
        super(message);
        this.pos = pos;
    }
}
// sticky 正規表現はモジュールスコープで1度だけコンパイルする。
// exec の直前に必ず lastIndex を設定する (同期処理なので共有状態でも安全)。
const REF_RE = /\$?[A-Za-z]{1,3}\$?[0-9]+/y;
const NUMBER_RE = /(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y;
/** Excel の既知のエラーリテラル (長い順に一致させる) */
const ERROR_LITERALS = [
    '#GETTING_DATA', '#DIV/0!', '#NULL!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A',
    '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#CONNECT!', '#BUSY!', '#UNKNOWN!', '#PYTHON!',
].sort((a, b) => b.length - a.length);
const NAME_RUN_RE = /[A-Za-z0-9_.\\\u00A0-\uFFFF]+/y;
// 単一文字判定用 (g/y なし。slice せず 1 文字に対して使う)。
const NAME_START_RE = /^[A-Za-z_\\\u00A0-\uFFFF]/;
const NAME_PART_RE = /^[A-Za-z0-9_.\\\u00A0-\uFFFF]/;
function isAsciiLetter(ch) {
    return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');
}
function isDigit(ch) {
    return ch >= '0' && ch <= '9';
}
export function tokenize(input) {
    const tokens = [];
    const len = input.length;
    let i = 0;
    const push = (type, value, pos) => {
        tokens.push({ type, value, pos });
    };
    while (i < len) {
        const ch = input[i];
        // 空白は無視
        if (ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n') {
            i++;
            continue;
        }
        // 文字列
        if (ch === '"') {
            const start = i;
            i++;
            let out = '';
            let closed = false;
            while (i < len) {
                if (input[i] === '"') {
                    if (input[i + 1] === '"') {
                        out += '"';
                        i += 2;
                        continue;
                    }
                    i++;
                    closed = true;
                    break;
                }
                out += input[i];
                i++;
            }
            if (!closed)
                throw new TokenizeError('Unterminated string literal', start);
            push('string', out, start);
            continue;
        }
        // エラーリテラル (#N/A, #VALUE! など)
        if (ch === '#') {
            // 既知のリテラルだけを一致させる (#NUM!/2 の / を飲み込まないため)
            const rest = input.slice(i, i + 24).toUpperCase();
            const literal = ERROR_LITERALS.find((l) => rest.startsWith(l));
            if (literal) {
                push('error', literal, i);
                i += literal.length;
            }
            else {
                // 構造化参照の [#All] などは 1 文字のトークンとして流す
                push('op', '#', i);
                i++;
            }
            continue;
        }
        // クォートされたシート名 ('My Sheet'!A1)
        if (ch === "'") {
            const start = i;
            i++;
            let out = '';
            while (i < len) {
                if (input[i] === "'") {
                    if (input[i + 1] === "'") {
                        out += "'";
                        i += 2;
                        continue;
                    }
                    i++;
                    break;
                }
                out += input[i];
                i++;
            }
            push('name', out, start);
            continue;
        }
        // 数値
        if (isDigit(ch) || ch === '.') {
            NUMBER_RE.lastIndex = i;
            const numMatch = NUMBER_RE.exec(input);
            if (numMatch) {
                push('number', numMatch[0], i);
                i += numMatch[0].length;
                continue;
            }
        }
        // 参照 (A1 形式) か名前
        if (isAsciiLetter(ch) || ch === '$' || ch === '_') {
            REF_RE.lastIndex = i;
            const refMatch = REF_RE.exec(input);
            // 参照は「$ または 列+行」が完全に続いているもの。直後が識別子文字・数字・'(' なら名前/関数扱い。
            const after = input[i + (refMatch ? refMatch[0].length : 0)] ?? ' ';
            if (refMatch && after !== '(' && !NAME_PART_RE.test(after) && !isDigit(after)) {
                push('ref', refMatch[0].toUpperCase(), i);
                i += refMatch[0].length;
                continue;
            }
            // 名前
            if (NAME_START_RE.test(ch)) {
                const start = i;
                NAME_RUN_RE.lastIndex = i;
                const run = NAME_RUN_RE.exec(input)[0];
                i += run.length;
                const up = run.toUpperCase();
                if (up === 'TRUE' || up === 'FALSE') {
                    push('boolean', up, start);
                }
                else {
                    push('name', run, start);
                }
                continue;
            }
        }
        // 2 文字演算子
        if (ch === '<' || ch === '>') {
            const next = input[i + 1];
            if (ch === '<' && (next === '=' || next === '>')) {
                push('op', ch + next, i);
                i += 2;
                continue;
            }
            if (ch === '>' && next === '=') {
                push('op', '>=', i);
                i += 2;
                continue;
            }
        }
        // 1 文字
        if ('+-*/^&%:=<>!@'.includes(ch)) {
            push('op', ch, i);
            i++;
            continue;
        }
        if (ch === '(') {
            push('lparen', ch, i);
            i++;
            continue;
        }
        if (ch === ')') {
            push('rparen', ch, i);
            i++;
            continue;
        }
        if (ch === '[') {
            push('lbracket', ch, i);
            i++;
            continue;
        }
        if (ch === ']') {
            push('rbracket', ch, i);
            i++;
            continue;
        }
        if (ch === '{') {
            push('lbrace', ch, i);
            i++;
            continue;
        }
        if (ch === '}') {
            push('rbrace', ch, i);
            i++;
            continue;
        }
        if (ch === ',' || ch === ';') {
            push('comma', ch, i);
            i++;
            continue;
        }
        throw new TokenizeError(`Unexpected character ${JSON.stringify(ch)}`, i);
    }
    push('eof', '', i);
    return tokens;
}
