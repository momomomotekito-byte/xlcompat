/**
 * AST (parser.ts の Node) を Excel 数式文字列へ戻すシリアライザ。
 *
 * - 先頭の "=" は付けない（呼び出し側が付ける）。
 * - 演算子の優先順位を考慮し、再パースで同じ AST になる最小限の括弧だけを付ける。
 * - 文字列は "..."、内部の " は "" にエスケープする。
 */
/** parser.ts の BINARY_PREC と同じ優先順位。 */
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
// 単項演算子は累乗より強く、パーセントより弱い（parser の構造に合わせる）。
const UNARY_PREC = 6;
const PERCENT_PREC = 7;
const ATOM_PREC = 10;
function precOf(node) {
    switch (node.kind) {
        case 'binary':
            return BINARY_PREC[node.op] ?? 0;
        case 'unary':
            return UNARY_PREC;
        case 'percent':
            return PERCENT_PREC;
        default:
            return ATOM_PREC;
    }
}
/** シート名が安全にそのまま書けるか判定し、必要なら '...' でクォートする。 */
function quoteSheet(sheet) {
    const isIdentifier = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet);
    const looksLikeRef = /^\$?[A-Za-z]{1,3}\$?[0-9]+$/.test(sheet);
    const isBoolean = /^(TRUE|FALSE)$/i.test(sheet);
    if (isIdentifier && !looksLikeRef && !isBoolean)
        return sheet;
    return "'" + sheet.replace(/'/g, "''") + "'";
}
function prefixSheet(sheet) {
    return sheet === undefined ? '' : quoteSheet(sheet) + '!';
}
function prefixBook(book) {
    return book === undefined ? '' : `[${book}]`;
}
/** 外部ブック参照の接頭辞。空白などがあれば '[book]sheet' 全体をクォートする。 */
function prefixRef(book, sheet) {
    if (book === undefined)
        return prefixSheet(sheet);
    const inner = `[${book}]${sheet ?? ''}`;
    if (/[\s'!\[\]:*?/\\]/.test(sheet ?? '') || /\s/.test(book)) {
        return `'${inner.replace(/'/g, "''")}'!`;
    }
    return `${inner}!`;
}
/** 数値を Excel が再トークン化できる表記にする。 */
function serializeNumber(value) {
    if (!Number.isFinite(value)) {
        // パーサ由来では通常発生しないが、安全側で 0 系の表記にしない。
        return value > 0 ? '1E+308' : value < 0 ? '-1E+308' : '0';
    }
    return String(value);
}
/**
 * 子ノードを親の優先順位に応じて括弧付けして出力する。
 * 左結合の演算子なので、同じ優先順位の右の子だけは括弧が必要。
 */
function wrap(node, parentPrec, isRight) {
    const text = serializeNode(node);
    const p = precOf(node);
    const needsParens = p < parentPrec || (p === parentPrec && isRight && node.kind === 'binary');
    return needsParens ? `(${text})` : text;
}
function serializeNode(node) {
    switch (node.kind) {
        case 'number':
            return serializeNumber(node.value);
        case 'string':
            return '"' + node.value.replace(/"/g, '""') + '"';
        case 'boolean':
            return node.value ? 'TRUE' : 'FALSE';
        case 'error':
            return node.code;
        case 'ref':
            return prefixRef(node.book, node.sheet) + node.ref;
        case 'range':
            return prefixRef(node.book, node.sheet) + node.from + ':' + node.to;
        case 'name':
            return node.name;
        case 'structured':
            return `${node.table}[${node.selector}]`;
        case 'array':
            return '{' + node.rows.map((row) => row.map(serializeNode).join(',')).join(';') + '}';
        case 'spill':
            return serializeNode(node.ref) + '#';
        case 'implicit':
            return '@' + wrap(node.expr, UNARY_PREC, false);
        case 'missing':
            return '';
        case 'func':
            return node.name + '(' + node.args.map(serializeNode).join(',') + ')';
        case 'apply':
            return serializeNode(node.callee) + '(' + node.args.map(serializeNode).join(',') + ')';
        case 'unary':
            return node.op + wrap(node.expr, UNARY_PREC, false);
        case 'percent':
            return wrap(node.expr, PERCENT_PREC, false) + '%';
        case 'binary': {
            const prec = precOf(node);
            return wrap(node.left, prec, false) + node.op + wrap(node.right, prec, true);
        }
    }
}
export function serializeFormula(node) {
    return serializeNode(node);
}
