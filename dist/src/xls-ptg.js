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
import { formatRef, parseRef } from './sheet.js';
// ---------------------------------------------------------------------------
// Ptg 識別子
// ---------------------------------------------------------------------------
export const PTG = {
    tAdd: 0x03,
    tSub: 0x04,
    tMul: 0x05,
    tDiv: 0x06,
    tPower: 0x07,
    tConcat: 0x08,
    tLT: 0x09,
    tLE: 0x0a,
    tEQ: 0x0b,
    tGE: 0x0c,
    tGT: 0x0d,
    tNE: 0x0e,
    tUplus: 0x12,
    tUminus: 0x13,
    tPercent: 0x14,
    tParen: 0x15,
    tStr: 0x17,
    tErr: 0x1c,
    tBool: 0x1d,
    tNum: 0x1f,
    tFuncVar: 0x22,
    tFuncVarV: 0x42,
    tRef: 0x24,
    tArea: 0x25,
    tRefV: 0x44,
    tAreaV: 0x45,
};
/**
 * Excel の関数インデックス (BIFF8)。
 * すべては網羅せず、よく使われるものだけを収録している。
 */
export const FUNCTION_IDS = {
    COUNT: 0,
    IF: 1,
    SUM: 4,
    AVERAGE: 5,
    MIN: 6,
    MAX: 7,
    ABS: 24,
    ROUND: 27,
    INDEX: 29,
    MATCH: 64,
    VLOOKUP: 102,
};
/** Excel のエラー名 -> BIFF8 のエラーコード。 */
export const ERROR_CODES = {
    '#NULL!': 0x00,
    '#DIV/0!': 0x07,
    '#VALUE!': 0x0f,
    '#REF!': 0x17,
    '#NAME?': 0x1d,
    '#NUM!': 0x24,
    '#N/A': 0x2a,
};
const BINARY_PTG = {
    '+': PTG.tAdd,
    '-': PTG.tSub,
    '*': PTG.tMul,
    '/': PTG.tDiv,
    '^': PTG.tPower,
    '&': PTG.tConcat,
    '<': PTG.tLT,
    '<=': PTG.tLE,
    '=': PTG.tEQ,
    '>=': PTG.tGE,
    '>': PTG.tGT,
    '<>': PTG.tNE,
};
// ---------------------------------------------------------------------------
// ヘルパー
// ---------------------------------------------------------------------------
function u16(v) {
    const b = Buffer.alloc(2);
    b.writeUInt16LE(v & 0xffff, 0);
    return b;
}
/** BIFF8 の 1 始まり座標 (仕様: 列 1 = 0x0001)。 */
function coord(ref) {
    const { row, col } = parseRef(ref);
    return { row: row + 1, col: col + 1 };
}
/** PtgStr (0x17) の文字列本体: cch(1) + flags(1) + chars。 */
function strPayload(s) {
    if (s.length > 0xff)
        return null;
    let latin = true;
    for (let i = 0; i < s.length; i++) {
        if (s.charCodeAt(i) > 0xff) {
            latin = false;
            break;
        }
    }
    const chars = Buffer.alloc(latin ? s.length : s.length * 2);
    for (let i = 0; i < s.length; i++) {
        if (latin)
            chars[i] = s.charCodeAt(i);
        else
            chars.writeUInt16LE(s.charCodeAt(i), i * 2);
    }
    return Buffer.concat([Buffer.from([s.length & 0xff, latin ? 0x00 : 0x01]), chars]);
}
// ---------------------------------------------------------------------------
// エンコード
// ---------------------------------------------------------------------------
function encodeNode(node, valueMode) {
    switch (node.kind) {
        case 'number': {
            if (!Number.isFinite(node.value))
                return null;
            const b = Buffer.alloc(9);
            b.writeUInt8(PTG.tNum, 0);
            b.writeDoubleLE(node.value, 1);
            return [b];
        }
        case 'string': {
            const payload = strPayload(node.value);
            if (payload === null)
                return null;
            return [Buffer.concat([Buffer.from([PTG.tStr]), payload])];
        }
        case 'boolean':
            return [Buffer.from([PTG.tBool, node.value ? 1 : 0])];
        case 'error': {
            const code = ERROR_CODES[node.code];
            if (code === undefined)
                return null;
            return [Buffer.from([PTG.tErr, code])];
        }
        case 'ref': {
            if (node.sheet !== undefined)
                return null; // 3D 参照は未対応
            const { row, col } = coord(node.ref);
            return [Buffer.concat([Buffer.from([valueMode ? PTG.tRefV : PTG.tRef]), u16(row), u16(col)])];
        }
        case 'range': {
            if (node.sheet !== undefined)
                return null;
            const a = coord(node.from);
            const b = coord(node.to);
            return [
                Buffer.concat([
                    Buffer.from([valueMode ? PTG.tAreaV : PTG.tArea]),
                    u16(a.row),
                    u16(b.row),
                    u16(a.col),
                    u16(b.col),
                ]),
            ];
        }
        case 'func': {
            const id = FUNCTION_IDS[node.name];
            if (id === undefined)
                return null;
            if (node.args.length > 0xff)
                return null;
            const args = [];
            for (const arg of node.args) {
                const encoded = encodeNode(arg, valueMode);
                if (encoded === null)
                    return null;
                args.push(...encoded);
            }
            return [
                Buffer.concat([
                    Buffer.from([valueMode ? PTG.tFuncVarV : PTG.tFuncVar]),
                    u16(id),
                    Buffer.from([node.args.length]),
                    ...args,
                ]),
            ];
        }
        case 'unary': {
            const inner = encodeNode(node.expr, valueMode);
            if (inner === null)
                return null;
            return [Buffer.from([node.op === '-' ? PTG.tUminus : PTG.tUplus]), ...inner];
        }
        case 'percent': {
            const inner = encodeNode(node.expr, valueMode);
            if (inner === null)
                return null;
            return [Buffer.from([PTG.tPercent]), ...inner];
        }
        case 'binary': {
            const op = BINARY_PTG[node.op];
            if (op === undefined)
                return null;
            const left = encodeNode(node.left, valueMode);
            if (left === null)
                return null;
            const right = encodeNode(node.right, valueMode);
            if (right === null)
                return null;
            return [Buffer.from([op]), ...left, ...right];
        }
        case 'name':
        case 'missing':
        case 'apply':
            return null;
    }
}
/**
 * AST を Ptg 列へ変換する。未対応なら null。
 * @param valueMode true なら参照系を V クラス (tRefV/tAreaV/tFuncVarV) にする。
 */
export function encodePtgs(node, valueMode = false) {
    const parts = encodeNode(node, valueMode);
    return parts === null ? null : Buffer.concat(parts);
}
// ---------------------------------------------------------------------------
// デコーダ (rgce -> AST)
// ---------------------------------------------------------------------------
const ERROR_NAMES = Object.fromEntries(Object.entries(ERROR_CODES).map(([name, code]) => [code, name]));
const FUNC_BY_ID = Object.fromEntries(Object.entries(FUNCTION_IDS).map(([name, id]) => [id, name]));
const BINARY_BY_PTG = {
    [PTG.tAdd]: '+',
    [PTG.tSub]: '-',
    [PTG.tMul]: '*',
    [PTG.tDiv]: '/',
    [PTG.tPower]: '^',
    [PTG.tConcat]: '&',
    [PTG.tLT]: '<',
    [PTG.tLE]: '<=',
    [PTG.tEQ]: '=',
    [PTG.tGE]: '>=',
    [PTG.tGT]: '>',
    [PTG.tNE]: '<>',
};
/** Ptg 列を AST に戻す。 */
export function decodePtgs(rgce) {
    return decodePtg({ buf: rgce, pos: 0 });
}
function decodePtg(c) {
    const id = c.buf.readUInt8(c.pos);
    c.pos += 1;
    const u16 = () => {
        const v = c.buf.readUInt16LE(c.pos);
        c.pos += 2;
        return v;
    };
    switch (id) {
        case PTG.tNum: {
            const value = c.buf.readDoubleLE(c.pos);
            c.pos += 8;
            return { kind: 'number', value };
        }
        case PTG.tStr: {
            const cch = c.buf.readUInt8(c.pos);
            const flags = c.buf.readUInt8(c.pos + 1);
            c.pos += 2;
            let value;
            if (flags & 0x01) {
                value = c.buf.subarray(c.pos, c.pos + cch * 2).toString('utf16le');
                c.pos += cch * 2;
            }
            else {
                value = c.buf.subarray(c.pos, c.pos + cch).toString('latin1');
                c.pos += cch;
            }
            return { kind: 'string', value };
        }
        case PTG.tBool: {
            const value = c.buf.readUInt8(c.pos) !== 0;
            c.pos += 1;
            return { kind: 'boolean', value };
        }
        case PTG.tErr: {
            const code = c.buf.readUInt8(c.pos);
            c.pos += 1;
            return { kind: 'error', code: ERROR_NAMES[code] ?? '#VALUE!' };
        }
        case PTG.tRef:
        case PTG.tRefV: {
            const row = u16() - 1;
            const col = u16() - 1;
            return { kind: 'ref', ref: formatRef(col, row) };
        }
        case PTG.tArea:
        case PTG.tAreaV: {
            const row1 = u16() - 1;
            const row2 = u16() - 1;
            const col1 = u16() - 1;
            const col2 = u16() - 1;
            return { kind: 'range', from: formatRef(col1, row1), to: formatRef(col2, row2) };
        }
        case PTG.tFuncVar:
        case PTG.tFuncVarV: {
            const fnId = u16();
            const argc = c.buf.readUInt8(c.pos);
            c.pos += 1;
            const fnArgs = [];
            for (let i = 0; i < argc; i++)
                fnArgs.push(decodePtg(c));
            return { kind: 'func', name: FUNC_BY_ID[fnId] ?? `FN_${fnId}`, args: fnArgs };
        }
        case PTG.tParen:
            return decodePtg(c);
        case PTG.tPercent:
            return { kind: 'percent', expr: decodePtg(c) };
        case PTG.tUplus:
            return { kind: 'unary', op: '+', expr: decodePtg(c) };
        case PTG.tUminus:
            return { kind: 'unary', op: '-', expr: decodePtg(c) };
        default: {
            const op = BINARY_BY_PTG[id];
            if (op === undefined)
                throw new Error(`unknown Ptg: 0x${id.toString(16)}`);
            return { kind: 'binary', op, left: decodePtg(c), right: decodePtg(c) };
        }
    }
}
