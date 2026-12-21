/**
 * 最小限の .xlsb (Excel バイナリブック / BIFF12) ライター。
 *
 * - ZIP は Node の zlib (deflateRaw) だけで組む (ローカル/セントラル/EOCD 自前)
 * - 各 .bin は「ID (1-2 バイト) + 可変長データ長 + データ」の BIFF12 レコード列
 * - 数値・文字列 (共有文字列)・真偽値・エラーを書き出す
 * - 数式セルは BrtFmla* レコード (結果値 + rgce) として書き出す
 * - readXlsb / readXlsbBuffer で読み戻せることを目標とする
 *
 * 外部依存なし。
 */
import { deflateRawSync } from 'node:zlib';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { parseRef } from './sheet.js';
import { XlError } from './value.js';
import { parseFormula } from './parser.js';
import { ERROR_CODES, FUNCTION_IDS, PTG } from './xls-ptg.js';
// ---------------------------------------------------------------------------
// BIFF12 レコード
// ---------------------------------------------------------------------------
const BRT_ROW_HDR = 0x0000;
const BRT_CELL_ERROR = 0x0003;
const BRT_CELL_BOOL = 0x0004;
const BRT_CELL_REAL = 0x0005;
const BRT_CELL_ISST = 0x0007;
const BRT_FMLA_STRING = 0x0008;
const BRT_FMLA_NUM = 0x0009;
const BRT_FMLA_BOOL = 0x000a;
const BRT_FMLA_ERROR = 0x000b;
const BRT_SST_ITEM = 0x0013;
const BRT_BEGIN_SHEET = 0x0081;
const BRT_END_SHEET = 0x0082;
const BRT_BEGIN_BOOK = 0x0083;
const BRT_END_BOOK = 0x0084;
const BRT_BEGIN_BUNDLE_SHS = 0x008f;
const BRT_END_BUNDLE_SHS = 0x0090;
const BRT_WB_PROP = 0x0099;
const BRT_BUNDLE_SH = 0x009c;
const BRT_BEGIN_SST = 0x009f;
const BRT_END_SST = 0x00a0;
/** 可変長データ長 (7 ビットずつ、MSB が継続フラグ)。 */
function varint(n) {
    const bytes = [];
    do {
        let b = n & 0x7f;
        n = Math.floor(n / 128);
        if (n > 0)
            b |= 0x80;
        bytes.push(b);
    } while (n > 0);
    return Buffer.from(bytes);
}
/** レコード ID (0x80 未満は 1 バイト、それ以上は 0x80 継続の 2 バイト)。 */
function recordId(id) {
    if (id < 0x80)
        return Buffer.from([id]);
    return Buffer.from([(id & 0x7f) | 0x80, (id >> 7) & 0x7f]);
}
/** 1 レコード: ID + 可変長長さ + データ。 */
function record(id, data = Buffer.alloc(0)) {
    return Buffer.concat([recordId(id), varint(data.length), data]);
}
/** XLWideString: 4 バイト文字数 + UTF-16LE。 */
function wide(text) {
    const len = Buffer.alloc(4);
    len.writeUInt32LE(text.length, 0);
    return Buffer.concat([len, Buffer.from(text, 'utf16le')]);
}
/** セルヘッダー: 列番号 (4) + スタイル参照 (4)。 */
function cellHeader(col) {
    const b = Buffer.alloc(8);
    b.writeUInt32LE(col, 0);
    return b;
}
// ---------------------------------------------------------------------------
// セルデータ
// ---------------------------------------------------------------------------
/** BErr: エラー値を 1 バイトのコードに変換する。 */
function errorCode(code) {
    const map = {
        '#NULL!': 0x00,
        '#DIV/0!': 0x07,
        '#VALUE!': 0x0f,
        '#REF!': 0x17,
        '#NAME?': 0x1d,
        '#NUM!': 0x24,
        '#N/A': 0x2a,
        '#SPILL!': 0x0f,
    };
    return map[code] ?? 0x0f;
}
/** 1 セル分のレコードを組み立てる (共有文字列の索引は事前に解決済み)。 */
function cellRecord(col, value, sharedIndex) {
    if (value === null)
        return null;
    if (typeof value === 'number') {
        const num = Buffer.alloc(8);
        num.writeDoubleLE(value, 0);
        return record(BRT_CELL_REAL, Buffer.concat([cellHeader(col), num]));
    }
    if (typeof value === 'string') {
        const idx = sharedIndex.get(value) ?? 0;
        const ref = Buffer.alloc(4);
        ref.writeUInt32LE(idx, 0);
        return record(BRT_CELL_ISST, Buffer.concat([cellHeader(col), ref]));
    }
    if (typeof value === 'boolean') {
        return record(BRT_CELL_BOOL, Buffer.concat([cellHeader(col), Buffer.from([value ? 1 : 0])]));
    }
    if (value instanceof XlError) {
        return record(BRT_CELL_ERROR, Buffer.concat([cellHeader(col), Buffer.from([errorCode(value.code)])]));
    }
    return null;
}
// ---------------------------------------------------------------------------
// 数式トークン列 (rgce) のエンコード
//
// XLSB のセル参照は 行 4 + 列 2 バイト (0 始まり)。相対/絶対フラグは
// 行フィールドの bit31 / 列フィールドの bit14 に置く。
// ---------------------------------------------------------------------------
const PTG_MISS_ARG = 0x16;
const ROW_REL_FLAG = 0x80000000;
const COL_REL_FLAG = 0x4000;
function u16(v) {
    const b = Buffer.alloc(2);
    b.writeUInt16LE(v & 0xffff, 0);
    return b;
}
/** "A1" / "$A$1" 形式の参照を 行フィールド(4) と 列フィールド(2) に分ける。 */
function locFields(ref) {
    const { row, col } = parseRef(ref);
    const m = /^(\$?)([A-Za-z]+)(\$?)([0-9]+)$/.exec(ref);
    const colRel = m === null || m[1] !== '$';
    const rowRel = m === null || m[3] !== '$';
    const rowBuf = Buffer.alloc(4);
    rowBuf.writeUInt32LE((row | (rowRel ? ROW_REL_FLAG : 0)) >>> 0, 0);
    const colBuf = Buffer.alloc(2);
    colBuf.writeUInt16LE(col | (colRel ? COL_REL_FLAG : 0), 0);
    return { row: rowBuf, col: colBuf };
}
/** "A1" / "$A$1" 形式の参照を 行(4) + 列(2) に変換する。 */
function refLoc(ref) {
    const { row, col } = locFields(ref);
    return Buffer.concat([row, col]);
}
/** PtgStr の文字列本体: cch(1) + flags(1) + chars。 */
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
function encodeNode(node) {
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
            if (node.sheet !== undefined || node.book !== undefined)
                return null;
            return [Buffer.concat([Buffer.from([PTG.tRef]), refLoc(node.ref)])];
        }
        case 'range': {
            if (node.sheet !== undefined || node.book !== undefined)
                return null;
            // XLSB の RgceArea: rowFirst(4), rowLast(4), colFirst(2), colLast(2)
            const from = locFields(node.from);
            const to = locFields(node.to);
            return [
                Buffer.concat([Buffer.from([PTG.tArea]), from.row, to.row, from.col, to.col]),
            ];
        }
        case 'func': {
            const id = FUNCTION_IDS[node.name];
            if (id === undefined || node.args.length > 0xff)
                return null;
            const args = [];
            for (const arg of node.args) {
                const encoded = encodeNode(arg);
                if (encoded === null)
                    return null;
                args.push(...encoded);
            }
            // XLSB の PtgFuncVar: ptg + argc(1) + iftab(2) + 引数列
            return [
                Buffer.concat([
                    Buffer.from([PTG.tFuncVar, node.args.length]),
                    u16(id),
                    ...args,
                ]),
            ];
        }
        case 'unary': {
            const inner = encodeNode(node.expr);
            if (inner === null)
                return null;
            return [Buffer.from([node.op === '-' ? PTG.tUminus : PTG.tUplus]), ...inner];
        }
        case 'percent': {
            const inner = encodeNode(node.expr);
            if (inner === null)
                return null;
            return [Buffer.from([PTG.tPercent]), ...inner];
        }
        case 'binary': {
            const op = BINARY_PTG[node.op];
            if (op === undefined)
                return null;
            const left = encodeNode(node.left);
            if (left === null)
                return null;
            const right = encodeNode(node.right);
            if (right === null)
                return null;
            return [Buffer.from([op]), ...left, ...right];
        }
        case 'missing':
            return [Buffer.from([PTG_MISS_ARG])];
        case 'name':
        case 'structured':
        case 'array':
        case 'spill':
        case 'implicit':
        case 'apply':
            return null;
    }
}
/** AST を XLSB の rgce に変換する。未対応なら null。 */
function encodeXlsbPtgs(node) {
    const parts = encodeNode(node);
    return parts === null ? null : Buffer.concat(parts);
}
/** 数式セルの BrtFmla* レコード。数式を書けない場合は null。 */
function formulaRecord(col, value, formula) {
    let node;
    try {
        node = parseFormula(formula);
    }
    catch {
        return null;
    }
    const ptgs = encodeXlsbPtgs(node);
    if (ptgs === null)
        return null;
    const tail = Buffer.alloc(6); // grbit (2) + cce (4)
    tail.writeUInt32LE(ptgs.length, 2);
    const head = cellHeader(col);
    // BrtFmla* は結果値を必ず持つため、キャッシュ値が無いセルは数式を諦めて
    // 値レコード (この場合は空セル) として書く。null を 0 に化けさせない。
    if (typeof value === 'number') {
        if (!Number.isFinite(value))
            return null;
        const num = Buffer.alloc(8);
        num.writeDoubleLE(value, 0);
        return record(BRT_FMLA_NUM, Buffer.concat([head, num, tail, ptgs]));
    }
    if (typeof value === 'string') {
        return record(BRT_FMLA_STRING, Buffer.concat([head, wide(value), tail, ptgs]));
    }
    if (typeof value === 'boolean') {
        return record(BRT_FMLA_BOOL, Buffer.concat([head, Buffer.from([value ? 1 : 0]), tail, ptgs]));
    }
    if (value instanceof XlError) {
        return record(BRT_FMLA_ERROR, Buffer.concat([head, Buffer.from([errorCode(value.code)]), tail, ptgs]));
    }
    return null;
}
/** シートのセルを (行, 列) 昇順でレコード化し、BrtBeginSheet/BrtEndSheet で挟む。 */
function sheetBin(sheet, sharedIndex) {
    const rows = new Map();
    const byKey = new Map();
    for (const [ref, value] of sheet.cellEntries()) {
        const { col, row } = parseRef(ref);
        const cell = { col, value };
        const list = rows.get(row);
        if (list)
            list.push(cell);
        else
            rows.set(row, [cell]);
        byKey.set(`${row}:${col}`, cell);
    }
    // 値を持たない数式セルも書き出すため、数式エントリを統合する。
    for (const [ref, formula] of sheet.formulaEntries()) {
        const { col, row } = parseRef(ref);
        const key = `${row}:${col}`;
        const existing = byKey.get(key);
        if (existing) {
            existing.formula = formula;
        }
        else {
            const cell = { col, value: sheet.get(ref), formula };
            const list = rows.get(row);
            if (list)
                list.push(cell);
            else
                rows.set(row, [cell]);
            byKey.set(key, cell);
        }
    }
    const parts = [record(BRT_BEGIN_SHEET)];
    for (const row of [...rows.keys()].sort((a, b) => a - b)) {
        const header = Buffer.alloc(4);
        header.writeUInt32LE(row, 0);
        parts.push(record(BRT_ROW_HDR, header));
        const cells = rows.get(row);
        cells.sort((a, b) => a.col - b.col);
        for (const cell of cells) {
            const rec = (cell.formula !== undefined
                ? formulaRecord(cell.col, cell.value, cell.formula)
                : null) ?? cellRecord(cell.col, cell.value, sharedIndex);
            if (rec)
                parts.push(rec);
        }
    }
    parts.push(record(BRT_END_SHEET));
    return Buffer.concat(parts);
}
function workbookBin(workbook) {
    const names = workbook.sheetNames();
    const prop = Buffer.alloc(12);
    prop.writeUInt32LE(workbook.date1904 ? 0x01 : 0x00, 0); // dwFlags
    const bundleSheets = [];
    names.forEach((name, i) => {
        const head = Buffer.alloc(8);
        head.writeUInt32LE(0, 0); // hsState (表示)
        head.writeUInt32LE(i + 1, 4); // iTabID
        bundleSheets.push(record(BRT_BUNDLE_SH, Buffer.concat([head, wide(`rId${i + 1}`), wide(name)])));
    });
    return Buffer.concat([
        record(BRT_BEGIN_BOOK),
        record(BRT_WB_PROP, prop),
        record(BRT_BEGIN_BUNDLE_SHS),
        ...bundleSheets,
        record(BRT_END_BUNDLE_SHS),
        record(BRT_END_BOOK),
    ]);
}
function sharedStringsBin(strings) {
    const begin = Buffer.alloc(8);
    begin.writeUInt32LE(strings.length, 0); // 総参照数
    begin.writeUInt32LE(strings.length, 4); // ユニーク数
    const parts = [record(BRT_BEGIN_SST, begin)];
    for (const text of strings) {
        // RichStr: フラグ 1 バイト (0 = プレーン) + XLWideString
        parts.push(record(BRT_SST_ITEM, Buffer.concat([Buffer.from([0]), wide(text)])));
    }
    parts.push(record(BRT_END_SST));
    return Buffer.concat(parts);
}
// ---------------------------------------------------------------------------
// CRC32 / ZIP
// ---------------------------------------------------------------------------
const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++)
            c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        table[n] = c >>> 0;
    }
    return table;
})();
function crc32(data) {
    let crc = 0xffffffff;
    for (let i = 0; i < data.length; i++) {
        crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
}
const DOS_TIME = 0;
const DOS_DATE = 0x21; // 1980-01-01
function buildZip(files) {
    const localChunks = [];
    const centralChunks = [];
    let offset = 0;
    for (const file of files) {
        const nameBuf = Buffer.from(file.name, 'utf8');
        const compressed = deflateRawSync(file.data);
        const crc = crc32(file.data);
        // ローカルファイルヘッダ 0x04034b50
        const local = Buffer.alloc(30);
        local.writeUInt32LE(0x04034b50, 0);
        local.writeUInt16LE(20, 4); // version needed
        local.writeUInt16LE(0x0800, 6); // UTF-8 フラグ
        local.writeUInt16LE(8, 8); // deflate
        local.writeUInt16LE(DOS_TIME, 10);
        local.writeUInt16LE(DOS_DATE, 12);
        local.writeUInt32LE(crc, 14);
        local.writeUInt32LE(compressed.length, 18);
        local.writeUInt32LE(file.data.length, 22);
        local.writeUInt16LE(nameBuf.length, 26);
        local.writeUInt16LE(0, 28); // extra length
        // セントラルディレクトリ 0x02014b50
        const central = Buffer.alloc(46);
        central.writeUInt32LE(0x02014b50, 0);
        central.writeUInt16LE(20, 4); // version made by
        central.writeUInt16LE(20, 6); // version needed
        central.writeUInt16LE(0x0800, 8);
        central.writeUInt16LE(8, 10);
        central.writeUInt16LE(DOS_TIME, 12);
        central.writeUInt16LE(DOS_DATE, 14);
        central.writeUInt32LE(crc, 16);
        central.writeUInt32LE(compressed.length, 20);
        central.writeUInt32LE(file.data.length, 24);
        central.writeUInt16LE(nameBuf.length, 28);
        central.writeUInt16LE(0, 30); // extra
        central.writeUInt16LE(0, 32); // comment
        central.writeUInt16LE(0, 34); // disk number
        central.writeUInt16LE(0, 36); // internal attrs
        central.writeUInt32LE(0, 38); // external attrs
        central.writeUInt32LE(offset, 42);
        localChunks.push(local, nameBuf, compressed);
        centralChunks.push(central, nameBuf);
        offset += 30 + nameBuf.length + compressed.length;
    }
    const centralBuf = Buffer.concat(centralChunks);
    // セントラルディレクトリ終端 (EOCD) 0x06054b50
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(0, 4); // disk
    eocd.writeUInt16LE(0, 6); // central dir disk
    eocd.writeUInt16LE(files.length, 8);
    eocd.writeUInt16LE(files.length, 10);
    eocd.writeUInt32LE(centralBuf.length, 12);
    eocd.writeUInt32LE(offset, 16);
    eocd.writeUInt16LE(0, 20); // comment length
    return Buffer.concat([...localChunks, centralBuf, eocd]);
}
// ---------------------------------------------------------------------------
// パッケージ
// ---------------------------------------------------------------------------
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
function contentTypesXml(sheetCount) {
    const overrides = [
        `<Override PartName="/xl/workbook.bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>`,
    ];
    for (let i = 1; i <= sheetCount; i++) {
        overrides.push(`<Override PartName="/xl/worksheets/sheet${i}.bin" ContentType="application/vnd.ms-excel.worksheet"/>`);
    }
    overrides.push(`<Override PartName="/xl/sharedStrings.bin" ContentType="application/vnd.ms-excel.sharedStrings"/>`);
    return (`${XML_DECL}` +
        `<Types xmlns="${CONTENT_TYPES_NS}">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>` +
        overrides.join('') +
        `</Types>`);
}
function rootRelsXml() {
    return (`${XML_DECL}` +
        `<Relationships xmlns="${RELS_NS}">` +
        `<Relationship Id="rId1" Type="${DOC_REL_NS}/officeDocument" Target="xl/workbook.bin"/>` +
        `</Relationships>`);
}
function workbookRelsXml(sheetCount) {
    const rels = [];
    for (let i = 1; i <= sheetCount; i++) {
        rels.push(`<Relationship Id="rId${i}" Type="${DOC_REL_NS}/worksheet" Target="worksheets/sheet${i}.bin"/>`);
    }
    rels.push(`<Relationship Id="rId${sheetCount + 1}" Type="${DOC_REL_NS}/sharedStrings" Target="sharedStrings.bin"/>`);
    return `${XML_DECL}<Relationships xmlns="${RELS_NS}">${rels.join('')}</Relationships>`;
}
// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------
/** Workbook を .xlsb のバイト列に変換する。 */
export function writeXlsbBuffer(workbook) {
    const names = workbook.sheetNames();
    // 共有文字列を先に収集 (出現順でユニーク化)
    const shared = [];
    const sharedIndex = new Map();
    const register = (text) => {
        if (sharedIndex.has(text))
            return;
        sharedIndex.set(text, shared.length);
        shared.push(text);
    };
    for (const name of names) {
        const sheet = workbook.getSheet(name);
        if (!sheet)
            continue;
        for (const [, value] of sheet.cellEntries()) {
            if (typeof value === 'string')
                register(value);
        }
    }
    const sheets = [];
    names.forEach((name, i) => {
        const sheet = workbook.getSheet(name);
        if (!sheet)
            return;
        sheets.push({
            name: `xl/worksheets/sheet${i + 1}.bin`,
            data: sheetBin(sheet, sharedIndex),
        });
    });
    const files = [
        { name: '[Content_Types].xml', data: Buffer.from(contentTypesXml(sheets.length), 'utf8') },
        { name: '_rels/.rels', data: Buffer.from(rootRelsXml(), 'utf8') },
        { name: 'xl/workbook.bin', data: workbookBin(workbook) },
        { name: 'xl/_rels/workbook.bin.rels', data: Buffer.from(workbookRelsXml(sheets.length), 'utf8') },
        ...sheets,
        { name: 'xl/sharedStrings.bin', data: sharedStringsBin(shared) },
    ];
    return buildZip(files);
}
/** Workbook を .xlsb としてファイルに保存する。 */
export function writeXlsb(workbook, path) {
    const data = writeXlsbBuffer(workbook);
    const dir = dirname(path);
    if (dir !== '' && dir !== '.')
        mkdirSync(dir, { recursive: true });
    writeFileSync(path, data);
}
