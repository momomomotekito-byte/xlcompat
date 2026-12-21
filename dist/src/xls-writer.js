/**
 * 最小限の .xls (Excel 97-2003, BIFF8) ライター。
 *
 * 構造:
 *  - CFB (Compound File Binary, OLE2) コンテナ
 *    - 512 バイトセクタ、ヘッダ、FAT、ディレクトリ、ミニ FAT / ミニストリーム
 *    - ストリーム名 "Workbook"
 *  - Workbook ストリーム (BIFF8)
 *    - グローバル: BOF, COUNTRY, DATEMODE, FONT, XF x16, BOUNDSHEET, SST, EOF
 *    - 各シート: BOF, DIMENSIONS, ROW, セルレコード, EOF
 *
 * セル:
 *  - 数値     -> NUMBER   (0x0203)
 *  - 文字列   -> LABELSST (0x00FD) + SST (0x00FC)
 *  - 真偽値   -> BOOLERR  (0x0205)
 *  - エラー値 -> BOOLERR  (0x0205)
 *  - 数式     -> FORMULA  (0x0006) + Ptg トークン列
 *                (文字列結果なら STRING (0x0207) を続ける)
 *  - 空 (null) は書き出さない
 *
 * 数式が Ptg に変換できない場合 (未知の関数・名前・シート修飾参照など) は
 * 数式を諦め、通常のセルとして値を書き出す (安全側)。
 *
 * 外部依存なし。
 */
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { parseFormula } from './parser.js';
import { parseRef } from './sheet.js';
import { encodePtgs } from './xls-ptg.js';
import { isError } from './value.js';
// ---------------------------------------------------------------------------
// 汎用ヘルパー
// ---------------------------------------------------------------------------
function u16(v) {
    const b = Buffer.alloc(2);
    b.writeUInt16LE(v & 0xffff, 0);
    return b;
}
function u32(v) {
    const b = Buffer.alloc(4);
    b.writeUInt32LE(v >>> 0, 0);
    return b;
}
/** BIFF レコード: 2 バイト ID + 2 バイト長 (LE) + データ */
function record(id, data) {
    const head = Buffer.alloc(4);
    head.writeUInt16LE(id, 0);
    head.writeUInt16LE(data.length, 2);
    return Buffer.concat([head, data]);
}
// ---------------------------------------------------------------------------
// CFB (Compound File Binary)
// ---------------------------------------------------------------------------
const CFB_SIGNATURE = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const SECTOR_SIZE = 512;
const MINI_SECTOR_SIZE = 64;
const MINI_CUTOFF = 4096;
const FREESECT = 0xffffffff;
const ENDOFCHAIN = 0xfffffffe;
const FATSECT = 0xfffffffd;
const NOSTREAM = 0xffffffff;
/** 複数ストリームから CFB コンテナを組み立てる。 */
function buildCfb(streams) {
    // --- 各ストリームをミニ / 通常に振り分け、ミニストリームとミニ FAT を組む ---
    const miniParts = [];
    const miniFat = [];
    const entries = [];
    for (const s of streams) {
        const isMini = s.data.length < MINI_CUTOFF;
        const entry = { name: s.name, data: s.data, isMini, start: ENDOFCHAIN, miniStart: ENDOFCHAIN };
        if (isMini) {
            const count = Math.ceil(s.data.length / MINI_SECTOR_SIZE);
            if (count > 0) {
                entry.miniStart = miniFat.length;
                const base = miniFat.length;
                for (let j = 0; j < count; j++) {
                    miniFat.push(j === count - 1 ? ENDOFCHAIN : base + j + 1);
                }
                const padded = Buffer.alloc(count * MINI_SECTOR_SIZE);
                s.data.copy(padded);
                miniParts.push(padded);
            }
        }
        entries.push(entry);
    }
    const miniStream = Buffer.concat(miniParts);
    const miniStreamSectors = Math.ceil(miniStream.length / SECTOR_SIZE);
    const miniFatBytes = miniFat.length * 4;
    const miniFatSectors = Math.ceil(miniFatBytes / SECTOR_SIZE);
    // --- セクタ数を見積もる ---
    let bigStreamSectors = 0;
    for (const e of entries) {
        if (!e.isMini)
            bigStreamSectors += Math.ceil(e.data.length / SECTOR_SIZE);
    }
    const dirEntries = 1 + entries.length;
    const dirSectors = Math.ceil((dirEntries * 128) / SECTOR_SIZE);
    const dataSectors = miniStreamSectors + miniFatSectors + dirSectors + bigStreamSectors;
    let fatSectors = 1;
    while (dataSectors + fatSectors > fatSectors * 128)
        fatSectors++;
    if (fatSectors > 109)
        throw new Error('CFB: too many sectors for a single header DIFAT');
    const totalSectors = dataSectors + fatSectors;
    // --- セクタ番号を割り当てる ---
    let next = fatSectors; // 0..fatSectors-1 は FAT 自身
    const dirStart = next;
    next += dirSectors;
    const miniFatStart = miniFatSectors > 0 ? next : ENDOFCHAIN;
    next += miniFatSectors;
    const miniStreamStart = miniStreamSectors > 0 ? next : ENDOFCHAIN;
    next += miniStreamSectors;
    for (const e of entries) {
        if (!e.isMini && e.data.length > 0) {
            e.start = next;
            next += Math.ceil(e.data.length / SECTOR_SIZE);
        }
    }
    // --- FAT を組む ---
    const fat = new Array(fatSectors * 128).fill(FREESECT);
    for (let i = 0; i < fatSectors; i++)
        fat[i] = FATSECT;
    const chain = (start, count) => {
        if (start === ENDOFCHAIN || count === 0)
            return;
        for (let j = 0; j < count; j++) {
            fat[start + j] = j === count - 1 ? ENDOFCHAIN : start + j + 1;
        }
    };
    chain(dirStart, dirSectors);
    chain(miniFatStart, miniFatSectors);
    chain(miniStreamStart, miniStreamSectors);
    for (const e of entries) {
        if (!e.isMini && e.data.length > 0)
            chain(e.start, Math.ceil(e.data.length / SECTOR_SIZE));
    }
    // --- ディレクトリ ---
    const dir = Buffer.alloc(dirSectors * SECTOR_SIZE);
    const writeDirEntry = (index, name, type, child, start, size) => {
        const off = index * 128;
        const nameBuf = Buffer.from(name + '\0', 'utf16le');
        nameBuf.copy(dir, off);
        dir.writeUInt16LE(nameBuf.length, off + 64);
        dir.writeUInt8(type, off + 66);
        dir.writeUInt8(1, off + 67); // 黒
        dir.writeUInt32LE(NOSTREAM, off + 68); // left
        dir.writeUInt32LE(NOSTREAM, off + 72); // right
        dir.writeUInt32LE(child, off + 76);
        dir.writeUInt32LE(start, off + 116);
        dir.writeUInt32LE(size >>> 0, off + 120);
    };
    writeDirEntry(0, 'Root Entry', 5, entries.length > 0 ? 1 : NOSTREAM, miniStreamStart, miniStream.length);
    entries.forEach((e, i) => {
        writeDirEntry(i + 1, e.name, 2, NOSTREAM, e.isMini ? e.miniStart : e.start, e.data.length);
    });
    // --- セクタのバイト列 ---
    const fatBuf = Buffer.alloc(fatSectors * SECTOR_SIZE);
    for (let i = 0; i < fat.length; i++)
        fatBuf.writeUInt32LE(fat[i], i * 4);
    const miniFatBuf = Buffer.alloc(miniFatSectors * SECTOR_SIZE);
    for (let i = 0; i < miniFat.length; i++)
        miniFatBuf.writeUInt32LE(miniFat[i], i * 4);
    const miniStreamBuf = Buffer.alloc(miniStreamSectors * SECTOR_SIZE);
    miniStream.copy(miniStreamBuf);
    const sectors = [];
    sectors.push(fatBuf);
    sectors.push(dir);
    if (miniFatSectors > 0)
        sectors.push(miniFatBuf);
    if (miniStreamSectors > 0)
        sectors.push(miniStreamBuf);
    for (const e of entries) {
        if (!e.isMini && e.data.length > 0) {
            const padded = Buffer.alloc(Math.ceil(e.data.length / SECTOR_SIZE) * SECTOR_SIZE);
            e.data.copy(padded);
            sectors.push(padded);
        }
    }
    const body = Buffer.concat(sectors);
    if (body.length !== totalSectors * SECTOR_SIZE) {
        throw new Error('CFB: sector layout mismatch');
    }
    // --- ヘッダ ---
    const header = Buffer.alloc(SECTOR_SIZE);
    CFB_SIGNATURE.copy(header, 0);
    header.writeUInt16LE(0x003e, 24); // minor version
    header.writeUInt16LE(0x0003, 26); // major version (512-byte sectors)
    header.writeUInt16LE(0xfffe, 28); // byte order
    header.writeUInt16LE(9, 30); // sector shift
    header.writeUInt16LE(6, 32); // mini sector shift
    header.writeUInt32LE(0, 40); // directory sectors (v3 は 0)
    header.writeUInt32LE(fatSectors, 44);
    header.writeUInt32LE(dirStart, 48);
    header.writeUInt32LE(0, 52); // transaction signature
    header.writeUInt32LE(MINI_CUTOFF, 56);
    header.writeUInt32LE(miniFatStart, 60);
    header.writeUInt32LE(miniFatSectors, 64);
    header.writeUInt32LE(ENDOFCHAIN, 68); // DIFAT 開始 (なし)
    header.writeUInt32LE(0, 72); // DIFAT セクタ数
    for (let i = 0; i < 109; i++) {
        header.writeUInt32LE(i < fatSectors ? i : FREESECT, 76 + i * 4);
    }
    return Buffer.concat([header, body]);
}
// ---------------------------------------------------------------------------
// BIFF8 文字列
// ---------------------------------------------------------------------------
/** XLUnicodeString の本体 (オプション flags + 文字列)。長さフィールドは含まない。 */
function unicodePayload(s) {
    let latin = true;
    for (let i = 0; i < s.length; i++) {
        if (s.charCodeAt(i) > 0xff) {
            latin = false;
            break;
        }
    }
    if (latin) {
        const chars = Buffer.alloc(s.length);
        for (let i = 0; i < s.length; i++)
            chars[i] = s.charCodeAt(i);
        return Buffer.concat([Buffer.from([0x00]), chars]);
    }
    const chars = Buffer.alloc(s.length * 2);
    for (let i = 0; i < s.length; i++)
        chars.writeUInt16LE(s.charCodeAt(i), i * 2);
    return Buffer.concat([Buffer.from([0x01]), chars]);
}
/** SST 用: cch(2) + flags + chars */
function sstString(s) {
    return Buffer.concat([u16(s.length), unicodePayload(s)]);
}
/** BOUNDSHEET / FONT 用の短い文字列: cch(1) + flags + chars */
function shortString(s) {
    return Buffer.concat([Buffer.from([s.length & 0xff]), unicodePayload(s)]);
}
// ---------------------------------------------------------------------------
// BIFF8 レコード
// ---------------------------------------------------------------------------
const REC = {
    BOF: 0x0809,
    EOF: 0x000a,
    FORMULA: 0x0006,
    STRING: 0x0207,
    DIMENSIONS: 0x0200,
    ROW: 0x0208,
    NUMBER: 0x0203,
    LABELSST: 0x00fd,
    BOOLERR: 0x0205,
    SST: 0x00fc,
    CONTINUE: 0x003c,
    BOUNDSHEET: 0x0085,
    COUNTRY: 0x008c,
    DATEMODE: 0x0022,
    FONT: 0x0031,
    XF: 0x00e0,
};
/** セルに使う XF のインデックス (0..15 の XF を書くので 15 を使う)。 */
const CELL_XF = 15;
const BIFF_ERROR_CODE = {
    '#NULL!': 0x00,
    '#DIV/0!': 0x07,
    '#VALUE!': 0x0f,
    '#REF!': 0x17,
    '#NAME?': 0x1d,
    '#NUM!': 0x24,
    '#N/A': 0x2a,
    '#SPILL!': 0x0f, // BIFF8 に #SPILL! は無いので #VALUE! として書く
};
function bofData(dt) {
    const b = Buffer.alloc(16);
    b.writeUInt16LE(0x0600, 0); // BIFF8
    b.writeUInt16LE(dt, 2); // 0x0005 = globals, 0x0010 = worksheet
    b.writeUInt16LE(0x0dbb, 4); // build id
    b.writeUInt16LE(0x07cc, 6); // year
    b.writeUInt32LE(0, 8); // history flags
    b.writeUInt32LE(0, 12); // lowest version
    return b;
}
function fontRecord() {
    const b = Buffer.alloc(14);
    b.writeUInt16LE(200, 0); // height (twips)
    b.writeUInt16LE(0, 2); // options
    b.writeUInt16LE(0x7fff, 4); // color (automatic)
    b.writeUInt16LE(400, 6); // weight
    b.writeUInt16LE(0, 8); // escapement
    b.writeUInt8(0, 10); // underline
    b.writeUInt8(0, 11); // family
    b.writeUInt8(0, 12); // charset
    b.writeUInt8(0, 13); // reserved
    return record(REC.FONT, Buffer.concat([b, shortString('Arial')]));
}
function xfRecord() {
    const b = Buffer.alloc(20);
    b.writeUInt16LE(0, 0); // font index
    b.writeUInt16LE(0, 2); // format index (General)
    b.writeUInt16LE(0, 4); // flags
    b.writeUInt8(0, 6); // alignment
    b.writeUInt8(0, 7); // rotation
    b.writeUInt8(0, 8); // text
    b.writeUInt8(0, 9); // used attributes
    // borders / fills / reserved は 0 のまま
    return record(REC.XF, b);
}
function collectSheets(workbook) {
    return workbook.sheetNames().map((name) => {
        const sheet = workbook.getSheet(name);
        if (!sheet)
            throw new Error(`Sheet not found: ${name}`);
        const byKey = new Map();
        const cells = [];
        for (const [ref, value] of sheet.cellEntries()) {
            const { row, col } = parseRef(ref);
            const entry = { row, col, value };
            cells.push(entry);
            byKey.set(`${row}:${col}`, entry);
        }
        // 値を持たない数式セルも書き出すため、数式エントリを統合する。
        for (const [ref, formula] of sheet.formulaEntries()) {
            const { row, col } = parseRef(ref);
            const key = `${row}:${col}`;
            const existing = byKey.get(key);
            if (existing) {
                existing.formula = formula;
            }
            else {
                const entry = { row, col, value: sheet.get(ref), formula };
                cells.push(entry);
                byKey.set(key, entry);
            }
        }
        cells.sort((a, b) => a.row - b.row || a.col - b.col);
        return { name, cells };
    });
}
/** SST レコード (必要なら CONTINUE に分割)。文字列の境界でのみ分割する。 */
function buildSstRecords(strings) {
    const MAX = 8224;
    const out = [];
    let parts = [u32(strings.length), u32(strings.length)];
    let len = 8;
    const flush = () => {
        const data = Buffer.concat(parts);
        out.push(record(out.length === 0 ? REC.SST : REC.CONTINUE, data));
    };
    for (const s of strings) {
        const sb = sstString(s);
        if (len + sb.length > MAX && len > (out.length === 0 ? 8 : 0)) {
            flush();
            parts = [];
            len = 0;
        }
        parts.push(sb);
        len += sb.length;
    }
    if (parts.length > 0 || out.length === 0)
        flush();
    return out;
}
/** FORMULA レコード (+ 文字列結果なら STRING) を組み立てる。未対応なら null。 */
function formulaRecords(entry) {
    if (entry.formula === undefined)
        return null;
    let ptgs;
    try {
        ptgs = encodePtgs(parseFormula(entry.formula));
    }
    catch {
        ptgs = null;
    }
    if (ptgs === null)
        return null;
    const v = entry.value;
    const result = Buffer.alloc(8);
    let stringResult = null;
    if (typeof v === 'number') {
        if (!Number.isFinite(v))
            return null;
        result.writeDoubleLE(v, 0);
    }
    else {
        // 非数値の結果は BIFF8 の特殊形式:
        // result[0..1] = kind (0=文字列, 1=真偽値, 2=エラー, 3=空)、result[2] = 値、result[6..7] = 0xFFFF
        result.writeUInt16LE(0xffff, 6);
        if (typeof v === 'string') {
            result.writeUInt16LE(0, 0);
            stringResult = v;
        }
        else if (typeof v === 'boolean') {
            result.writeUInt16LE(1, 0);
            result.writeUInt8(v ? 1 : 0, 2);
        }
        else if (isError(v)) {
            result.writeUInt16LE(2, 0);
            result.writeUInt8(BIFF_ERROR_CODE[v.code] ?? 0x0f, 2);
        }
        else {
            result.writeUInt16LE(3, 0);
        }
    }
    const b = Buffer.alloc(22 + ptgs.length);
    b.writeUInt16LE(entry.row, 0);
    b.writeUInt16LE(entry.col, 2);
    b.writeUInt16LE(CELL_XF, 4);
    result.copy(b, 6);
    b.writeUInt16LE(0, 14); // grbit
    b.writeUInt32LE(0, 16); // chn
    b.writeUInt16LE(ptgs.length, 20); // cce
    ptgs.copy(b, 22);
    const out = [record(REC.FORMULA, b)];
    if (stringResult !== null)
        out.push(record(REC.STRING, sstString(stringResult)));
    return out;
}
function buildSheetSubstream(sheet, sstIndex) {
    const out = [];
    out.push(record(REC.BOF, bofData(0x0010)));
    const cells = sheet.cells;
    let minRow = 0;
    let maxRow = -1;
    let minCol = 0;
    let maxCol = -1;
    if (cells.length > 0) {
        minRow = Infinity;
        maxRow = -1;
        minCol = Infinity;
        maxCol = -1;
        for (const c of cells) {
            if (c.row < minRow)
                minRow = c.row;
            if (c.row > maxRow)
                maxRow = c.row;
            if (c.col < minCol)
                minCol = c.col;
            if (c.col > maxCol)
                maxCol = c.col;
        }
    }
    else {
        minRow = 0;
        minCol = 0;
    }
    const dim = Buffer.alloc(14);
    dim.writeUInt32LE(cells.length > 0 ? minRow : 0, 0);
    dim.writeUInt32LE(cells.length > 0 ? maxRow + 1 : 0, 4);
    dim.writeUInt16LE(cells.length > 0 ? minCol : 0, 8);
    dim.writeUInt16LE(cells.length > 0 ? maxCol + 1 : 0, 10);
    out.push(record(REC.DIMENSIONS, dim));
    if (cells.length > 0) {
        for (let r = minRow; r <= maxRow; r++) {
            const row = Buffer.alloc(16);
            row.writeUInt16LE(r, 0);
            row.writeUInt16LE(0, 2); // colMic
            row.writeUInt16LE(maxCol + 1, 4); // colMac
            row.writeUInt16LE(0x00ff, 6); // row height
            row.writeUInt16LE(0, 8); // reserved
            row.writeUInt16LE(0, 10); // flags
            row.writeUInt16LE(CELL_XF, 12); // XF index
            out.push(record(REC.ROW, row));
        }
    }
    for (const c of cells) {
        const formulaRecs = formulaRecords(c);
        if (formulaRecs !== null) {
            out.push(...formulaRecs);
            continue;
        }
        const v = c.value;
        if (v === null)
            continue;
        if (typeof v === 'number') {
            const b = Buffer.alloc(14);
            b.writeUInt16LE(c.row, 0);
            b.writeUInt16LE(c.col, 2);
            b.writeUInt16LE(CELL_XF, 4);
            b.writeDoubleLE(v, 6);
            out.push(record(REC.NUMBER, b));
        }
        else if (typeof v === 'string') {
            const idx = sstIndex.get(v);
            if (idx === undefined)
                throw new Error(`SST index missing for: ${v}`);
            const b = Buffer.alloc(10);
            b.writeUInt16LE(c.row, 0);
            b.writeUInt16LE(c.col, 2);
            b.writeUInt16LE(CELL_XF, 4);
            b.writeUInt32LE(idx, 6);
            out.push(record(REC.LABELSST, b));
        }
        else if (typeof v === 'boolean' || isError(v)) {
            const b = Buffer.alloc(8);
            b.writeUInt16LE(c.row, 0);
            b.writeUInt16LE(c.col, 2);
            b.writeUInt16LE(CELL_XF, 4);
            if (typeof v === 'boolean') {
                b.writeUInt8(v ? 1 : 0, 6);
                b.writeUInt8(0, 7);
            }
            else {
                b.writeUInt8(BIFF_ERROR_CODE[v.code] ?? 0x0f, 6);
                b.writeUInt8(1, 7);
            }
            out.push(record(REC.BOOLERR, b));
        }
    }
    out.push(record(REC.EOF, Buffer.alloc(0)));
    return Buffer.concat(out);
}
// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------
/** ワークブックを BIFF8 の Workbook ストリームに変換する。 */
function buildWorkbookStream(workbook) {
    const sheets = collectSheets(workbook);
    // 共有文字列テーブル (重複除去・出現順)
    const sstIndex = new Map();
    const sstStrings = [];
    for (const sheet of sheets) {
        for (const c of sheet.cells) {
            if (typeof c.value === 'string' && !sstIndex.has(c.value)) {
                sstIndex.set(c.value, sstStrings.length);
                sstStrings.push(c.value);
            }
        }
    }
    const sheetBuffers = sheets.map((s) => buildSheetSubstream(s, sstIndex));
    const sstRecords = buildSstRecords(sstStrings);
    const boundsheetNames = sheets.map((s) => shortString(s.name));
    const head = [
        record(REC.BOF, bofData(0x0005)),
        record(REC.COUNTRY, Buffer.from([0x01, 0x00, 0x01, 0x00])),
        record(REC.DATEMODE, u16(workbook.date1904 ? 1 : 0)),
        fontRecord(),
    ];
    for (let i = 0; i < 16; i++)
        head.push(xfRecord());
    const headBytes = Buffer.concat(head);
    const boundsheetLen = boundsheetNames.reduce((n, name) => n + 4 + 6 + name.length, 0);
    const sstLen = sstRecords.reduce((n, b) => n + b.length, 0);
    const eofLen = 4; // EOF レコード
    const globalLen = headBytes.length + boundsheetLen + sstLen + eofLen;
    let offset = globalLen;
    const boundsheetBytes = sheets.map((_s, i) => {
        const name = boundsheetNames[i];
        const b = Buffer.alloc(6 + name.length);
        b.writeUInt32LE(offset, 0); // シート BOF の絶対位置
        b.writeUInt16LE(0, 4); // 表示状態 + シート種別 (0 = 表示, worksheet)
        name.copy(b, 6);
        offset += sheetBuffers[i].length;
        return record(REC.BOUNDSHEET, b);
    });
    return Buffer.concat([
        headBytes,
        ...boundsheetBytes,
        ...sstRecords,
        record(REC.EOF, Buffer.alloc(0)),
        ...sheetBuffers,
    ]);
}
/** ワークブックを .xls (BIFF8, CFB) のバイト列にする。 */
export function writeXlsBuffer(workbook) {
    const workbookStream = buildWorkbookStream(workbook);
    return buildCfb([{ name: 'Workbook', data: workbookStream }]);
}
/** ワークブックを .xls ファイルに書き出す。 */
export function writeXls(workbook, path) {
    const buf = writeXlsBuffer(workbook);
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, buf);
}
