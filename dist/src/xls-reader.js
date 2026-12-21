/**
 * 最小限の .xls (Excel 97-2003, BIFF8) リーダー。
 *
 * 構造:
 *  - CFB (Compound File Binary, OLE2) コンテナを読み、ルートディレクトリから
 *    "Workbook" ストリームを抽出する。通常ストリームとミニストリーム (< 4096B) の
 *    両方に対応。
 *  - Workbook ストリーム (BIFF8) をレコード列として解釈する。
 *    - グローバル: BOF, DATEMODE, BOUNDSHEET, SST (+ CONTINUE)
 *    - シート:     BOF, NUMBER, RK, MULRK, LABELSST, LABEL, BOOLERR,
 *                  FORMULA (+ STRING), EOF
 *
 * 数式 (FORMULA) は「計算済みの結果」だけを読み取る。数式トークン列から
 * 数式文字列を復元することはしない。`formulas` マップにはセル参照ごとに
 * トークン列の生バイトを hex 文字列で格納する。
 *
 * 外部依存なし (Node.js 標準のみ)。
 */
import { readFileSync } from 'node:fs';
import { Workbook } from './workbook.js';
import { formatRef } from './sheet.js';
import { XlError } from './value.js';
import { decodePtgs } from './xls-ptg.js';
import { serializeFormula } from './serialize.js';
// ---------------------------------------------------------------------------
// CFB (Compound File Binary)
// ---------------------------------------------------------------------------
const CFB_SIGNATURE = 'd0cf11e0a1b11ae1';
const FREESECT = 0xffffffff;
const ENDOFCHAIN = 0xfffffffe;
const NOSTREAM = 0xffffffff;
/**
 * CFB コンテナから指定名のストリームを取り出す。
 * 名前が見つからない場合は null。
 */
function readCfbStream(buf, wanted) {
    if (buf.length < 512 || buf.subarray(0, 8).toString('hex') !== CFB_SIGNATURE) {
        throw new Error('xls: invalid CFB signature');
    }
    const sectorSize = 1 << buf.readUInt16LE(30);
    const miniSectorSize = 1 << buf.readUInt16LE(32);
    const numFatSectors = buf.readUInt32LE(44);
    const dirStart = buf.readUInt32LE(48);
    const miniCutoff = buf.readUInt32LE(56);
    const miniFatStart = buf.readUInt32LE(60);
    const numMiniFatSectors = buf.readUInt32LE(64);
    const difatStart = buf.readUInt32LE(68);
    const numDifatSectors = buf.readUInt32LE(72);
    /** セクタ n の開始オフセット (ヘッダは 1 セクタ分) */
    const sectorOffset = (n) => sectorSize + n * sectorSize;
    const sector = (n) => {
        const off = sectorOffset(n);
        if (off + sectorSize > buf.length)
            throw new Error('xls: sector out of range');
        return buf.subarray(off, off + sectorSize);
    };
    // --- DIFAT: ヘッダ内 109 個 + DIFAT セクタの連鎖 ---
    const fatSectorIds = [];
    for (let i = 0; i < 109; i++) {
        const id = buf.readUInt32LE(76 + i * 4);
        if (id !== FREESECT && id !== ENDOFCHAIN)
            fatSectorIds.push(id);
    }
    let difat = difatStart;
    const perDifat = sectorSize / 4 - 1;
    for (let i = 0; i < numDifatSectors && difat !== ENDOFCHAIN && difat !== FREESECT; i++) {
        const sec = sector(difat);
        for (let j = 0; j < perDifat; j++) {
            const id = sec.readUInt32LE(j * 4);
            if (id !== FREESECT && id !== ENDOFCHAIN)
                fatSectorIds.push(id);
        }
        difat = sec.readUInt32LE(perDifat * 4);
    }
    if (fatSectorIds.length < numFatSectors) {
        throw new Error('xls: not enough FAT sectors');
    }
    // --- FAT ---
    const fat = [];
    for (let i = 0; i < numFatSectors; i++) {
        const sec = sector(fatSectorIds[i]);
        for (let j = 0; j < sectorSize / 4; j++)
            fat.push(sec.readUInt32LE(j * 4));
    }
    /** FAT チェーンをたどって連結する。 */
    const readChain = (start, limit) => {
        const parts = [];
        const seen = new Set();
        let cur = start;
        while (cur !== ENDOFCHAIN && cur !== FREESECT) {
            if (seen.has(cur))
                throw new Error('xls: FAT chain is circular');
            if (cur >= fat.length)
                throw new Error('xls: FAT chain out of range');
            seen.add(cur);
            parts.push(sector(cur));
            if (limit !== undefined && parts.length * sectorSize >= limit)
                break;
            cur = fat[cur];
        }
        const out = Buffer.concat(parts);
        return limit === undefined ? out : out.subarray(0, limit);
    };
    // --- ディレクトリ ---
    const dirData = readChain(dirStart);
    const entries = [];
    for (let off = 0; off + 128 <= dirData.length; off += 128) {
        const nameLen = dirData.readUInt16LE(off + 64);
        const type = dirData.readUInt8(off + 66);
        if (nameLen === 0 || type === 0) {
            entries.push({ name: '', type: 0, start: NOSTREAM, size: 0 });
            continue;
        }
        const name = dirData
            .subarray(off, off + Math.max(0, nameLen - 2))
            .toString('utf16le');
        const start = dirData.readUInt32LE(off + 116);
        const sizeLo = dirData.readUInt32LE(off + 120);
        const sizeHi = dirData.readUInt32LE(off + 124);
        entries.push({ name, type, start, size: sizeLo + sizeHi * 0x100000000 });
    }
    const root = entries.find((e) => e.type === 5);
    if (!root)
        throw new Error('xls: missing root directory');
    const target = entries.find((e) => e.type === 2 && e.name === wanted) ??
        entries.find((e) => e.type === 2 && e.name === 'Book') ??
        entries.find((e) => e.type === 2);
    if (!target)
        return null;
    // --- ストリーム本体 ---
    if (target.size < miniCutoff) {
        // ミニストリーム + ミニ FAT
        const miniStream = readChain(root.start, root.size);
        const miniFatData = readChain(miniFatStart, numMiniFatSectors * sectorSize);
        const miniFat = [];
        for (let i = 0; i + 4 <= miniFatData.length; i += 4) {
            miniFat.push(miniFatData.readUInt32LE(i));
        }
        const parts = [];
        const seen = new Set();
        let cur = target.start;
        while (cur !== ENDOFCHAIN && cur !== FREESECT) {
            if (seen.has(cur))
                throw new Error('xls: mini FAT chain is circular');
            seen.add(cur);
            const off = cur * miniSectorSize;
            if (off + miniSectorSize > miniStream.length) {
                throw new Error('xls: mini stream out of range');
            }
            parts.push(miniStream.subarray(off, off + miniSectorSize));
            cur = miniFat[cur] ?? ENDOFCHAIN;
        }
        return Buffer.concat(parts).subarray(0, target.size);
    }
    return readChain(target.start, target.size);
}
// ---------------------------------------------------------------------------
// BIFF8 レコード
// ---------------------------------------------------------------------------
const REC = {
    FORMULA: 0x0006,
    EOF: 0x000a,
    DATEMODE: 0x0022,
    CONTINUE: 0x003c,
    BOUNDSHEET: 0x0085,
    BOF: 0x0809,
    MULRK: 0x00bd,
    SST: 0x00fc,
    LABELSST: 0x00fd,
    NUMBER: 0x0203,
    LABEL: 0x0204,
    BOOLERR: 0x0205,
    STRING: 0x0207,
    RK: 0x027e,
};
function parseRecords(buf) {
    const out = [];
    let pos = 0;
    while (pos + 4 <= buf.length) {
        const id = buf.readUInt16LE(pos);
        const len = buf.readUInt16LE(pos + 2);
        if (pos + 4 + len > buf.length)
            throw new Error('xls: record is truncated');
        out.push({ id, data: buf.subarray(pos + 4, pos + 4 + len), pos });
        pos += 4 + len;
    }
    return out;
}
// ---------------------------------------------------------------------------
// BIFF8 文字列 (CONTINUE をまたぐ読み取り)
// ---------------------------------------------------------------------------
/**
 * 複数のレコード断片 (本体 + CONTINUE) をまたいで読むカーソル。
 * 文字データが CONTINUE に分割された場合だけ、各継続の先頭に
 * 1 バイトのオプションフラグ (0x01 = 2 バイト文字) が現れる。
 */
class ByteCursor {
    segments;
    seg = 0;
    off = 0;
    constructor(segments) {
        this.segments = segments;
    }
    ensure() {
        while (this.seg < this.segments.length && this.off >= this.segments[this.seg].length) {
            this.seg++;
            this.off = 0;
        }
        if (this.seg >= this.segments.length)
            throw new Error('xls: string data is truncated');
    }
    u8() {
        this.ensure();
        return this.segments[this.seg][this.off++];
    }
    u16() {
        const lo = this.u8();
        const hi = this.u8();
        return (lo | (hi << 8)) >>> 0;
    }
    u32() {
        const lo = this.u16();
        const hi = this.u16();
        return (lo + hi * 0x10000) >>> 0;
    }
    bytes(n) {
        const parts = [];
        let remaining = n;
        while (remaining > 0) {
            this.ensure();
            const data = this.segments[this.seg];
            const take = Math.min(remaining, data.length - this.off);
            parts.push(data.subarray(this.off, this.off + take));
            this.off += take;
            remaining -= take;
        }
        return Buffer.concat(parts);
    }
    /** 文字列の文字データ。CONTINUE に入るたびに wide フラグを更新する。 */
    chars(cch, wide) {
        let remaining = cch;
        let out = '';
        while (remaining > 0) {
            if (this.off >= this.segments[this.seg].length) {
                this.seg++;
                this.off = 0;
                if (this.seg >= this.segments.length) {
                    throw new Error('xls: string data is truncated');
                }
                // 継続レコード先頭のオプションフラグ
                wide = (this.segments[this.seg][this.off++] & 0x01) !== 0;
            }
            const data = this.segments[this.seg];
            const avail = data.length - this.off;
            const charSize = wide ? 2 : 1;
            let take = Math.floor(avail / charSize);
            if (take > remaining)
                take = remaining;
            if (take === 0) {
                // 端数 (1 バイト) しか残っていない: 次のセグメントへ
                this.off = data.length;
                continue;
            }
            if (wide) {
                let s = '';
                for (let i = 0; i < take; i++) {
                    s += String.fromCharCode(data.readUInt16LE(this.off));
                    this.off += 2;
                }
                out += s;
            }
            else {
                out += data.toString('latin1', this.off, this.off + take);
                this.off += take;
            }
            remaining -= take;
        }
        return out;
    }
}
/**
 * XLUnicodeString を読む。cchSize は文字数フィールドのバイト数
 * (SST/STRING/LABEL は 2、BOUNDSHEET などの ShortXLUnicodeString は 1)。
 */
function readUnicodeString(cur, cchSize) {
    const cch = cchSize === 2 ? cur.u16() : cur.u8();
    const flags = cur.u8();
    const wide = (flags & 0x01) !== 0;
    const rich = (flags & 0x08) !== 0;
    const ext = (flags & 0x04) !== 0;
    const runs = rich ? cur.u16() : 0;
    const extLen = ext ? cur.u32() : 0;
    const text = cur.chars(cch, wide);
    if (runs > 0)
        cur.bytes(runs * 4);
    if (extLen > 0)
        cur.bytes(extLen);
    return text;
}
/** レコード列 [data, ...CONTINUE] をカーソルにする。 */
function cursorFrom(records, index) {
    const segments = [records[index].data];
    let j = index + 1;
    while (j < records.length && records[j].id === REC.CONTINUE) {
        segments.push(records[j].data);
        j++;
    }
    return new ByteCursor(segments);
}
/** SST (+ CONTINUE) を共有文字列テーブルに変換する。 */
function parseSst(records, index) {
    const cur = cursorFrom(records, index);
    cur.u32(); // 参照数
    const unique = cur.u32();
    const out = [];
    for (let i = 0; i < unique; i++)
        out.push(readUnicodeString(cur, 2));
    return out;
}
// ---------------------------------------------------------------------------
// BIFF8 値
// ---------------------------------------------------------------------------
const ERROR_CODES = {
    0x00: '#NULL!',
    0x07: '#DIV/0!',
    0x0f: '#VALUE!',
    0x17: '#REF!',
    0x1d: '#NAME?',
    0x24: '#NUM!',
    0x2a: '#N/A',
};
function errorFromCode(code) {
    return new XlError(ERROR_CODES[code] ?? '#VALUE!');
}
/** RK 値 (最下位 2 ビットがフラグ) を数値に変換する。 */
function rkToNumber(rk) {
    let value;
    if ((rk & 0x02) !== 0) {
        // 上位 30 ビットが符号付き整数
        value = rk >> 2;
    }
    else {
        // 上位 30 ビットが IEEE754 double の上位 32 ビット
        const b = Buffer.alloc(8);
        b.writeUInt32LE((rk & 0xfffffffc) >>> 0, 4);
        value = b.readDoubleLE(0);
    }
    if ((rk & 0x01) !== 0)
        value /= 100;
    return value;
}
function readWorkbookStream(stream) {
    const records = parseRecords(stream);
    // --- グローバル情報 ---
    let sst = [];
    let date1904 = false;
    const boundsheets = [];
    for (let i = 0; i < records.length; i++) {
        const r = records[i];
        if (r.id === REC.SST) {
            sst = parseSst(records, i);
        }
        else if (r.id === REC.BOUNDSHEET) {
            const d = r.data;
            if (d.length < 8)
                continue;
            const offset = d.readUInt32LE(0);
            const cch = d.readUInt8(6);
            const flags = d.readUInt8(7);
            const wide = (flags & 0x01) !== 0;
            let name = '';
            for (let k = 0; k < cch; k++) {
                name += String.fromCharCode(wide ? d.readUInt16LE(8 + k * 2) : d.readUInt8(8 + k));
            }
            boundsheets.push({ name, offset });
        }
        else if (r.id === REC.DATEMODE && r.data.length >= 2) {
            date1904 = r.data.readUInt16LE(0) === 1;
        }
    }
    const workbook = new Workbook();
    workbook.date1904 = date1904;
    for (const bs of boundsheets)
        workbook.addSheet(bs.name);
    const formulas = new Map();
    const setCell = (sheet, row, col, value) => {
        sheet.set(formatRef(col, row), value);
    };
    // --- 各シートのサブストリーム ---
    for (const bs of boundsheets) {
        const sheet = workbook.getSheet(bs.name);
        if (!sheet)
            continue;
        const startIdx = records.findIndex((r) => r.pos === bs.offset);
        if (startIdx < 0)
            continue;
        let depth = 0;
        for (let i = startIdx; i < records.length; i++) {
            const r = records[i];
            if (r.id === REC.BOF) {
                depth++;
                continue;
            }
            if (r.id === REC.EOF) {
                depth--;
                if (depth <= 0)
                    break;
                continue;
            }
            // 埋め込みサブストリーム内のレコードは無視
            if (depth !== 1)
                continue;
            const d = r.data;
            switch (r.id) {
                case REC.NUMBER: {
                    if (d.length < 14)
                        break;
                    setCell(sheet, d.readUInt16LE(0), d.readUInt16LE(2), d.readDoubleLE(6));
                    break;
                }
                case REC.RK: {
                    if (d.length < 10)
                        break;
                    setCell(sheet, d.readUInt16LE(0), d.readUInt16LE(2), rkToNumber(d.readUInt32LE(6)));
                    break;
                }
                case REC.MULRK: {
                    if (d.length < 12)
                        break;
                    const row = d.readUInt16LE(0);
                    let col = d.readUInt16LE(2);
                    const end = d.length - 2; // 最後の列番号を除く
                    for (let off = 4; off + 6 <= end; off += 6) {
                        setCell(sheet, row, col, rkToNumber(d.readUInt32LE(off + 2)));
                        col++;
                    }
                    break;
                }
                case REC.LABELSST: {
                    if (d.length < 10)
                        break;
                    const idx = d.readUInt32LE(6);
                    const text = sst[idx];
                    if (text !== undefined)
                        setCell(sheet, d.readUInt16LE(0), d.readUInt16LE(2), text);
                    break;
                }
                case REC.LABEL: {
                    if (d.length < 8)
                        break;
                    const row = d.readUInt16LE(0);
                    const col = d.readUInt16LE(2);
                    const cur = cursorFrom(records, i);
                    cur.bytes(6); // row, col, XF
                    setCell(sheet, row, col, readUnicodeString(cur, 2));
                    break;
                }
                case REC.BOOLERR: {
                    if (d.length < 8)
                        break;
                    const row = d.readUInt16LE(0);
                    const col = d.readUInt16LE(2);
                    const value = d.readUInt8(6);
                    const isErr = d.readUInt8(7) !== 0;
                    setCell(sheet, row, col, isErr ? errorFromCode(value) : value !== 0);
                    break;
                }
                case REC.FORMULA: {
                    if (d.length < 14)
                        break;
                    const row = d.readUInt16LE(0);
                    const col = d.readUInt16LE(2);
                    const ref = formatRef(col, row);
                    // トークン列 (cce は offset 20) を数式文字列に復元する
                    if (d.length >= 22) {
                        const cce = d.readUInt16LE(20);
                        const tokens = d.subarray(22, Math.min(d.length, 22 + cce));
                        try {
                            formulas.set(ref, '=' + serializeFormula(decodePtgs(tokens)));
                        }
                        catch {
                            // 復元できないトークンは hex のまま残す
                            formulas.set(ref, tokens.toString('hex').toUpperCase());
                        }
                    }
                    else {
                        formulas.set(ref, '');
                    }
                    const isSpecial = d.readUInt16LE(12) === 0xffff;
                    if (!isSpecial) {
                        setCell(sheet, row, col, d.readDoubleLE(6));
                    }
                    else {
                        const kind = d.readUInt16LE(6);
                        if (kind === 0) {
                            // 文字列: 直後の STRING レコードに値がある
                            const next = records[i + 1];
                            if (next && next.id === REC.STRING) {
                                const cur = cursorFrom(records, i + 1);
                                setCell(sheet, row, col, readUnicodeString(cur, 2));
                                i++;
                            }
                            else {
                                setCell(sheet, row, col, '');
                            }
                        }
                        else if (kind === 1) {
                            setCell(sheet, row, col, d.readUInt8(8) !== 0);
                        }
                        else if (kind === 2) {
                            setCell(sheet, row, col, errorFromCode(d.readUInt8(8)));
                        }
                        // kind === 3: 空セル
                    }
                    break;
                }
                default:
                    break;
            }
        }
    }
    const first = workbook.activeSheet;
    if (!first)
        throw new Error('xls: no sheets');
    return { workbook, sheet: first, formulas };
}
/** .xls (BIFF8) のバイト列を読み込む。 */
export function readXlsBuffer(buf) {
    const stream = readCfbStream(buf, 'Workbook');
    if (!stream)
        throw new Error('xls: Workbook stream not found');
    return readWorkbookStream(stream);
}
/** .xls (BIFF8) ファイルを読み込む。 */
export function readXls(path) {
    return readXlsBuffer(readFileSync(path));
}
