/**
 * ストリーミング .xlsx リーダー。
 *
 * - ZIP はセントラルディレクトリだけを先に読み、必要なエントリのみ展開する
 * - シート XML はチャンクごとにデコードし、<c> 要素を 1 個ずつ処理する
 *   (シート XML の DOM は作らない)
 * - sharedStrings は文字列テーブルなので読み切ってよい
 *
 * 外部依存なし。
 */
import { closeSync, fstatSync, openSync, readSync } from 'node:fs';
import { inflateRawSync } from 'node:zlib';
import { parseXml } from './xlsx.js';
import { parseErrorLiteral } from './value.js';
const CHUNK_SIZE = 64 * 1024;
const EOCD_SIG = 0x06054b50;
const CENTRAL_SIG = 0x02014b50;
const LOCAL_SIG = 0x04034b50;
function readAt(fd, length, position) {
    const buf = Buffer.alloc(length);
    let done = 0;
    while (done < length) {
        const n = readSync(fd, buf, done, length - done, position + done);
        if (n <= 0)
            throw new Error('xlsx: unexpected EOF in ZIP');
        done += n;
    }
    return buf;
}
function openZip(path) {
    const fd = openSync(path, 'r');
    let closed = false;
    try {
        const size = fstatSync(fd).size;
        if (size < 22)
            throw new Error('xlsx: file too small to be a ZIP');
        // EOCD は末尾 22 バイト + コメント (最大 65535) の範囲にある
        const tailLen = Math.min(size, 22 + 0xffff);
        const tail = readAt(fd, tailLen, size - tailLen);
        let eocd = -1;
        for (let i = tail.length - 22; i >= 0; i--) {
            if (tail.readUInt32LE(i) === EOCD_SIG) {
                eocd = i;
                break;
            }
        }
        if (eocd < 0)
            throw new Error('xlsx: ZIP EOCD not found');
        const entryCount = tail.readUInt16LE(eocd + 10);
        const centralSize = tail.readUInt32LE(eocd + 12);
        const centralOffset = tail.readUInt32LE(eocd + 16);
        if (entryCount === 0xffff ||
            centralSize === 0xffffffff ||
            centralOffset === 0xffffffff) {
            throw new Error('xlsx: ZIP64 is not supported');
        }
        const central = readAt(fd, centralSize, centralOffset);
        const entries = new Map();
        let off = 0;
        for (let i = 0; i < entryCount; i++) {
            if (central.readUInt32LE(off) !== CENTRAL_SIG) {
                throw new Error('xlsx: bad ZIP central directory');
            }
            const method = central.readUInt16LE(off + 10);
            const compressedSize = central.readUInt32LE(off + 20);
            const nameLen = central.readUInt16LE(off + 28);
            const extraLen = central.readUInt16LE(off + 30);
            const commentLen = central.readUInt16LE(off + 32);
            const localOffset = central.readUInt32LE(off + 42);
            const name = central.toString('utf8', off + 46, off + 46 + nameLen);
            entries.set(name, { name, method, compressedSize, localOffset });
            off += 46 + nameLen + extraLen + commentLen;
        }
        return {
            entry(name) {
                const e = entries.get(name);
                if (!e)
                    return undefined;
                const local = readAt(fd, 30, e.localOffset);
                if (local.readUInt32LE(0) !== LOCAL_SIG) {
                    throw new Error(`xlsx: bad ZIP local header for ${name}`);
                }
                const nameLen = local.readUInt16LE(26);
                const extraLen = local.readUInt16LE(28);
                const dataStart = e.localOffset + 30 + nameLen + extraLen;
                const raw = readAt(fd, e.compressedSize, dataStart);
                if (e.method === 0)
                    return raw;
                if (e.method === 8)
                    return inflateRawSync(raw);
                throw new Error(`xlsx: unsupported ZIP compression method ${e.method}`);
            },
            close() {
                if (closed)
                    return;
                closed = true;
                closeSync(fd);
            },
        };
    }
    catch (err) {
        if (!closed) {
            closed = true;
            closeSync(fd);
        }
        throw err;
    }
}
// ---------------------------------------------------------------------------
// XML ユーティリティ (メタデータ用。シート本体には使わない)
// ---------------------------------------------------------------------------
function decodeEntities(s) {
    return s.replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, (m, e) => {
        switch (e) {
            case 'amp': return '&';
            case 'lt': return '<';
            case 'gt': return '>';
            case 'quot': return '"';
            case 'apos': return "'";
        }
        if (e.startsWith('#x'))
            return String.fromCodePoint(parseInt(e.slice(2), 16));
        if (e.startsWith('#'))
            return String.fromCodePoint(parseInt(e.slice(1), 10));
        return m;
    });
}
function childElements(el, name) {
    const out = [];
    for (const c of el.children) {
        if (typeof c !== 'string' && (name === undefined || c.name === name))
            out.push(c);
    }
    return out;
}
function collectElements(el, name) {
    const out = [];
    for (const c of el.children) {
        if (typeof c === 'string')
            continue;
        if (c.name === name)
            out.push(c);
        out.push(...collectElements(c, name));
    }
    return out;
}
function textContentOfElement(el) {
    let out = '';
    for (const c of el.children)
        out += typeof c === 'string' ? c : textContentOfElement(c);
    return out;
}
// ---------------------------------------------------------------------------
// シート XML の簡易 SAX
// ---------------------------------------------------------------------------
/** タグの開始位置から、引用符内の '>' を無視して最初の '>' を返す。 */
function findTagEnd(s, start) {
    let quote = '';
    for (let i = start; i < s.length; i++) {
        const ch = s[i];
        if (quote !== '') {
            if (ch === quote)
                quote = '';
        }
        else if (ch === '"' || ch === "'") {
            quote = ch;
        }
        else if (ch === '>') {
            return i;
        }
    }
    return -1;
}
/** "<c" で始まり、次が空白・'>'・'/' の位置を探す (<cols> などは除外)。 */
function findCellStart(buf, from) {
    let i = buf.indexOf('<c', from);
    while (i >= 0) {
        const ch = buf[i + 2];
        if (ch === undefined || ch === '>' || ch === '/' || /\s/.test(ch))
            return i;
        i = buf.indexOf('<c', i + 2);
    }
    return -1;
}
function parseAttributes(tag) {
    const attrs = {};
    let i = 1;
    // タグ名
    while (i < tag.length && !/[\s/>]/.test(tag[i]))
        i++;
    for (;;) {
        while (i < tag.length && /\s/.test(tag[i]))
            i++;
        if (i >= tag.length || tag[i] === '/' || tag[i] === '>')
            break;
        const nameStart = i;
        while (i < tag.length && !/[\s=/>]/.test(tag[i]))
            i++;
        const name = tag.slice(nameStart, i);
        while (i < tag.length && /\s/.test(tag[i]))
            i++;
        if (tag[i] !== '=')
            break;
        i++;
        while (i < tag.length && /\s/.test(tag[i]))
            i++;
        const quote = tag[i];
        if (quote !== '"' && quote !== "'")
            break;
        i++;
        const valueStart = i;
        while (i < tag.length && tag[i] !== quote)
            i++;
        attrs[name] = decodeEntities(tag.slice(valueStart, i));
        i++;
    }
    return attrs;
}
/** XML 断片から指定要素の中身を返す。無ければ undefined、空要素なら ''。 */
function findElementInner(xml, tag) {
    let from = 0;
    for (;;) {
        const start = xml.indexOf(`<${tag}`, from);
        if (start < 0)
            return undefined;
        const after = start + 1 + tag.length;
        const ch = xml[after];
        if (ch !== undefined && !/[\s/>]/.test(ch)) {
            from = after;
            continue;
        }
        const gt = findTagEnd(xml, start);
        if (gt < 0)
            return undefined;
        if (xml[gt - 1] === '/')
            return '';
        const close = xml.indexOf(`</${tag}>`, gt + 1);
        if (close < 0)
            return undefined;
        return xml.slice(gt + 1, close);
    }
}
/** XML 断片のテキストノードを連結する (CDATA・コメント対応)。 */
function textContentOfFragment(xml) {
    let out = '';
    let i = 0;
    while (i < xml.length) {
        if (xml.startsWith('<![CDATA[', i)) {
            const j = xml.indexOf(']]>', i);
            if (j < 0) {
                out += xml.slice(i + 9);
                break;
            }
            out += xml.slice(i + 9, j);
            i = j + 3;
            continue;
        }
        if (xml[i] === '<') {
            if (xml.startsWith('<!--', i)) {
                const j = xml.indexOf('-->', i);
                i = j < 0 ? xml.length : j + 3;
                continue;
            }
            const gt = findTagEnd(xml, i);
            i = gt < 0 ? xml.length : gt + 1;
            continue;
        }
        const j = xml.indexOf('<', i);
        const end = j < 0 ? xml.length : j;
        out += decodeEntities(xml.slice(i, end));
        i = end;
    }
    return out;
}
function emitCell(raw, sheet, shared, onCell) {
    const gt = findTagEnd(raw, 0);
    if (gt < 0)
        return;
    const opening = raw.slice(0, gt + 1);
    const attrs = parseAttributes(opening);
    const ref = attrs.r;
    if (!ref)
        return;
    const inner = opening.endsWith('/>') ? '' : raw.slice(gt + 1, raw.length - 4);
    const f = findElementInner(inner, 'f');
    const v = findElementInner(inner, 'v');
    const is = findElementInner(inner, 'is');
    const t = attrs.t;
    const formula = f === undefined ? null : '=' + textContentOfFragment(f);
    let value = null;
    if (t === 'inlineStr') {
        value = is === undefined ? '' : textContentOfFragment(is);
    }
    else if (v !== undefined) {
        const text = textContentOfFragment(v);
        if (t === 's')
            value = shared[Number(text)] ?? '';
        else if (t === 'str')
            value = text;
        else if (t === 'b')
            value = text === '1';
        else if (t === 'e')
            value = parseErrorLiteral(text);
        else
            value = text === '' ? null : Number(text);
    }
    onCell({ sheet, ref, value, formula });
}
function streamSheetXml(data, sheet, shared, onCell) {
    const decoder = new TextDecoder('utf-8');
    let carry = '';
    const feed = (text) => {
        const buf = carry + text;
        let pos = 0;
        for (;;) {
            const start = findCellStart(buf, pos);
            if (start < 0) {
                carry = buf.endsWith('<') ? '<' : '';
                return;
            }
            const gt = findTagEnd(buf, start);
            if (gt < 0) {
                carry = buf.slice(start);
                return;
            }
            if (buf[gt - 1] === '/') {
                emitCell(buf.slice(start, gt + 1), sheet, shared, onCell);
                pos = gt + 1;
                continue;
            }
            const close = buf.indexOf('</c>', gt + 1);
            if (close < 0) {
                carry = buf.slice(start);
                return;
            }
            emitCell(buf.slice(start, close + 4), sheet, shared, onCell);
            pos = close + 4;
        }
    };
    for (let off = 0; off < data.length; off += CHUNK_SIZE) {
        const end = Math.min(off + CHUNK_SIZE, data.length);
        feed(decoder.decode(data.subarray(off, end), { stream: true }));
    }
    feed(decoder.decode());
    if (findCellStart(carry, 0) >= 0) {
        throw new Error('xlsx: truncated sheet XML');
    }
}
// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------
/**
 * .xlsx を読み、セルごとに onCell を呼ぶ。
 *
 * シートは workbook.xml に書かれた順に処理され、セルは行優先で現れる。
 * シート XML の DOM は作らず、ZIP も必要なエントリだけを展開する。
 */
export function readXlsxStream(path, onCell) {
    const zip = openZip(path);
    try {
        const workbookXml = zip.entry('xl/workbook.xml');
        if (!workbookXml)
            throw new Error('xlsx: xl/workbook.xml not found');
        // sharedStrings (文字列テーブル)
        const shared = [];
        const sharedXml = zip.entry('xl/sharedStrings.xml');
        if (sharedXml) {
            const root = parseXml(sharedXml.toString('utf8'));
            for (const si of childElements(root, 'si')) {
                let s = '';
                for (const t of collectElements(si, 't'))
                    s += textContentOfElement(t);
                shared.push(s);
            }
        }
        // 関係 (rId -> シートパス)
        const relTargets = new Map();
        const relsXml = zip.entry('xl/_rels/workbook.xml.rels');
        if (relsXml) {
            const rels = parseXml(relsXml.toString('utf8'));
            for (const rel of childElements(rels, 'Relationship')) {
                if (rel.attrs.Id && rel.attrs.Target) {
                    relTargets.set(rel.attrs.Id, rel.attrs.Target.replace(/^\//, '').replace(/^xl\//, ''));
                }
            }
        }
        const wbEl = parseXml(workbookXml.toString('utf8'));
        const sheetsEl = childElements(wbEl, 'sheets')[0];
        if (!sheetsEl)
            throw new Error('xlsx: no sheets');
        let readable = 0;
        for (const sheetEl of childElements(sheetsEl, 'sheet')) {
            const name = sheetEl.attrs.name ?? 'Sheet1';
            const rid = sheetEl.attrs['r:id'] ?? '';
            const target = relTargets.get(rid) ?? 'worksheets/sheet1.xml';
            const sheetXml = zip.entry(`xl/${target}`);
            if (!sheetXml)
                continue;
            readable++;
            streamSheetXml(sheetXml, name, shared, onCell);
        }
        if (readable === 0)
            throw new Error('xlsx: no readable sheets');
    }
    finally {
        zip.close();
    }
}
