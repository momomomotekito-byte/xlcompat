/**
 * ストリーミング .xlsx (OOXML) ライター。
 *
 * - シート XML を行ごとに生成し、raw deflate で圧縮しながら出力ファイルへ
 *   逐次書き込む。全行をメモリに保持しない。
 * - ZIP は自前で組む。シートの圧縮後サイズは書くまで分からないので、
 *   ローカルヘッダは 0 で書いておき、データ書き込み後に CRC / サイズを
 *   パッチする。セントラルディレクトリは最後にまとめて書く。
 * - 文字列は sharedStrings を使わずインライン文字列 (t="inlineStr")。
 * - 数式は <f>、キャッシュ値は <v>。
 *
 * 外部依存なし。
 *
 * 注意: close(): void は同期 API のため、deflate は createDeflateRaw() が
 * 初期化する native handle を同期的に駆動する。内部 API が使えない環境では
 * 行データをバッファし、close() 時に deflateRawSync でまとめて圧縮する
 * (出力は同じく正しい .xlsx)。
 */

import { constants, createDeflateRaw, deflateRawSync } from 'node:zlib';
import { closeSync, mkdirSync, openSync, writeSync } from 'node:fs';
import { dirname } from 'node:path';
import { formatRef } from './sheet.ts';
import { isError } from './value.ts';
import type { ExcelValue } from './value.ts';

// ---------------------------------------------------------------------------
// CRC32
// ---------------------------------------------------------------------------

const CRC_TABLE: Uint32Array = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
    table[n] = c >>> 0;
  }
  return table;
})();

class Crc32 {
  private crc = 0xffffffff;

  update(data: Buffer): void {
    let crc = this.crc;
    for (let i = 0; i < data.length; i++) {
      crc = CRC_TABLE[(crc ^ data[i]!) & 0xff]! ^ (crc >>> 8);
    }
    this.crc = crc;
  }

  digest(): number {
    return (this.crc ^ 0xffffffff) >>> 0;
  }
}

function crc32(data: Buffer): number {
  const crc = new Crc32();
  crc.update(data);
  return crc.digest();
}

// ---------------------------------------------------------------------------
// ZIP
// ---------------------------------------------------------------------------

const DOS_TIME = 0;
const DOS_DATE = 0x21; // 1980-01-01
const ZIP_FLAG_UTF8 = 0x0800;
const ZIP_METHOD_DEFLATE = 8;

interface CentralRecord {
  name: Buffer;
  crc: number;
  compressedSize: number;
  uncompressedSize: number;
  offset: number;
}

function localHeader(
  name: Buffer,
  crc: number,
  compressedSize: number,
  uncompressedSize: number,
): Buffer {
  const header = Buffer.alloc(30);
  header.writeUInt32LE(0x04034b50, 0); // ローカルファイルヘッダ
  header.writeUInt16LE(20, 4); // version needed
  header.writeUInt16LE(ZIP_FLAG_UTF8, 6);
  header.writeUInt16LE(ZIP_METHOD_DEFLATE, 8);
  header.writeUInt16LE(DOS_TIME, 10);
  header.writeUInt16LE(DOS_DATE, 12);
  header.writeUInt32LE(crc >>> 0, 14);
  header.writeUInt32LE(compressedSize >>> 0, 18);
  header.writeUInt32LE(uncompressedSize >>> 0, 22);
  header.writeUInt16LE(name.length, 26);
  header.writeUInt16LE(0, 28); // extra length
  return header;
}

function centralHeader(record: CentralRecord): Buffer {
  const header = Buffer.alloc(46);
  header.writeUInt32LE(0x02014b50, 0); // セントラルディレクトリ
  header.writeUInt16LE(20, 4); // version made by
  header.writeUInt16LE(20, 6); // version needed
  header.writeUInt16LE(ZIP_FLAG_UTF8, 8);
  header.writeUInt16LE(ZIP_METHOD_DEFLATE, 10);
  header.writeUInt16LE(DOS_TIME, 12);
  header.writeUInt16LE(DOS_DATE, 14);
  header.writeUInt32LE(record.crc >>> 0, 16);
  header.writeUInt32LE(record.compressedSize >>> 0, 20);
  header.writeUInt32LE(record.uncompressedSize >>> 0, 24);
  header.writeUInt16LE(record.name.length, 28);
  header.writeUInt16LE(0, 30); // extra
  header.writeUInt16LE(0, 32); // comment
  header.writeUInt16LE(0, 34); // disk number
  header.writeUInt16LE(0, 36); // internal attrs
  header.writeUInt32LE(0, 38); // external attrs
  header.writeUInt32LE(record.offset >>> 0, 42);
  return header;
}

// ---------------------------------------------------------------------------
// 同期 deflate
// ---------------------------------------------------------------------------

/** zlib の native handle (Node 内部) の最小インターフェース。 */
interface ZlibHandle {
  writeSync(
    flush: number,
    input: Buffer,
    inOff: number,
    inLen: number,
    out: Buffer,
    outOff: number,
    outLen: number,
  ): void;
  close(): void;
}

interface DeflateInternals {
  _handle?: ZlibHandle;
  _writeState?: Uint32Array;
}

const OUT_CHUNK = 64 * 1024;

/**
 * createDeflateRaw() の native handle を同期的に回して raw deflate する。
 *
 * handle は (flush, in, inOff, inLen, out, outOff, outLen) を取り、
 * _writeState には書き込み後の [avail_out, avail_in] が入る。
 * 内部 API が無い場合は行データをバッファし finish() でまとめて圧縮する。
 */
class SheetDeflater {
  private handle: ZlibHandle | undefined;
  private state: Uint32Array | undefined;
  private stream: ReturnType<typeof createDeflateRaw> | undefined;
  private pending: Buffer[] = [];
  private finished = false;

  constructor() {
    const stream = createDeflateRaw();
    const internals = stream as unknown as DeflateInternals;
    if (internals._handle !== undefined && internals._writeState !== undefined) {
      this.stream = stream; // handle 使用中は GC されないように保持する
      this.handle = internals._handle;
      this.state = internals._writeState;
    }
  }

  /** 入力チャンクを圧縮し、生成された圧縮バイト列を返す。 */
  push(chunk: Buffer): Buffer {
    if (this.handle === undefined || this.state === undefined) {
      this.pending.push(chunk);
      return Buffer.alloc(0);
    }
    return this.run(chunk, constants.Z_NO_FLUSH);
  }

  /** ストリームを終端し、残りの圧縮バイト列を返す。 */
  finish(): Buffer {
    if (this.finished) return Buffer.alloc(0);
    this.finished = true;

    if (this.handle === undefined || this.state === undefined) {
      const all = Buffer.concat(this.pending);
      this.pending = [];
      return deflateRawSync(all);
    }

    const tail = this.run(Buffer.alloc(0), constants.Z_FINISH);
    this.handle.close();
    this.stream = undefined;
    this.handle = undefined;
    this.state = undefined;
    return tail;
  }

  private run(chunk: Buffer, flush: number): Buffer {
    const handle = this.handle!;
    const state = this.state!;
    const out = Buffer.allocUnsafe(OUT_CHUNK);
    const parts: Buffer[] = [];
    let inOff = 0;
    let availIn = chunk.length;

    for (;;) {
      state[0] = OUT_CHUNK; // avail_out
      state[1] = availIn; // avail_in
      handle.writeSync(flush, chunk, inOff, availIn, out, 0, OUT_CHUNK);

      const produced = OUT_CHUNK - state[0]!;
      const consumed = availIn - state[1]!;
      inOff += consumed;
      availIn = state[1]!;
      if (produced > 0) parts.push(Buffer.from(out.subarray(0, produced)));

      if (flush === constants.Z_FINISH) {
        // 出力が尽きるまで回す
        if (produced === 0) break;
      } else if (availIn === 0 && produced < OUT_CHUNK) {
        // 入力を使い切り、出力バッファにも余裕がある -> 一旦終わり
        break;
      }
    }

    if (parts.length === 1) return parts[0]!;
    return Buffer.concat(parts);
  }
}

// ---------------------------------------------------------------------------
// XML ユーティリティ
// ---------------------------------------------------------------------------

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

function escapeXml(value: string): string {
  return value.replace(/[&<>"']/g, (ch) => {
    switch (ch) {
      case '&': return '&amp;';
      case '<': return '&lt;';
      case '>': return '&gt;';
      case '"': return '&quot;';
      default: return '&apos;';
    }
  });
}

function numberText(n: number): string {
  if (Object.is(n, -0)) return '0';
  return String(n);
}

function cellXml(ref: string, value: ExcelValue, formula: string | undefined): string {
  const attrs: string[] = [`r="${ref}"`];
  let body = '';

  if (formula !== undefined) {
    const text = formula.startsWith('=') ? formula.slice(1) : formula;
    body += `<f>${escapeXml(text)}</f>`;
  }

  if (value === null) {
    // 空セル: <v> も <is> も書かない
  } else if (typeof value === 'number') {
    body += `<v>${numberText(value)}</v>`;
  } else if (typeof value === 'boolean') {
    attrs.push('t="b"');
    body += `<v>${value ? 1 : 0}</v>`;
  } else if (typeof value === 'string') {
    if (formula !== undefined) {
      // 数式のキャッシュ値が文字列
      attrs.push('t="str"');
      body += `<v>${escapeXml(value)}</v>`;
    } else {
      attrs.push('t="inlineStr"');
      body += `<is><t xml:space="preserve">${escapeXml(value)}</t></is>`;
    }
  } else if (isError(value)) {
    attrs.push('t="e"');
    body += `<v>${escapeXml(value.code)}</v>`;
  }

  return `<c ${attrs.join(' ')}>${body}</c>`;
}

function contentTypesXml(): string {
  return (
    `${XML_DECL}` +
    `<Types xmlns="${CONTENT_TYPES_NS}">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
    `</Types>`
  );
}

function rootRelsXml(): string {
  return (
    `${XML_DECL}` +
    `<Relationships xmlns="${RELS_NS}">` +
    `<Relationship Id="rId1" Type="${DOC_REL_NS}/officeDocument" Target="xl/workbook.xml"/>` +
    `</Relationships>`
  );
}

function workbookXml(sheetName: string): string {
  return (
    `${XML_DECL}` +
    `<workbook xmlns="${SHEET_NS}" xmlns:r="${DOC_REL_NS}">` +
    `<sheets><sheet name="${escapeXml(sheetName)}" sheetId="1" r:id="rId1"/></sheets>` +
    `</workbook>`
  );
}

function workbookRelsXml(): string {
  return (
    `${XML_DECL}` +
    `<Relationships xmlns="${RELS_NS}">` +
    `<Relationship Id="rId1" Type="${DOC_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>` +
    `</Relationships>`
  );
}

const SHEET_HEADER =
  `${XML_DECL}<worksheet xmlns="${SHEET_NS}"><sheetData>`;
const SHEET_FOOTER = `</sheetData></worksheet>`;

// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------

/**
 * .xlsx をストリーミング書き込みする。
 *
 * 行・列は 0 始まり (Sheet / parseRef と同じ規約)。
 * `writeRow(0, [{ col: 0, value: 42 }])` は A1 に 42 を書く。
 */
export class XlsxStreamWriter {
  private readonly path: string;
  private readonly sheetName: string;
  private readonly fd: number;
  private offset = 0;

  private readonly deflater: SheetDeflater;
  private readonly crc: Crc32;
  private readonly sheetNameBuf: Buffer;
  private readonly sheetHeaderOffset: number;
  private sheetCompressedSize = 0;
  private sheetUncompressedSize = 0;

  private readonly central: CentralRecord[] = [];
  private closed = false;

  constructor(path: string, sheetName = 'Sheet1') {
    this.path = path;
    this.sheetName = sheetName;

    const dir = dirname(path);
    if (dir !== '' && dir !== '.') mkdirSync(dir, { recursive: true });
    this.fd = openSync(path, 'w');
    this.deflater = new SheetDeflater();
    this.crc = new Crc32();
    this.sheetNameBuf = Buffer.from('xl/worksheets/sheet1.xml', 'utf8');

    // 固定パーツ (小さいのでまとめて圧縮)
    this.writeEntry('[Content_Types].xml', Buffer.from(contentTypesXml(), 'utf8'));
    this.writeEntry('_rels/.rels', Buffer.from(rootRelsXml(), 'utf8'));
    this.writeEntry('xl/workbook.xml', Buffer.from(workbookXml(this.sheetName), 'utf8'));
    this.writeEntry('xl/_rels/workbook.xml.rels', Buffer.from(workbookRelsXml(), 'utf8'));

    // シート: サイズ未確定のヘッダを書いておき、close() でパッチする
    this.sheetHeaderOffset = this.offset;
    this.writeRaw(localHeader(this.sheetNameBuf, 0, 0, 0));
    this.writeRaw(this.sheetNameBuf);
    this.pushXml(SHEET_HEADER);
  }

  /** 1 行分のセルを書き込む。rowIndex / col は 0 始まり。 */
  writeRow(
    rowIndex: number,
    cells: { col: number; value: ExcelValue; formula?: string }[],
  ): void {
    if (this.closed) throw new Error('XlsxStreamWriter: already closed');

    let xml = `<row r="${rowIndex + 1}">`;
    for (const cell of cells) {
      xml += cellXml(formatRef(cell.col, rowIndex), cell.value, cell.formula);
    }
    xml += '</row>';
    this.pushXml(xml);
  }

  /** シートを終端し、ZIP を完成させる。以降 writeRow はできない。 */
  close(): void {
    if (this.closed) return;
    this.closed = true;

    this.pushXml(SHEET_FOOTER);
    const tail = this.deflater.finish();
    if (tail.length > 0) {
      this.writeRaw(tail);
      this.sheetCompressedSize += tail.length;
    }

    // ローカルヘッダ (crc, compressedSize, uncompressedSize) を後から埋める
    const crc = this.crc.digest();
    const patch = Buffer.alloc(12);
    patch.writeUInt32LE(crc, 0);
    patch.writeUInt32LE(this.sheetCompressedSize, 4);
    patch.writeUInt32LE(this.sheetUncompressedSize, 8);
    writeSync(this.fd, patch, 0, patch.length, this.sheetHeaderOffset + 14);

    this.central.push({
      name: this.sheetNameBuf,
      crc,
      compressedSize: this.sheetCompressedSize,
      uncompressedSize: this.sheetUncompressedSize,
      offset: this.sheetHeaderOffset,
    });

    this.writeCentralDirectory();
    closeSync(this.fd);
  }

  // -------------------------------------------------------------------------
  // 内部
  // -------------------------------------------------------------------------

  private pushXml(text: string): void {
    const chunk = Buffer.from(text, 'utf8');
    this.crc.update(chunk);
    this.sheetUncompressedSize += chunk.length;
    const compressed = this.deflater.push(chunk);
    if (compressed.length > 0) {
      this.writeRaw(compressed);
      this.sheetCompressedSize += compressed.length;
    }
  }

  /** 小さなパーツを 1 エントリとして書く。 */
  private writeEntry(name: string, data: Buffer): void {
    const nameBuf = Buffer.from(name, 'utf8');
    const compressed = deflateRawSync(data);
    const crc = crc32(data);
    const offset = this.offset;

    this.writeRaw(localHeader(nameBuf, crc, compressed.length, data.length));
    this.writeRaw(nameBuf);
    this.writeRaw(compressed);

    this.central.push({
      name: nameBuf,
      crc,
      compressedSize: compressed.length,
      uncompressedSize: data.length,
      offset,
    });
  }

  private writeRaw(data: Buffer): void {
    let written = 0;
    while (written < data.length) {
      written += writeSync(this.fd, data, written, data.length - written);
    }
    this.offset += data.length;
  }

  private writeCentralDirectory(): void {
    const start = this.offset;
    const parts: Buffer[] = [];
    for (const record of this.central) {
      parts.push(centralHeader(record), record.name);
    }
    const central = Buffer.concat(parts);
    this.writeRaw(central);

    // セントラルディレクトリ終端 (EOCD)
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(0, 4); // disk
    eocd.writeUInt16LE(0, 6); // central dir disk
    eocd.writeUInt16LE(this.central.length, 8);
    eocd.writeUInt16LE(this.central.length, 10);
    eocd.writeUInt32LE(central.length, 12);
    eocd.writeUInt32LE(start, 16);
    eocd.writeUInt16LE(0, 20); // comment length
    this.writeRaw(eocd);
  }
}
