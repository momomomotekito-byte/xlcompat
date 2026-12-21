/**
 * 最小限の .ods (OpenDocument Spreadsheet) ライター。
 *
 * - ZIP は Node の zlib (deflateRaw) だけで組む。mimetype だけは
 *   ODF の規定どおり先頭に STORED で入れる
 * - content.xml を文字列連結で生成し、XML 特殊文字をエスケープする
 * - 数値・文字列・真偽値・エラー・数式を書き出す
 * - 空セル・空行は number-columns-repeated / number-rows-repeated で
 *   位置を保ったまま圧縮する (読み戻しで行・列がずれないように)
 *
 * 外部依存なし。
 */

import { deflateRawSync } from 'node:zlib';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { parseRef } from './sheet.ts';
import type { Sheet } from './sheet.ts';
import type { Workbook } from './workbook.ts';
import type { ExcelValue } from './value.ts';
import { isError } from './value.ts';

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

function crc32(data: Buffer): number {
  let crc = 0xffffffff;
  for (let i = 0; i < data.length; i++) {
    crc = CRC_TABLE[(crc ^ data[i]!) & 0xff]! ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

// ---------------------------------------------------------------------------
// ZIP
// ---------------------------------------------------------------------------

interface ZipFile {
  name: string;
  data: Buffer;
  /** true なら無圧縮 (STORED)。mimetype 用。 */
  store?: boolean;
}

const DOS_TIME = 0;
const DOS_DATE = 0x21; // 1980-01-01

function buildZip(files: ZipFile[]): Buffer {
  const localChunks: Buffer[] = [];
  const centralChunks: Buffer[] = [];
  let offset = 0;

  for (const file of files) {
    const nameBuf = Buffer.from(file.name, 'utf8');
    const method = file.store ? 0 : 8;
    const compressed = file.store ? file.data : deflateRawSync(file.data);
    const crc = crc32(file.data);

    // ローカルファイルヘッダ 0x04034b50
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4); // version needed
    local.writeUInt16LE(0x0800, 6); // UTF-8 フラグ
    local.writeUInt16LE(method, 8);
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
    central.writeUInt16LE(method, 10);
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
// XML ユーティリティ
// ---------------------------------------------------------------------------

const XML_DECL = '<?xml version="1.0" encoding="UTF-8"?>';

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

// ---------------------------------------------------------------------------
// 名前空間
// ---------------------------------------------------------------------------

const NS_OFFICE = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0';
const NS_TABLE = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0';
const NS_TEXT = 'urn:oasis:names:tc:opendocument:xmlns:text:1.0';
const NS_MANIFEST = 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0';
const NS_META = 'urn:oasis:names:tc:opendocument:xmlns:meta:1.0';

// ---------------------------------------------------------------------------
// 数式 (Excel -> ODF)
// ---------------------------------------------------------------------------

/** 参照トークン。関数呼び出し (LOG10() 等) や識別子の一部は除外する。 */
const REF_PATTERN =
  /(?<![\w.])(?:([A-Za-z_][\w.]*)!)?(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?(?![\w(])/g;

function normalizeRefPart(ref: string): string {
  return ref.replace(/\$/g, '').toUpperCase();
}

function convertRefs(segment: string): string {
  return segment.replace(REF_PATTERN, (_m, sheet: string | undefined, first: string, second: string | undefined) => {
    const prefix = sheet === undefined ? '.' : `${sheet}.`;
    let out = `[${prefix}${normalizeRefPart(first)}`;
    if (second !== undefined) out += `:${normalizeRefPart(second)}`;
    return out + ']';
  });
}

/**
 * Excel 形式の数式 (=A1+A2, =SUM(A1:A3), =Sheet2!B1) を
 * ODF 形式 (of:=[.A1]+[.A2]) に best-effort で変換する。
 * 文字列リテラル ("..." 内) は変換しない。
 */
export function excelFormulaToOdf(formula: string): string {
  const body = formula.startsWith('=') ? formula.slice(1) : formula;
  let out = '';
  let buf = '';
  let inString = false;

  const flush = (): void => {
    if (buf !== '') {
      out += convertRefs(buf);
      buf = '';
    }
  };

  for (const ch of body) {
    if (ch === '"') {
      flush();
      out += ch;
      inString = !inString;
    } else if (inString) {
      out += ch;
    } else {
      buf += ch;
    }
  }
  flush();

  return `of:=${out}`;
}

// ---------------------------------------------------------------------------
// セル・行・シート
// ---------------------------------------------------------------------------

interface CellRecord {
  col: number;
  row: number;
  value: ExcelValue;
  formula: string | undefined;
}

function cellXml(cell: CellRecord): string {
  const attrs: string[] = [];
  let paragraph: string | undefined;

  if (cell.formula !== undefined) {
    attrs.push(`table:formula="${escapeXml(excelFormulaToOdf(cell.formula))}"`);
  }

  const value = cell.value;
  if (value === null) {
    // 数式のみ (キャッシュ値なし) は value 属性を書かない
  } else if (typeof value === 'number') {
    attrs.push('office:value-type="float"', `office:value="${numberText(value)}"`);
    paragraph = numberText(value);
  } else if (typeof value === 'boolean') {
    attrs.push('office:value-type="boolean"', `office:boolean-value="${value ? 'true' : 'false'}"`);
    paragraph = value ? 'TRUE' : 'FALSE';
  } else if (typeof value === 'string') {
    attrs.push('office:value-type="string"');
    paragraph = value;
  } else if (isError(value)) {
    // エラーは文字列として書き出す (読み戻しでは文字列になる)
    attrs.push('office:value-type="string"');
    paragraph = value.code;
  }

  const attrText = attrs.length === 0 ? '' : ` ${attrs.join(' ')}`;
  const body = paragraph === undefined ? '' : `<text:p>${escapeXml(paragraph)}</text:p>`;
  return `<table:table-cell${attrText}>${body}</table:table-cell>`;
}

/** 1 行分のセル。空列は number-columns-repeated で埋める。 */
function rowXml(cells: Map<number, CellRecord>): string {
  const maxCol = Math.max(...cells.keys());
  const parts: string[] = [];
  let col = 0;
  while (col <= maxCol) {
    const cell = cells.get(col);
    if (cell) {
      parts.push(cellXml(cell));
      col++;
      continue;
    }
    let gap = 1;
    while (col + gap <= maxCol && !cells.has(col + gap)) gap++;
    parts.push(
      gap === 1
        ? '<table:table-cell/>'
        : `<table:table-cell table:number-columns-repeated="${gap}"/>`,
    );
    col += gap;
  }
  return `<table:table-row>${parts.join('')}</table:table-row>`;
}

function sheetTableXml(sheet: Sheet): string {
  const rows = new Map<number, Map<number, CellRecord>>();

  const place = (ref: string, value: ExcelValue, formula: string | undefined): void => {
    const { col, row } = parseRef(ref);
    let line = rows.get(row);
    if (!line) {
      line = new Map();
      rows.set(row, line);
    }
    line.set(col, { col, row, value, formula });
  };

  for (const [ref, value] of sheet.cellEntries()) {
    place(ref, value, sheet.getFormula(ref));
  }
  for (const [ref, formula] of sheet.formulaEntries()) {
    const existing = rows.get(parseRef(ref).row)?.get(parseRef(ref).col);
    if (existing) {
      existing.formula = formula;
    } else {
      place(ref, sheet.get(ref), formula);
    }
  }

  // 値も数式も無いセルは書かない
  for (const [row, line] of rows) {
    for (const [col, cell] of line) {
      if (cell.value === null && cell.formula === undefined) line.delete(col);
    }
    if (line.size === 0) rows.delete(row);
  }

  const maxRow = rows.size === 0 ? -1 : Math.max(...rows.keys());
  const maxCol = rows.size === 0
    ? -1
    : Math.max(...[...rows.values()].map((line) => Math.max(...line.keys())));

  const columns =
    maxCol < 0
      ? ''
      : Array.from({ length: maxCol + 1 }, () => '<table:table-column/>').join('');

  const body: string[] = [];
  let row = 0;
  while (row <= maxRow) {
    const line = rows.get(row);
    if (line) {
      body.push(rowXml(line));
      row++;
    } else {
      let repeat = 1;
      while (row + repeat <= maxRow && !rows.has(row + repeat)) repeat++;
      body.push(
        repeat === 1
          ? '<table:table-row/>'
          : `<table:table-row table:number-rows-repeated="${repeat}"/>`,
      );
      row += repeat;
    }
  }

  return (
    `<table:table table:name="${escapeXml(sheet.name)}">` +
    `${columns}${body.join('')}</table:table>`
  );
}

// ---------------------------------------------------------------------------
// content.xml / styles.xml / meta.xml / manifest
// ---------------------------------------------------------------------------

function contentXml(workbook: Workbook): string {
  const tables = workbook
    .sheetNames()
    .map((name) => workbook.getSheet(name))
    .filter((sheet): sheet is Sheet => sheet !== undefined)
    .map(sheetTableXml)
    .join('');

  return (
    `${XML_DECL}` +
    `<office:document-content ` +
    `xmlns:office="${NS_OFFICE}" ` +
    `xmlns:table="${NS_TABLE}" ` +
    `xmlns:text="${NS_TEXT}" ` +
    `office:version="1.2">` +
    `<office:body><office:spreadsheet>${tables}</office:spreadsheet></office:body>` +
    `</office:document-content>`
  );
}

function stylesXml(): string {
  return (
    `${XML_DECL}` +
    `<office:document-styles xmlns:office="${NS_OFFICE}" office:version="1.2">` +
    `<office:styles/></office:document-styles>`
  );
}

function metaXml(): string {
  return (
    `${XML_DECL}` +
    `<office:document-meta xmlns:office="${NS_OFFICE}" xmlns:meta="${NS_META}" office:version="1.2">` +
    `<office:meta/></office:document-meta>`
  );
}

function manifestXml(): string {
  const entry = (path: string, mediaType: string): string =>
    `<manifest:file-entry manifest:full-path="${path}" manifest:media-type="${mediaType}"/>`;

  return (
    `${XML_DECL}` +
    `<manifest:manifest xmlns:manifest="${NS_MANIFEST}" manifest:version="1.2">` +
    entry('/', 'application/vnd.oasis.opendocument.spreadsheet') +
    entry('content.xml', 'text/xml') +
    entry('styles.xml', 'text/xml') +
    entry('meta.xml', 'text/xml') +
    `</manifest:manifest>`
  );
}

// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------

/** Workbook を .ods のバイト列に変換する。 */
export function writeOdsBuffer(workbook: Workbook): Buffer {
  const files: ZipFile[] = [
    {
      name: 'mimetype',
      data: Buffer.from('application/vnd.oasis.opendocument.spreadsheet', 'utf8'),
      store: true,
    },
    { name: 'content.xml', data: Buffer.from(contentXml(workbook), 'utf8') },
    { name: 'styles.xml', data: Buffer.from(stylesXml(), 'utf8') },
    { name: 'meta.xml', data: Buffer.from(metaXml(), 'utf8') },
    { name: 'META-INF/manifest.xml', data: Buffer.from(manifestXml(), 'utf8') },
  ];
  return buildZip(files);
}

/** Workbook を .ods としてファイルに保存する。 */
export function writeOds(workbook: Workbook, path: string): void {
  const data = writeOdsBuffer(workbook);
  const dir = dirname(path);
  if (dir !== '' && dir !== '.') mkdirSync(dir, { recursive: true });
  writeFileSync(path, data);
}
