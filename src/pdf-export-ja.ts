/**
 * シートを日本語対応の PDF (A4) に出力する。
 *
 * 既存の ASCII 版 (src/pdf-export.ts) と同じレイアウト (罫線・改ページ・
 * 数値書式) を使いつつ、TrueType フォントを埋め込んで日本語を描画する。
 *
 * 生成する PDF の構造:
 *   - Catalog / Pages / Page (複数) / Content stream
 *   - Type0 フォント (/F1):
 *       Type0 (/Encoding /Identity-H, /ToUnicode)
 *         -> CIDFontType2 (/CIDToGIDMap /Identity, /W)
 *              -> FontDescriptor (/FontFile2 = 埋め込み TrueType)
 *   - テキストは UTF-16BE の hex 文字列 <....> Tj (グリフ ID を並べる)
 *   - xref テーブル + trailer + %%EOF
 *
 * フォント:
 *   - options.fontPath があればそれを使う (TTF / TTC)。
 *   - 省略時は C:\Windows\Fonts から候補を探す。
 *   - TTC は 'ttcf' ヘッダの先頭フォントオフセットを使い、テーブルを
 *     詰め直して単体 TTF にしてから埋め込む。
 *   - フォントが全く見つからない環境では例外にせず、ASCII 版の
 *     sheetToPdf にフォールバックする。
 *
 * 対応範囲:
 *   - A4 縦 (既定) / 横 (options.landscape)
 *   - 罫線付きの表、行数の多いシートの改ページ (ASCII 版と同じ)
 *   - 数値は formatValue でセルの書式を適用
 *   - cmap の format 4 / 12 (必要なら 0 / 6) を読んで Unicode -> グリフ ID を解決
 *   - /ToUnicode は実際に使ったグリフだけを bfchar で出力
 *   - フォントのサブセット化はしない (全テーブルを埋め込む)
 */

import { existsSync, readFileSync } from 'node:fs';
import { join } from 'node:path';

import type { Workbook } from './workbook.ts';
import type { Sheet } from './sheet.ts';
import { formatRef, parseRef } from './sheet.ts';
import type { ExcelValue } from './value.ts';
import { XlError } from './value.ts';
import { formatValue } from './format.ts';
import { sheetToPdf } from './pdf-export.ts';

// ---------------------------------------------------------------------------
// 定数
// ---------------------------------------------------------------------------

/** A4 の短辺/長辺 (pt)。 */
const A4_SHORT = 595.28;
const A4_LONG = 841.89;
const MARGIN = 36;
const ROW_HEIGHT = 16;
const FONT_SIZE = 9;
const MIN_COL_WIDTH = 40;
const MAX_COL_WIDTH = 180;
const CELL_PADDING = 2;
/** 各ページ上部のタイトル領域の高さ。 */
const TITLE_HEIGHT = 22;
/** 各ページ下部のフッター (ページ番号) 領域の高さ。 */
const FOOTER_HEIGHT = 16;

/** フォント候補 (優先順)。 */
const FONT_CANDIDATES = [
  'msgothic.ttc',
  'YuGothM.ttc',
  'meiryo.ttc',
  'BIZ-UDGothicR.ttc',
  'arial.ttf',
];

// ---------------------------------------------------------------------------
// バイト読み取りヘルパ
// ---------------------------------------------------------------------------

function u16(data: Buffer, offset: number): number {
  return data.readUInt16BE(offset);
}

function i16(data: Buffer, offset: number): number {
  return data.readInt16BE(offset);
}

function u32(data: Buffer, offset: number): number {
  return data.readUInt32BE(offset);
}

function tagAt(data: Buffer, offset: number): string {
  return data.toString('latin1', offset, offset + 4);
}

// ---------------------------------------------------------------------------
// TrueType フォントの解析
// ---------------------------------------------------------------------------

interface FontTable {
  tag: string;
  offset: number;
  length: number;
}

interface LoadedFont {
  /** PDF の BaseFont に使う名前 (英数字のみ)。 */
  name: string;
  /** 単体 TTF として詰め直したフォントデータ。 */
  data: Buffer;
  unitsPerEm: number;
  ascender: number;
  descender: number;
  bbox: [number, number, number, number];
  glyphFor(codePoint: number): number;
  /** グリフの advance width (font units)。 */
  advance(gid: number): number;
  /** 1000 単位の text space での幅。 */
  width1000(gid: number): number;
}

/** cmap サブテーブルから Unicode -> グリフ ID の関数を作る。 */
function buildCmapLookup(data: Buffer, cmapOffset: number): (codePoint: number) => number {
  const numTables = u16(data, cmapOffset + 2);
  let bestScore = -1;
  let bestOffset = -1;
  for (let i = 0; i < numTables; i++) {
    const rec = cmapOffset + 4 + i * 8;
    const platform = u16(data, rec);
    const encoding = u16(data, rec + 2);
    const sub = cmapOffset + u32(data, rec + 4);
    const format = u16(data, sub);
    let score = -1;
    if (format === 12 && ((platform === 3 && encoding === 10) || platform === 0)) score = 4;
    else if (format === 4 && ((platform === 3 && encoding === 1) || platform === 0)) score = 3;
    else if (format === 12) score = 2;
    else if (format === 4) score = 1;
    else if (format === 6) score = 0;
    if (score > bestScore) {
      bestScore = score;
      bestOffset = sub;
    }
  }
  if (bestOffset < 0) return () => 0;

  const format = u16(data, bestOffset);

  if (format === 12) {
    const numGroups = u32(data, bestOffset + 12);
    const groups = bestOffset + 16;
    return (cp: number): number => {
      let lo = 0;
      let hi = numGroups - 1;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        const g = groups + mid * 12;
        const start = u32(data, g);
        const end = u32(data, g + 4);
        if (cp < start) hi = mid - 1;
        else if (cp > end) lo = mid + 1;
        else return u32(data, g + 8) + (cp - start);
      }
      return 0;
    };
  }

  if (format === 4) {
    const segCountX2 = u16(data, bestOffset + 6);
    const segCount = segCountX2 / 2;
    const endCodes = bestOffset + 14;
    const startCodes = endCodes + segCountX2 + 2;
    const idDelta = startCodes + segCountX2;
    const idRangeOffset = idDelta + segCountX2;
    return (cp: number): number => {
      if (cp > 0xffff) return 0;
      // endCode >= cp となる最初のセグメントを二分探索する。
      let lo = 0;
      let hi = segCount - 1;
      let seg = -1;
      while (lo <= hi) {
        const mid = (lo + hi) >> 1;
        if (u16(data, endCodes + mid * 2) >= cp) {
          seg = mid;
          hi = mid - 1;
        } else {
          lo = mid + 1;
        }
      }
      if (seg < 0) return 0;
      const start = u16(data, startCodes + seg * 2);
      if (cp < start) return 0;
      const rangeOffset = u16(data, idRangeOffset + seg * 2);
      const delta = i16(data, idDelta + seg * 2);
      if (rangeOffset === 0) return (cp + delta) & 0xffff;
      const address = idRangeOffset + seg * 2 + rangeOffset + (cp - start) * 2;
      if (address + 2 > data.length) return 0;
      const gid = u16(data, address);
      return gid === 0 ? 0 : (gid + delta) & 0xffff;
    };
  }

  if (format === 6) {
    const firstCode = u16(data, bestOffset + 6);
    const entryCount = u16(data, bestOffset + 8);
    const glyphs = bestOffset + 10;
    return (cp: number): number => {
      const idx = cp - firstCode;
      if (idx < 0 || idx >= entryCount) return 0;
      return u16(data, glyphs + idx * 2);
    };
  }

  if (format === 0) {
    return (cp: number): number => (cp < 256 ? data[bestOffset + 6 + cp] ?? 0 : 0);
  }

  return () => 0;
}

/** Buffer の一部の 32bit チェックサム (4 バイト境界まで 0 詰め)。 */
function checksum(data: Buffer, offset: number, length: number): number {
  let sum = 0;
  for (let i = 0; i < length; i += 4) {
    const a = i < length ? data[offset + i] ?? 0 : 0;
    const b = i + 1 < length ? data[offset + i + 1] ?? 0 : 0;
    const c = i + 2 < length ? data[offset + i + 2] ?? 0 : 0;
    const d = i + 3 < length ? data[offset + i + 3] ?? 0 : 0;
    sum = (sum + (((a << 24) | (b << 16) | (c << 8) | d) >>> 0)) >>> 0;
  }
  return sum;
}

/**
 * TTC の 1 フォント (テーブル集合) を単体 TTF に詰め直す。
 * テーブルはタグ順に並べ、4 バイト境界に揃える。head の
 * checkSumAdjustment も正しく計算する。
 */
function buildStandaloneTtf(data: Buffer, tables: Map<string, FontTable>): Buffer {
  const tags = [...tables.keys()].filter((t) => t !== 'DSIG').sort();
  const numTables = tags.length;
  const headerSize = 12 + numTables * 16;

  interface Entry {
    tag: string;
    offset: number;
    length: number;
    padded: number;
    source: Buffer;
  }
  const entries: Entry[] = [];
  let cursor = headerSize;
  for (const tag of tags) {
    const t = tables.get(tag)!;
    const source = data.subarray(t.offset, t.offset + t.length);
    const padded = (t.length + 3) & ~3;
    entries.push({ tag, offset: cursor, length: t.length, padded, source });
    cursor += padded;
  }

  const out = Buffer.alloc(cursor);
  out.writeUInt32BE(0x00010000, 0);
  out.writeUInt16BE(numTables, 4);
  let entrySelector = 0;
  while ((1 << (entrySelector + 1)) <= numTables) entrySelector++;
  const searchRange = (1 << entrySelector) * 16;
  out.writeUInt16BE(searchRange, 6);
  out.writeUInt16BE(entrySelector, 8);
  out.writeUInt16BE(numTables * 16 - searchRange, 10);

  let headOffset = -1;
  entries.forEach((e, i) => {
    e.source.copy(out, e.offset);
    // テーブルチェックサム (head は checkSumAdjustment を 0 として計算)。
    let sum: number;
    if (e.tag === 'head') {
      const tmp = Buffer.from(e.source);
      tmp.writeUInt32BE(0, 8);
      sum = checksum(tmp, 0, tmp.length);
      headOffset = e.offset;
    } else {
      sum = checksum(e.source, 0, e.length);
    }
    const rec = 12 + i * 16;
    out.write(e.tag, rec, 4, 'latin1');
    out.writeUInt32BE(sum >>> 0, rec + 4);
    out.writeUInt32BE(e.offset, rec + 8);
    out.writeUInt32BE(e.length, rec + 12);
  });

  if (headOffset >= 0) {
    out.writeUInt32BE(0, headOffset + 8);
    const whole = checksum(out, 0, out.length);
    out.writeUInt32BE((0xb1b0afba - whole) >>> 0, headOffset + 8);
  }
  return out;
}

function sanitizeFontName(filePath: string): string {
  const base = filePath.split(/[\\/]/).pop() ?? 'EmbeddedFont';
  const stem = base.replace(/\.[^.]+$/, '');
  const cleaned = stem.replace(/[^A-Za-z0-9]/g, '');
  return cleaned.length > 0 ? cleaned : 'EmbeddedFont';
}

/** フォントを読み込む。見つからない場合は null、明示指定の失敗は例外。 */
function loadFont(fontPath?: string): LoadedFont | null {
  let chosen: string | null = null;
  if (fontPath !== undefined) {
    if (!existsSync(fontPath)) throw new Error(`Font not found: ${fontPath}`);
    chosen = fontPath;
  } else {
    const dir = join(process.env.WINDIR ?? 'C:\\Windows', 'Fonts');
    for (const candidate of FONT_CANDIDATES) {
      const full = join(dir, candidate);
      if (existsSync(full)) {
        chosen = full;
        break;
      }
    }
  }
  if (chosen === null) return null;

  const data = readFileSync(chosen);

  // TTC なら先頭フォントの sfnt オフセットを取り出す。
  let sfntOffset = 0;
  if (data.length >= 12 && tagAt(data, 0) === 'ttcf') {
    const numFonts = u32(data, 8);
    if (numFonts < 1 || data.length < 16) throw new Error(`Invalid TTC: ${chosen}`);
    sfntOffset = u32(data, 12);
  }

  if (sfntOffset + 12 > data.length) throw new Error(`Invalid font: ${chosen}`);
  const numTables = u16(data, sfntOffset + 4);
  const tables = new Map<string, FontTable>();
  for (let i = 0; i < numTables; i++) {
    const rec = sfntOffset + 12 + i * 16;
    if (rec + 16 > data.length) throw new Error(`Invalid font table directory: ${chosen}`);
    const tag = tagAt(data, rec);
    const offset = u32(data, rec + 8);
    const length = u32(data, rec + 12);
    if (offset + length > data.length) throw new Error(`Invalid font table ${tag}: ${chosen}`);
    tables.set(tag, { tag, offset, length });
  }

  for (const required of ['cmap', 'head', 'hhea', 'hmtx', 'maxp']) {
    if (!tables.has(required)) throw new Error(`Font missing ${required}: ${chosen}`);
  }

  const head = tables.get('head')!;
  const hhea = tables.get('hhea')!;
  const hmtx = tables.get('hmtx')!;
  const maxp = tables.get('maxp')!;
  const cmap = tables.get('cmap')!;

  const unitsPerEm = u16(data, head.offset + 18);
  const bbox: [number, number, number, number] = [
    i16(data, head.offset + 36),
    i16(data, head.offset + 38),
    i16(data, head.offset + 40),
    i16(data, head.offset + 42),
  ];
  const ascender = i16(data, hhea.offset + 4);
  const descender = i16(data, hhea.offset + 6);
  const numberOfHMetrics = u16(data, hhea.offset + 34) || 1;
  const numGlyphs = u16(data, maxp.offset + 4);
  const glyphFor = buildCmapLookup(data, cmap.offset);

  const advance = (gid: number): number => {
    const idx = Math.min(gid, numberOfHMetrics - 1);
    const pos = hmtx.offset + idx * 4;
    if (pos + 2 > data.length) return unitsPerEm / 2;
    return u16(data, pos);
  };

  const standalone = buildStandaloneTtf(data, tables);

  return {
    name: sanitizeFontName(chosen),
    data: standalone,
    unitsPerEm,
    ascender,
    descender,
    bbox,
    glyphFor,
    advance,
    width1000: (gid: number) => Math.round((advance(gid) * 1000) / unitsPerEm),
  };
}

// ---------------------------------------------------------------------------
// 描画ヘルパ
// ---------------------------------------------------------------------------

/** 数値を PDF 用の短い文字列にする。 */
function num(n: number): string {
  const s = n.toFixed(2);
  return s.endsWith('.00') ? s.slice(0, -3) : s.replace(/0$/, '');
}

/** PDF の日付文字列 (D:YYYYMMDDHHmmSS)。 */
function pdfDate(date = new Date()): string {
  const pad = (n: number): string => String(n).padStart(2, '0');
  return (
    `D:${date.getFullYear()}${pad(date.getMonth() + 1)}${pad(date.getDate())}` +
    `${pad(date.getHours())}${pad(date.getMinutes())}${pad(date.getSeconds())}`
  );
}

/**
 * メタデータ用の PDF 文字列。ASCII はリテラル文字列 (…)、
 * それ以外は UTF-16BE (BOM 付き) の hex 文字列 <...> にする。
 */
function pdfTextString(text: string): string {
  let ascii = true;
  for (const ch of text) {
    if ((ch.codePointAt(0) ?? 0) > 126) {
      ascii = false;
      break;
    }
  }
  if (ascii) {
    return `(${text.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)')})`;
  }
  let hex = 'FEFF';
  for (const ch of text) {
    const cp = ch.codePointAt(0) ?? 0;
    if (cp <= 0xffff) {
      hex += cp.toString(16).toUpperCase().padStart(4, '0');
    } else {
      const v = cp - 0x10000;
      hex += (0xd800 + (v >> 10)).toString(16).toUpperCase().padStart(4, '0');
      hex += (0xdc00 + (v & 0x3ff)).toString(16).toUpperCase().padStart(4, '0');
    }
  }
  return `<${hex}>`;
}

/** セルの表示文字列 (数値は書式適用、エラーはコード、真偽値は TRUE/FALSE)。 */
function cellText(sheet: Sheet, ref: string, value: ExcelValue): string {
  if (value === null) return '';
  if (value instanceof XlError) return value.code;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (typeof value === 'number') {
    return formatValue(value, sheet.getFormat(ref) ?? 'General');
  }
  return value;
}

/** 文字列の描画幅 (pt)。 */
function measure(text: string, font: LoadedFont): number {
  let units = 0;
  for (const ch of text) {
    units += font.advance(font.glyphFor(ch.codePointAt(0) ?? 0));
  }
  return (units * FONT_SIZE) / font.unitsPerEm;
}

/**
 * 文字列をグリフ ID の hex 列にする。
 * 使ったグリフは usedGlyphs (gid -> Unicode) に記録して ToUnicode に使う。
 */
function encodeText(text: string, font: LoadedFont, usedGlyphs: Map<number, number>): string {
  let hex = '';
  for (const ch of text) {
    const cp = ch.codePointAt(0) ?? 0;
    let gid = font.glyphFor(cp);
    if (gid === 0 && cp !== 0) {
      // フォントに無い文字は '?' グリフで代用する。
      gid = font.glyphFor(0x3f);
    }
    if (gid !== 0 && !usedGlyphs.has(gid)) usedGlyphs.set(gid, cp);
    hex += gid.toString(16).toUpperCase().padStart(4, '0');
  }
  return hex;
}

/** 列幅に収まるよう文字数を切り詰める。 */
function fitText(text: string, width: number, font: LoadedFont): string {
  const maxWidth = width - CELL_PADDING * 2;
  let out = '';
  let w = 0;
  for (const ch of text) {
    const cw = measure(ch, font);
    if (w + cw > maxWidth) break;
    out += ch;
    w += cw;
  }
  return out;
}

// ---------------------------------------------------------------------------
// セルのスタイル
// ---------------------------------------------------------------------------

type Rgb = [number, number, number];

/** "RRGGBB" (または "#RRGGBB") を 0..1 の RGB に変換する。 */
function parseColor(hex: string | undefined): Rgb | undefined {
  if (hex === undefined) return undefined;
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex.trim());
  if (m === null) return undefined;
  const v = m[1]!;
  return [
    Number.parseInt(v.slice(0, 2), 16) / 255,
    Number.parseInt(v.slice(2, 4), 16) / 255,
    Number.parseInt(v.slice(4, 6), 16) / 255,
  ];
}

/** 色を PDF の色演算子にする (stroke=true なら RG、false なら rg)。 */
function colorOp(rgb: Rgb, stroke: boolean): string {
  return `${num(rgb[0])} ${num(rgb[1])} ${num(rgb[2])} ${stroke ? 'RG' : 'rg'}`;
}

/** 罫線スタイル名 -> 線幅 (pt)。 */
const BORDER_WIDTHS: Record<string, number> = {
  hair: 0.25,
  thin: 0.5,
  medium: 1,
  thick: 1.5,
  double: 1,
};

interface ParsedBorder {
  width: number;
  color?: Rgb;
}

/** "thin:FF0000" 形式の罫線を解析する。 */
function parseBorder(side: string | undefined): ParsedBorder | undefined {
  if (side === undefined || side.length === 0) return undefined;
  const [style, color] = side.split(':');
  return {
    width: BORDER_WIDTHS[style ?? 'thin'] ?? 0.5,
    color: parseColor(color),
  };
}

interface CellStyle {
  /** 日本語版では太字フォントを持たないため未使用 (将来の拡張用)。 */
  bold: boolean;
  align: 'left' | 'center' | 'right';
  fill?: Rgb;
  borderWidth: number;
  borderColor?: Rgb;
  textColor?: Rgb;
}

interface GridCell {
  text: string;
  style: CellStyle;
}

/** セルの書式 (配置・フォント・塗り・罫線) を 1 つのスタイルにまとめる。 */
function cellStyle(sheet: Sheet, ref: string): CellStyle {
  const font = sheet.getFont(ref);
  const fill = sheet.getFill(ref);
  const alignment = sheet.getAlignment(ref);
  const border = sheet.getBorder(ref);
  const sides = [
    parseBorder(border?.top),
    parseBorder(border?.bottom),
    parseBorder(border?.left),
    parseBorder(border?.right),
  ].filter((b): b is ParsedBorder => b !== undefined);

  const borderWidth = sides.length === 0 ? 0.5 : Math.max(...sides.map((b) => b.width));
  const borderColor = sides.find((b) => b.color !== undefined)?.color;

  return {
    bold: font?.bold === true,
    align: alignment?.horizontal ?? 'left',
    fill: parseColor(fill?.color),
    borderWidth,
    borderColor,
    textColor: parseColor(font?.color),
  };
}

// ---------------------------------------------------------------------------
// 印刷範囲
// ---------------------------------------------------------------------------

interface CellRange {
  minCol: number;
  maxCol: number;
  minRow: number;
  maxRow: number;
}

/** Sheet.getPageSetup() が提供されていれば printArea を範囲として返す。 */
function printAreaRange(sheet: Sheet): CellRange | undefined {
  const withSetup = sheet as unknown as {
    getPageSetup?: () => { printArea?: string } | undefined;
  };
  const setup = typeof withSetup.getPageSetup === 'function' ? withSetup.getPageSetup() : undefined;
  const area = setup?.printArea;
  if (area === undefined || area.length === 0) return undefined;
  const m = /(\$?[A-Za-z]+\$?\d+):(\$?[A-Za-z]+\$?\d+)/.exec(area);
  if (m === null) return undefined;
  const a = parseRef(m[1]!);
  const b = parseRef(m[2]!);
  return {
    minCol: Math.min(a.col, b.col),
    maxCol: Math.max(a.col, b.col),
    minRow: Math.min(a.row, b.row),
    maxRow: Math.max(a.row, b.row),
  };
}

function inRange(range: CellRange, col: number, row: number): boolean {
  return col >= range.minCol && col <= range.maxCol && row >= range.minRow && row <= range.maxRow;
}

interface Grid {
  rows: GridCell[][];
  widths: number[];
}

/** シートの使用範囲 (または印刷範囲) を読み、セルと列幅を作る。 */
function buildGrid(sheet: Sheet, usableWidth: number, font: LoadedFont): Grid {
  const entries = sheet.cellEntries();
  const printArea = printAreaRange(sheet);
  if (entries.length === 0 && printArea === undefined) return { rows: [], widths: [] };

  let minCol = Infinity;
  let maxCol = -Infinity;
  let minRow = Infinity;
  let maxRow = -Infinity;
  const byRef = new Map<string, ExcelValue>();
  for (const [ref, value] of entries) {
    const { col, row } = parseRef(ref);
    if (printArea !== undefined && !inRange(printArea, col, row)) continue;
    if (col < minCol) minCol = col;
    if (col > maxCol) maxCol = col;
    if (row < minRow) minRow = row;
    if (row > maxRow) maxRow = row;
    byRef.set(ref, value);
  }
  if (printArea !== undefined) {
    minCol = printArea.minCol;
    maxCol = printArea.maxCol;
    minRow = printArea.minRow;
    maxRow = printArea.maxRow;
  }
  if (minCol === Infinity || maxCol === -Infinity) return { rows: [], widths: [] };

  const rows: GridCell[][] = [];
  const maxWidth: number[] = new Array(maxCol - minCol + 1).fill(0);
  for (let r = minRow; r <= maxRow; r++) {
    const line: GridCell[] = [];
    for (let c = minCol; c <= maxCol; c++) {
      const ref = formatRef(c, r);
      const text = cellText(sheet, ref, byRef.get(ref) ?? null);
      line.push({ text, style: cellStyle(sheet, ref) });
      const idx = c - minCol;
      const w = measure(text, font);
      if (w > (maxWidth[idx] ?? 0)) maxWidth[idx] = w;
    }
    rows.push(line);
  }

  // 内容に応じた列幅。シートに列幅があればそちらを優先する。
  let widths = maxWidth.map((w, idx) => {
    const custom = sheet.getColumnWidth(minCol + idx);
    if (custom !== undefined) return Math.max(MIN_COL_WIDTH, custom * 7 + 5);
    return Math.min(MAX_COL_WIDTH, Math.max(MIN_COL_WIDTH, Math.ceil(w) + CELL_PADDING * 2 + 2));
  });
  const total = widths.reduce((a, b) => a + b, 0);
  if (total > usableWidth && total > 0) {
    const scale = usableWidth / total;
    widths = widths.map((w) => w * scale);
  }
  return { rows, widths };
}

/** テキストの描画幅 (pt)。 */
function textWidth(text: string, font: LoadedFont): number {
  return measure(text, font);
}

/** 1 ページ分の content stream を組み立てる。 */
function pageContent(
  rows: GridCell[][],
  widths: number[],
  pageWidth: number,
  pageHeight: number,
  title: string,
  pageNumber: number,
  font: LoadedFont,
  usedGlyphs: Map<number, number>,
): string {
  const ops: string[] = ['0.5 w'];

  // タイトル (シート名)
  if (title.length > 0) {
    const titleHex = encodeText(title, font, usedGlyphs);
    ops.push(
      `BT /F1 12 Tf ${num(MARGIN)} ${num(pageHeight - MARGIN - 12)} Td <${titleHex}> Tj ET`,
    );
  }

  rows.forEach((line, rowIndex) => {
    const top = pageHeight - MARGIN - TITLE_HEIGHT - rowIndex * ROW_HEIGHT;
    const bottom = top - ROW_HEIGHT;
    let x = MARGIN;
    line.forEach((cell, colIndex) => {
      const w = widths[colIndex] ?? MIN_COL_WIDTH;
      const style = cell.style;

      // 背景色 (塗りつぶし)
      if (style.fill !== undefined) {
        ops.push(`${colorOp(style.fill, false)} ${num(x)} ${num(bottom)} ${num(w)} ${num(ROW_HEIGHT)} re f`);
      }

      // 罫線 (矩形パスを stroke)。色と太さはセルの罫線に合わせる。
      ops.push(`${num(style.borderWidth)} w`);
      if (style.borderColor !== undefined) ops.push(colorOp(style.borderColor, true));
      else ops.push('0 0 0 RG');
      ops.push(`${num(x)} ${num(bottom)} ${num(w)} ${num(ROW_HEIGHT)} re S`);

      const visible = fitText(cell.text, w, font);
      if (visible.length > 0) {
        const tw = textWidth(visible, font);
        let tx = x + CELL_PADDING;
        if (style.align === 'center') tx = x + (w - tw) / 2;
        else if (style.align === 'right') tx = x + w - CELL_PADDING - tw;
        if (tx < x + 1) tx = x + 1;
        const hex = encodeText(visible, font, usedGlyphs);
        if (style.textColor !== undefined) ops.push(colorOp(style.textColor, false));
        else ops.push('0 0 0 rg');
        ops.push(
          `BT /F1 ${FONT_SIZE} Tf ${num(tx)} ${num(bottom + 4)} Td <${hex}> Tj ET`,
        );
      }
      x += w;
    });
  });

  // フッター (ページ番号)
  const label = `Page ${pageNumber}`;
  const footerSize = 8;
  const labelWidth = label.length * footerSize * 0.55;
  const footerHex = encodeText(label, font, usedGlyphs);
  ops.push(
    `BT /F1 ${footerSize} Tf ${num(pageWidth - MARGIN - labelWidth)} ${num(MARGIN - 8)} Td ` +
      `<${footerHex}> Tj ET`,
  );

  return ops.join('\n');
}

/** シートをページごとの content stream に分割する。 */
function renderSheet(
  sheet: Sheet,
  pageWidth: number,
  pageHeight: number,
  font: LoadedFont,
  usedGlyphs: Map<number, number>,
): string[] {
  const usableWidth = pageWidth - MARGIN * 2;
  const contentHeight = pageHeight - MARGIN * 2 - TITLE_HEIGHT - FOOTER_HEIGHT;
  const { rows, widths } = buildGrid(sheet, usableWidth, font);
  const title = sheet.name;
  const rowsPerPage = Math.max(1, Math.floor(contentHeight / ROW_HEIGHT));
  const pageCount = Math.max(1, Math.ceil(rows.length / rowsPerPage));

  const pages: string[] = [];
  for (let pageIndex = 0; pageIndex < pageCount; pageIndex++) {
    const start = pageIndex * rowsPerPage;
    pages.push(
      pageContent(
        rows.slice(start, start + rowsPerPage),
        widths,
        pageWidth,
        pageHeight,
        title,
        pageIndex + 1,
        font,
        usedGlyphs,
      ),
    );
  }
  return pages;
}

// ---------------------------------------------------------------------------
// PDF の組み立て
// ---------------------------------------------------------------------------

function hex4(n: number): string {
  return (n & 0xffff).toString(16).toUpperCase().padStart(4, '0');
}

/** Unicode コードポイントを UTF-16BE の hex にする。 */
function utf16beHex(cp: number): string {
  if (cp <= 0xffff) return hex4(cp);
  const v = cp - 0x10000;
  const hi = 0xd800 + (v >> 10);
  const lo = 0xdc00 + (v & 0x3ff);
  return hex4(hi) + hex4(lo);
}

/** gid -> Unicode の ToUnicode CMap を作る。 */
function buildToUnicode(usedGlyphs: Map<number, number>): string {
  const entries = [...usedGlyphs.entries()].sort((a, b) => a[0] - b[0]);
  const lines: string[] = [
    '/CIDInit /ProcSet findresource begin',
    '12 dict begin',
    'begincmap',
    '/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def',
    '/CMapName /Adobe-Identity-UCS def',
    '/CMapType 2 def',
    '1 begincodespacerange',
    '<0000> <FFFF>',
    'endcodespacerange',
  ];
  for (let i = 0; i < entries.length; i += 100) {
    const chunk = entries.slice(i, i + 100);
    lines.push(`${chunk.length} beginbfchar`);
    for (const [gid, cp] of chunk) {
      lines.push(`<${hex4(gid)}> <${utf16beHex(cp)}>`);
    }
    lines.push('endbfchar');
  }
  lines.push('endcmap', 'CMapName currentdict /CMap defineresource pop', 'end', 'end');
  return lines.join('\n');
}

/** 使用グリフの /W 配列 (連続する gid はまとめる)。 */
function buildWidths(usedGlyphs: Map<number, number>, font: LoadedFont): string {
  const gids = [...usedGlyphs.keys()].sort((a, b) => a - b);
  if (gids.length === 0) return '[]';
  const parts: string[] = [];
  let i = 0;
  while (i < gids.length) {
    const start = gids[i]!;
    const widths: number[] = [font.width1000(start)];
    let j = i + 1;
    while (j < gids.length && gids[j] === gids[j - 1]! + 1) {
      widths.push(font.width1000(gids[j]!));
      j++;
    }
    parts.push(`${start} [${widths.join(' ')}]`);
    i = j;
  }
  return `[${parts.join(' ')}]`;
}

interface PdfObject {
  id: number;
  body: Buffer;
}

function textObject(id: number, text: string): PdfObject {
  return { id, body: Buffer.from(text, 'latin1') };
}

function streamObject(id: number, dict: string, stream: Buffer): PdfObject {
  const head = Buffer.from(`<< ${dict} /Length ${stream.length} >>\nstream\n`, 'latin1');
  const tail = Buffer.from('\nendstream', 'latin1');
  return { id, body: Buffer.concat([head, stream, tail]) };
}

/** PDF 全体を組み立てる。 */
function buildPdf(
  pages: string[],
  pageWidth: number,
  pageHeight: number,
  font: LoadedFont,
  usedGlyphs: Map<number, number>,
  title: string,
): Buffer {
  const objects: PdfObject[] = [];

  const pageIds: number[] = [];
  const contentIds: number[] = [];
  let nextId = 9; // 1..8 はフォント関連と Info の固定オブジェクト
  for (let i = 0; i < pages.length; i++) {
    pageIds.push(nextId++);
    contentIds.push(nextId++);
  }

  objects.push(textObject(1, '<< /Type /Catalog /Pages 2 0 R >>'));
  objects.push(
    textObject(
      2,
      `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pages.length} >>`,
    ),
  );
  objects.push(
    textObject(
      3,
      `<< /Type /Font /Subtype /Type0 /BaseFont /${font.name} /Encoding /Identity-H ` +
        `/DescendantFonts [4 0 R] /ToUnicode 7 0 R >>`,
    ),
  );
  objects.push(
    textObject(
      4,
      `<< /Type /Font /Subtype /CIDFontType2 /BaseFont /${font.name} ` +
        `/CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> ` +
        `/FontDescriptor 5 0 R /DW 1000 /W ${buildWidths(usedGlyphs, font)} /CIDToGIDMap /Identity >>`,
    ),
  );
  const upem = font.unitsPerEm;
  const scale = (v: number): number => Math.round((v * 1000) / upem);
  objects.push(
    textObject(
      5,
      `<< /Type /FontDescriptor /FontName /${font.name} /Flags 4 ` +
        `/FontBBox [${font.bbox.map(scale).join(' ')}] /ItalicAngle 0 ` +
        `/Ascent ${scale(font.ascender)} /Descent ${scale(font.descender)} ` +
        `/CapHeight ${scale(font.ascender)} /StemV 80 /FontFile2 6 0 R >>`,
    ),
  );
  objects.push(
    streamObject(6, `/Length1 ${font.data.length}`, font.data),
  );
  objects.push(
    streamObject(7, '', Buffer.from(buildToUnicode(usedGlyphs), 'latin1')),
  );
  objects.push(
    textObject(
      8,
      `<< /Title ${pdfTextString(title)} /Producer (xlcompat) ` +
        `/CreationDate (${pdfDate()}) >>`,
    ),
  );

  for (let i = 0; i < pages.length; i++) {
    const content = pages[i] ?? '';
    objects.push(
      textObject(
        pageIds[i]!,
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${num(pageWidth)} ${num(pageHeight)}] ` +
          `/Resources << /Font << /F1 3 0 R >> >> /Contents ${contentIds[i]} 0 R >>`,
      ),
    );
    objects.push(streamObject(contentIds[i]!, '', Buffer.from(content, 'latin1')));
  }

  objects.sort((a, b) => a.id - b.id);

  const parts: Buffer[] = [Buffer.from('%PDF-1.4\n', 'latin1')];
  const offsets: number[] = [];
  let position = parts[0]!.length;
  for (const obj of objects) {
    offsets[obj.id - 1] = position;
    const head = Buffer.from(`${obj.id} 0 obj\n`, 'latin1');
    const tail = Buffer.from('\nendobj\n', 'latin1');
    parts.push(head, obj.body, tail);
    position += head.length + obj.body.length + tail.length;
  }
  const xrefOffset = position;

  let xref = `xref\n0 ${objects.length + 1}\n`;
  xref += '0000000000 65535 f \n';
  for (let i = 0; i < objects.length; i++) {
    xref += `${String(offsets[i] ?? 0).padStart(10, '0')} 00000 n \n`;
  }
  xref += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R /Info 8 0 R >>\n`;
  xref += `startxref\n${xrefOffset}\n%%EOF\n`;
  parts.push(Buffer.from(xref, 'latin1'));

  return Buffer.concat(parts);
}

// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------

/**
 * シートを日本語対応の A4 PDF にして返す。
 *
 * @param workbook 対象のワークブック
 * @param options.sheet 出力するシート名 (省略時は先頭シート)
 * @param options.fontPath 埋め込む TrueType フォント (TTF / TTC)。省略時は自動探索
 * @param options.landscape 横向きにする場合 true
 * @throws 指定したシートが存在しない場合、明示した fontPath が読めない場合
 */
export function sheetToPdfJa(
  workbook: Workbook,
  options: { sheet?: string; fontPath?: string; landscape?: boolean } = {},
): Buffer {
  let sheet: Sheet | undefined;
  if (options.sheet !== undefined) {
    sheet = workbook.getSheet(options.sheet);
    if (sheet === undefined) throw new Error(`Sheet not found: ${options.sheet}`);
  } else {
    const firstName = workbook.sheetNames()[0];
    sheet = firstName === undefined ? undefined : workbook.getSheet(firstName);
  }

  const font = loadFont(options.fontPath);
  if (font === null) {
    // フォントが無い環境では ASCII 版で出力する (例外にはしない)。
    return sheetToPdf(workbook, { sheet: options.sheet, landscape: options.landscape });
  }

  const pageWidth = options.landscape ? A4_LONG : A4_SHORT;
  const pageHeight = options.landscape ? A4_SHORT : A4_LONG;
  // gid -> Unicode。ページを描きながら埋めていく。
  const usedGlyphs = new Map<number, number>();
  const pages = sheet === undefined ? [''] : renderSheet(sheet, pageWidth, pageHeight, font, usedGlyphs);
  return buildPdf(pages, pageWidth, pageHeight, font, usedGlyphs, sheet?.name ?? '');
}
