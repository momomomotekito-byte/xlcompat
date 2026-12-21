/**
 * シートを XPS (XML Paper Specification / OpenXPS) に出力する。
 *
 * XPS は OPC (Open Packaging Conventions) コンテナ、つまり ZIP に
 * XML パーツを詰めた形式:
 *
 *   [Content_Types].xml
 *   _rels/.rels
 *   FixedDocumentSequence.fdseq
 *   Documents/1/FixedDocument.fdoc
 *   Documents/1/Pages/1.fpage      (1 ページ目)
 *   Documents/1/Pages/2.fpage      (2 ページ目以降)
 *   Documents/1/_rels/FixedDocument.fdoc.rels
 *
 * 各ページは FixedPage で、Canvas の上にセルごとの Glyphs (文字) と
 * Path (背景・罫線) を並べる。座標系は左上原点・Y 軸下向き (単位は 1/96 インチ)。
 *
 * 対応範囲:
 *   - A4 縦 (既定) / 横 (options.landscape)
 *   - セルの書式: 太字フォント・水平揃え・塗りつぶし色・罫線色
 *   - 列幅 (Sheet.getColumnWidth) の反映
 *   - 印刷範囲 (Sheet.getPageSetup().printArea) があればその範囲だけ
 *   - 各ページ上部にシート名、下部にページ番号 ("2 / 5" 形式) を描画
 *   - 数値は formatValue でセルの書式を適用してから描画
 *   - 行数が 1 ページに収まらない場合は改ページ (水平方向の改ページはしない)
 *   - フォントは埋め込まない: FontUri は参照名だけを書く
 *     (フォント実体のパーツは同梱しない。XPS の構造としては妥当)
 *   - XML の特殊文字はエスケープする
 */

import { deflateRawSync } from 'node:zlib';
import type { Workbook } from './workbook.ts';
import type { Sheet, CellBorder } from './sheet.ts';
import { formatRef, parseRef } from './sheet.ts';
import type { ExcelValue } from './value.ts';
import { XlError } from './value.ts';
import { formatValue } from './format.ts';

// ---------------------------------------------------------------------------
// 定数
// ---------------------------------------------------------------------------

/** A4 の短辺/長辺 (pt)。XPS の単位は 1/96 インチだが、A4 の pt 値をそのまま使う。 */
const A4_SHORT = 595.28;
const A4_LONG = 841.89;
const MARGIN = 36;
const ROW_HEIGHT = 16;
const FONT_SIZE = 9;
/** ヘッダ・フッタの文字サイズ。 */
const CHROME_FONT_SIZE = 8;
/** フォントの平均文字幅の近似 (FONT_SIZE に対する比率)。 */
const CHAR_WIDTH_RATIO = 0.55;
const MIN_COL_WIDTH = 40;
const MAX_COL_WIDTH = 180;
/** セル内の左右パディング。 */
const CELL_PADDING = 2;
/** 罫線の太さ。 */
const BORDER_WIDTH = 0.5;
/** 埋め込まないフォントの参照名。 */
const FONT_URI = '/Resources/Fonts/SegoeUI.ttf';
/** 太字用フォントの参照名。 */
const FONT_BOLD_URI = '/Resources/Fonts/SegoeUI-Bold.ttf';

// ---------------------------------------------------------------------------
// CRC32 / ZIP (xlsx-writer.ts と同じく自前で組む)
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

interface ZipFile {
  name: string;
  data: Buffer;
}

const DOS_TIME = 0;
const DOS_DATE = 0x21; // 1980-01-01

function buildZip(files: ZipFile[]): Buffer {
  const localChunks: Buffer[] = [];
  const centralChunks: Buffer[] = [];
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
// XML ユーティリティ
// ---------------------------------------------------------------------------

/** XML のテキスト/属性用に & < > " ' をエスケープする。 */
function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/** 数値を XPS 用の短い文字列にする (小数 2 桁まで、末尾 0 は削る)。 */
function num(n: number): string {
  const s = n.toFixed(2);
  return s.endsWith('.00') ? s.slice(0, -3) : s.replace(/0$/, '');
}

/** "RRGGBB" / "#RRGGBB" / "AARRGGBB" を "#RRGGBB" に正規化する (不正なら undefined)。 */
function colorHex(raw: string | undefined): string | undefined {
  if (raw === undefined || raw === '') return undefined;
  let s = raw.trim().replace(/^#/, '');
  if (/^[0-9a-fA-F]{8}$/.test(s)) s = s.slice(2);
  return /^[0-9a-fA-F]{6}$/.test(s) ? `#${s.toUpperCase()}` : undefined;
}

// ---------------------------------------------------------------------------
// シートの内容を格子にする
// ---------------------------------------------------------------------------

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

/** 列幅に収まるよう文字数を切り詰める。 */
function fitText(text: string, width: number): string {
  const maxChars = Math.max(1, Math.floor((width - CELL_PADDING * 2) / (FONT_SIZE * CHAR_WIDTH_RATIO)));
  return text.length > maxChars ? text.slice(0, maxChars) : text;
}

/** 格子の 1 マス (絶対参照つき)。 */
interface GridCell {
  ref: string;
  text: string;
}

interface Grid {
  /** 表示用の 2 次元配列 (行優先、空セルは空文字列)。 */
  rows: GridCell[][];
  /** 列ごとの幅 (pt)。 */
  widths: number[];
}

/** 印刷範囲 (0 始まりの行列)。 */
interface CellRange {
  minCol: number;
  maxCol: number;
  minRow: number;
  maxRow: number;
}

/** getPageSetup() の戻り値のうち、ここで使う部分。 */
interface PageSetupLike {
  printArea?: string;
}

/**
 * シートのページ設定を読む。
 *
 * 現行の Sheet は getPageSetup() を公開していないため、
 * 実行時に存在する場合だけ呼ぶ (duck typing)。無ければ undefined。
 */
function pageSetupOf(sheet: Sheet): PageSetupLike | undefined {
  const candidate = sheet as unknown as { getPageSetup?: () => PageSetupLike | undefined };
  if (typeof candidate.getPageSetup !== 'function') return undefined;
  try {
    return candidate.getPageSetup();
  } catch {
    return undefined;
  }
}

/** "A1:B10" / "$A$1:$B$10" / "Sheet1!$A$1:$B$10" を範囲に変換する。 */
function parsePrintArea(area: string): CellRange | undefined {
  const withoutSheet = area.includes('!') ? area.slice(area.lastIndexOf('!') + 1) : area;
  const [fromRaw, toRaw] = withoutSheet.split(':');
  if (fromRaw === undefined || fromRaw === '') return undefined;
  try {
    const a = parseRef(fromRaw);
    const b = parseRef(toRaw ?? fromRaw);
    return {
      minCol: Math.min(a.col, b.col),
      maxCol: Math.max(a.col, b.col),
      minRow: Math.min(a.row, b.row),
      maxRow: Math.max(a.row, b.row),
    };
  } catch {
    return undefined;
  }
}

/** シートの使用範囲を読み、表示文字列の格子と列幅を作る。 */
function buildGrid(sheet: Sheet, usableWidth: number): Grid {
  const entries = sheet.cellEntries();
  const byRef = new Map<string, ExcelValue>();
  let minCol = Infinity;
  let maxCol = -Infinity;
  let minRow = Infinity;
  let maxRow = -Infinity;
  for (const [ref, value] of entries) {
    const { col, row } = parseRef(ref);
    byRef.set(formatRef(col, row), value);
    if (col < minCol) minCol = col;
    if (col > maxCol) maxCol = col;
    if (row < minRow) minRow = row;
    if (row > maxRow) maxRow = row;
  }

  // 印刷範囲があれば、その範囲だけを描画対象にする。
  const setup = pageSetupOf(sheet);
  const range = setup?.printArea === undefined ? undefined : parsePrintArea(setup.printArea);
  if (range !== undefined) {
    minCol = range.minCol;
    maxCol = range.maxCol;
    minRow = range.minRow;
    maxRow = range.maxRow;
  }

  if (minCol === Infinity) return { rows: [], widths: [] };

  const rows: GridCell[][] = [];
  const maxLen: number[] = new Array(maxCol - minCol + 1).fill(0);
  for (let r = minRow; r <= maxRow; r++) {
    const line: GridCell[] = [];
    for (let c = minCol; c <= maxCol; c++) {
      const ref = formatRef(c, r);
      const text = cellText(sheet, ref, byRef.get(ref) ?? null);
      line.push({ ref, text });
      const idx = c - minCol;
      if (text.length > (maxLen[idx] ?? 0)) maxLen[idx] = text.length;
    }
    rows.push(line);
  }

  // 列幅: 明示指定 (Sheet.getColumnWidth) を優先し、無ければ内容に応じた幅。
  let widths = maxLen.map((len, idx) => {
    const explicit = sheet.getColumnWidth(minCol + idx);
    if (explicit !== undefined && explicit > 0) {
      const pt = explicit * FONT_SIZE * CHAR_WIDTH_RATIO + CELL_PADDING * 2;
      return Math.max(MIN_COL_WIDTH, Math.min(usableWidth, pt));
    }
    return Math.min(
      MAX_COL_WIDTH,
      Math.max(MIN_COL_WIDTH, Math.ceil(len * FONT_SIZE * CHAR_WIDTH_RATIO) + CELL_PADDING * 2 + 2),
    );
  });
  const total = widths.reduce((a, b) => a + b, 0);
  // ページ幅を超えるなら比例縮小する。
  if (total > usableWidth && total > 0) {
    const scale = usableWidth / total;
    widths = widths.map((w) => w * scale);
  }
  return { rows, widths };
}

// ---------------------------------------------------------------------------
// FixedPage
// ---------------------------------------------------------------------------

/** Glyphs 要素 1 つ。 */
function glyphs(fontUri: string, size: number, x: number, y: number, text: string): string {
  return (
    `<Glyphs FontUri="${fontUri}" FontRenderingEmSize="${num(size)}" ` +
    `OriginX="${num(x)}" OriginY="${num(y)}" UnicodeString="${escapeXml(text)}"/>`
  );
}

/** 矩形 1 つを単色で塗る Path。 */
function rectPath(x: number, y: number, w: number, h: number, color: string): string {
  const data =
    `M ${num(x)} ${num(y)} L ${num(x + w)} ${num(y)} L ${num(x + w)} ${num(y + h)} ` +
    `L ${num(x)} ${num(y + h)} Z`;
  return (
    `<Path Data="${data}">` +
    `<Path.Fill><SolidColorBrush Color="${color}"/></Path.Fill></Path>`
  );
}

/** セルの外周リング (EvenOdd で外枠と内枠の間を塗る)。 */
function borderRing(x: number, y: number, w: number, h: number, color: string): string {
  const t = BORDER_WIDTH;
  const innerW = Math.max(0, w - t * 2);
  const innerH = Math.max(0, h - t * 2);
  const outer =
    `M ${num(x)} ${num(y)} L ${num(x + w)} ${num(y)} L ${num(x + w)} ${num(y + h)} ` +
    `L ${num(x)} ${num(y + h)} Z`;
  const inner =
    `M ${num(x + t)} ${num(y + t)} L ${num(x + t + innerW)} ${num(y + t)} ` +
    `L ${num(x + t + innerW)} ${num(y + t + innerH)} L ${num(x + t)} ${num(y + t + innerH)} Z`;
  return (
    `<Path Data="${outer} ${inner}" FillRule="EvenOdd" StrokeThickness="0">` +
    `<Path.Fill><SolidColorBrush Color="${color}"/></Path.Fill></Path>`
  );
}

type BorderSide = 'top' | 'bottom' | 'left' | 'right';

interface BorderSpec {
  width: number;
  color: string;
}

/** "thin:FF0000" / "medium" を太さと色に変換する。 */
function parseBorderSide(raw: string | undefined): BorderSpec | undefined {
  if (raw === undefined || raw === '') return undefined;
  const [styleRaw = '', colorRaw] = raw.split(':');
  const style = styleRaw.toLowerCase();
  const width = style.includes('thick')
    ? 1.5
    : style.includes('medium') || style.includes('double')
      ? 1
      : BORDER_WIDTH;
  return { width, color: colorHex(colorRaw) ?? '#000000' };
}

/** 1 辺を線 (細い矩形) として描く。 */
function edgePath(
  x: number,
  y: number,
  w: number,
  h: number,
  side: BorderSide,
  spec: BorderSpec,
): string {
  const t = spec.width;
  let rx = x;
  let ry = y;
  let rw = w;
  let rh = h;
  if (side === 'top') rh = t;
  else if (side === 'bottom') {
    ry = y + h - t;
    rh = t;
  } else if (side === 'left') rw = t;
  else {
    rx = x + w - t;
    rw = t;
  }
  return rectPath(rx, ry, rw, rh, spec.color);
}

/** セルの罫線群。指定が無ければ従来どおり黒の外周リングを描く。 */
function borderParts(x: number, y: number, w: number, h: number, border: CellBorder | undefined): string {
  if (border === undefined) return borderRing(x, y, w, h, '#000000');
  const sides: [BorderSide, string | undefined][] = [
    ['top', border.top],
    ['bottom', border.bottom],
    ['left', border.left],
    ['right', border.right],
  ];
  const parts: string[] = [];
  for (const [side, raw] of sides) {
    const spec = parseBorderSide(raw);
    if (spec !== undefined) parts.push(edgePath(x, y, w, h, side, spec));
  }
  return parts.length === 0 ? borderRing(x, y, w, h, '#000000') : parts.join('\n');
}

/** 1 ページ分の表 (Canvas 内容) を組み立てる。 */
function pageCanvas(sheet: Sheet, rows: GridCell[][], widths: number[]): string {
  const parts: string[] = [];
  rows.forEach((line, rowIndex) => {
    const y = MARGIN + rowIndex * ROW_HEIGHT;
    let x = MARGIN;
    line.forEach((cell, colIndex) => {
      const w = widths[colIndex] ?? MIN_COL_WIDTH;

      // 背景 (塗りつぶし)
      const fill = sheet.getFill(cell.ref);
      const fillColor = fill === undefined ? undefined : colorHex(fill.color);
      if (fillColor !== undefined) parts.push(rectPath(x, y, w, ROW_HEIGHT, fillColor));

      // 罫線
      parts.push(borderParts(x, y, w, ROW_HEIGHT, sheet.getBorder(cell.ref)));

      // 文字 (ベースラインはセル上端 + フォントサイズ)
      const visible = fitText(cell.text, w);
      if (visible.length > 0) {
        const font = sheet.getFont(cell.ref);
        const fontUri = font?.bold === true ? FONT_BOLD_URI : FONT_URI;
        const textWidth = visible.length * FONT_SIZE * CHAR_WIDTH_RATIO;
        const horizontal = sheet.getAlignment(cell.ref)?.horizontal ?? 'left';
        let originX = x + CELL_PADDING;
        if (horizontal === 'right') originX = x + w - CELL_PADDING - textWidth;
        else if (horizontal === 'center') originX = x + (w - textWidth) / 2;
        // セル幅に収まらない場合は左詰めにフォールバックする。
        originX = Math.max(x + CELL_PADDING, originX);
        parts.push(glyphs(fontUri, FONT_SIZE, originX, y + FONT_SIZE, visible));
      }
      x += w;
    });
  });
  return parts.join('\n');
}

/** 各ページ共通のヘッダ (シート名) とフッタ (ページ番号)。 */
function pageChrome(
  sheetName: string,
  pageNumber: number,
  pageCount: number,
  pageWidth: number,
  pageHeight: number,
): string {
  const header = glyphs(FONT_URI, CHROME_FONT_SIZE, MARGIN, MARGIN - 10, sheetName);
  const label = `${pageNumber} / ${pageCount}`;
  const labelWidth = label.length * CHROME_FONT_SIZE * CHAR_WIDTH_RATIO;
  const footer = glyphs(
    FONT_URI,
    CHROME_FONT_SIZE,
    (pageWidth - labelWidth) / 2,
    pageHeight - 18,
    label,
  );
  return `${header}\n${footer}`;
}

/** FixedPage 1 枚分の XML。 */
function fixedPage(canvas: string, width: number, height: number): string {
  return (
    '<?xml version="1.0" encoding="utf-8"?>\n' +
    `<FixedPage xmlns="http://schemas.microsoft.com/xps/2005/06" ` +
    `xmlns:x="http://schemas.microsoft.com/xps/2005/06/resourcedictionary-key" ` +
    `Width="${num(width)}" Height="${num(height)}" xml:lang="ja-JP">\n` +
    `<Canvas>\n${canvas}\n</Canvas>\n` +
    '</FixedPage>\n'
  );
}

/** シートをページごとの Canvas 内容に分割する。 */
function renderPages(sheet: Sheet, pageWidth: number, pageHeight: number): string[] {
  const usableWidth = pageWidth - MARGIN * 2;
  const usableHeight = pageHeight - MARGIN * 2;
  const { rows, widths } = buildGrid(sheet, usableWidth);

  const rowsPerPage = Math.max(1, Math.floor(usableHeight / ROW_HEIGHT));
  const slices: GridCell[][][] = [];
  if (rows.length === 0) {
    slices.push([]);
  } else {
    for (let start = 0; start < rows.length; start += rowsPerPage) {
      slices.push(rows.slice(start, start + rowsPerPage));
    }
  }

  const pageCount = slices.length;
  return slices.map((slice, index) => {
    const chrome = pageChrome(sheet.name, index + 1, pageCount, pageWidth, pageHeight);
    if (slice.length === 0) return chrome;
    return `${chrome}\n${pageCanvas(sheet, slice, widths)}`;
  });
}

// ---------------------------------------------------------------------------
// パッケージ全体
// ---------------------------------------------------------------------------

const CONTENT_TYPES_XML =
  '<?xml version="1.0" encoding="utf-8"?>\n' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n' +
  '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\n' +
  '  <Default Extension="fdseq" ContentType="application/vnd.ms-package.xps-fixeddocumentsequence+xml"/>\n' +
  '  <Default Extension="fdoc" ContentType="application/vnd.ms-package.xps-fixeddocument+xml"/>\n' +
  '  <Default Extension="fpage" ContentType="application/vnd.ms-package.xps-fixedpage+xml"/>\n' +
  '</Types>\n';

const ROOT_RELS_XML =
  '<?xml version="1.0" encoding="utf-8"?>\n' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n' +
  '  <Relationship Id="R0" Type="http://schemas.microsoft.com/xps/2005/06/fixedrepresentation" ' +
  'Target="/FixedDocumentSequence.fdseq"/>\n' +
  '</Relationships>\n';

const FDSEQ_XML =
  '<?xml version="1.0" encoding="utf-8"?>\n' +
  '<FixedDocumentSequence xmlns="http://schemas.microsoft.com/xps/2005/06">\n' +
  '  <DocumentReference Source="/Documents/1/FixedDocument.fdoc"/>\n' +
  '</FixedDocumentSequence>\n';

function fixedDocumentXml(pageCount: number): string {
  const pages: string[] = [];
  for (let i = 1; i <= pageCount; i++) {
    pages.push(`  <PageContent Source="/Documents/1/Pages/${i}.fpage"/>`);
  }
  return (
    '<?xml version="1.0" encoding="utf-8"?>\n' +
    '<FixedDocument xmlns="http://schemas.microsoft.com/xps/2005/06">\n' +
    pages.join('\n') +
    '\n</FixedDocument>\n'
  );
}

function fixedDocumentRelsXml(pageCount: number): string {
  const rels: string[] = [];
  for (let i = 1; i <= pageCount; i++) {
    rels.push(
      `  <Relationship Id="R${i}" Type="http://schemas.microsoft.com/xps/2005/06/fixedpage" ` +
        `Target="/Documents/1/Pages/${i}.fpage"/>`,
    );
  }
  return (
    '<?xml version="1.0" encoding="utf-8"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n' +
    rels.join('\n') +
    '\n</Relationships>\n'
  );
}

/**
 * シートを XPS にして返す。
 *
 * @param workbook 対象のワークブック
 * @param options.sheet 出力するシート名 (省略時は先頭シート)
 * @param options.landscape 横向きにする場合 true
 * @throws 指定したシートが存在しない場合
 */
export function sheetToXps(
  workbook: Workbook,
  options: { sheet?: string; landscape?: boolean } = {},
): Buffer {
  let sheet: Sheet | undefined;
  if (options.sheet !== undefined) {
    sheet = workbook.getSheet(options.sheet);
    if (sheet === undefined) throw new Error(`Sheet not found: ${options.sheet}`);
  } else {
    const firstName = workbook.sheetNames()[0];
    sheet = firstName === undefined ? undefined : workbook.getSheet(firstName);
  }

  const pageWidth = options.landscape ? A4_LONG : A4_SHORT;
  const pageHeight = options.landscape ? A4_SHORT : A4_LONG;
  const pages = sheet === undefined ? [''] : renderPages(sheet, pageWidth, pageHeight);

  const files: ZipFile[] = [
    { name: '[Content_Types].xml', data: Buffer.from(CONTENT_TYPES_XML, 'utf8') },
    { name: '_rels/.rels', data: Buffer.from(ROOT_RELS_XML, 'utf8') },
    { name: 'FixedDocumentSequence.fdseq', data: Buffer.from(FDSEQ_XML, 'utf8') },
    { name: 'Documents/1/FixedDocument.fdoc', data: Buffer.from(fixedDocumentXml(pages.length), 'utf8') },
    {
      name: 'Documents/1/_rels/FixedDocument.fdoc.rels',
      data: Buffer.from(fixedDocumentRelsXml(pages.length), 'utf8'),
    },
  ];

  pages.forEach((canvas, index) => {
    files.push({
      name: `Documents/1/Pages/${index + 1}.fpage`,
      data: Buffer.from(fixedPage(canvas, pageWidth, pageHeight), 'utf8'),
    });
  });

  return buildZip(files);
}
