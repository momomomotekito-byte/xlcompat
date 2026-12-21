/**
 * シートを PDF (A4) に出力する。
 *
 * 生成する PDF の構造:
 *   - ヘッダ  %PDF-1.4
 *   - オブジェクト: Catalog, Pages, Page (複数), Content stream, Font (標準/太字), Info
 *   - xref テーブル + trailer + %%EOF
 * Content stream は flate 圧縮せず生テキストで書く。
 *
 * 制限 (重要):
 *   PDF の標準フォント Helvetica (Type1, /F1) と Helvetica-Bold (/F2) のみを使う。
 *   Helvetica は ASCII (と WinAnsi の一部) しか描けないため、
 *   日本語などの非 ASCII 文字は描画できない。
 *   本実装ではセル文字列中の非 ASCII 文字を '?' に置換して出力する
 *   (クラッシュはしない)。数式・書式は適用済みの表示文字列に対して行う。
 *
 * 対応範囲:
 *   - A4 縦 (既定) / 横 (options.landscape)
 *   - 罫線付きの表 (PDF の path 演算子 `re S` で描画)
 *   - セルの配置 (左/中央/右)、太字、塗りつぶし、罫線の色と太さ
 *   - 数値は formatValue でセルの書式を適用してから描画
 *   - 列幅は Sheet.getColumnWidth があればそれを、なければ内容から算出
 *   - 行数が 1 ページに収まらない場合は改ページ
 *   - 各ページにシート名 (タイトル) と "Page N" (フッター) を描画
 *   - Sheet.getPageSetup() に printArea があればその範囲だけを描画
 *   - /Info 辞書に Title / Producer / CreationDate を出力
 *   - 水平方向の改ページは行わない (列はページ幅に縮小される)
 */

import type { Workbook } from './workbook.ts';
import type { Sheet } from './sheet.ts';
import { formatRef, parseRef } from './sheet.ts';
import type { ExcelValue } from './value.ts';
import { XlError } from './value.ts';
import { formatValue } from './format.ts';

/** A4 の短辺/長辺 (pt)。 */
const A4_SHORT = 595.28;
const A4_LONG = 841.89;
const MARGIN = 36;
const ROW_HEIGHT = 16;
const FONT_SIZE = 9;
/** Helvetica の平均文字幅の近似 (fontSize に対する比率)。 */
const CHAR_WIDTH_RATIO = 0.55;
const MIN_COL_WIDTH = 40;
const MAX_COL_WIDTH = 180;
/** セル内の左右パディング。 */
const CELL_PADDING = 2;
/** 各ページ上部のタイトル領域の高さ。 */
const TITLE_HEIGHT = 22;
/** 各ページ下部のフッター (ページ番号) 領域の高さ。 */
const FOOTER_HEIGHT = 16;

/** 数値を PDF 用の短い文字列にする (小数 2 桁まで、末尾 0 は削る)。 */
function num(n: number): string {
  const s = n.toFixed(2);
  return s.endsWith('.00') ? s.slice(0, -3) : s.replace(/0$/, '');
}

/**
 * 表示文字列を PDF に描ける文字だけに変換する。
 * Helvetica では非 ASCII を描けないので '?' に置換する (タブは空白)。
 */
function toAsciiText(text: string): string {
  let out = '';
  for (const ch of text) {
    const code = ch.codePointAt(0) ?? 0;
    if (code === 9) out += ' ';
    else if (code >= 32 && code <= 126) out += ch;
    else out += '?';
  }
  return out;
}

/** PDF のリテラル文字列 (…) 用に \ ( ) をエスケープする。 */
function escapePdfString(text: string): string {
  return text.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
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

/** 列幅に収まるよう文字数を切り詰める。 */
function fitText(text: string, width: number): string {
  const maxChars = Math.max(1, Math.floor((width - CELL_PADDING * 2) / (FONT_SIZE * CHAR_WIDTH_RATIO)));
  return text.length > maxChars ? text.slice(0, maxChars) : text;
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
  // "A1:C10" / "$A$1:$C$10" / "Sheet1!A1:C10" の最後の範囲を拾う。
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

// ---------------------------------------------------------------------------
// 格子の構築
// ---------------------------------------------------------------------------

interface Grid {
  /** 表示用の 2 次元配列 (行優先、空セルは空文字)。 */
  rows: GridCell[][];
  /** 列ごとの幅 (pt)。 */
  widths: number[];
}

/** シートの使用範囲 (または印刷範囲) を読み、セルと列幅を作る。 */
function buildGrid(sheet: Sheet, usableWidth: number): Grid {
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
  const maxLen: number[] = new Array(maxCol - minCol + 1).fill(0);
  for (let r = minRow; r <= maxRow; r++) {
    const line: GridCell[] = [];
    for (let c = minCol; c <= maxCol; c++) {
      const ref = formatRef(c, r);
      const text = toAsciiText(cellText(sheet, ref, byRef.get(ref) ?? null));
      line.push({ text, style: cellStyle(sheet, ref) });
      const idx = c - minCol;
      if (text.length > (maxLen[idx] ?? 0)) maxLen[idx] = text.length;
    }
    rows.push(line);
  }

  // 内容に応じた列幅 (下限・上限あり)。シートに列幅があればそちらを優先する。
  let widths = maxLen.map((len, idx) => {
    const custom = sheet.getColumnWidth(minCol + idx);
    if (custom !== undefined) {
      // Excel の列幅 (文字数) を pt に概算する。
      return Math.max(MIN_COL_WIDTH, custom * 7 + 5);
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
// ページ描画
// ---------------------------------------------------------------------------

/** テキストの描画幅 (pt) の近似。 */
function textWidth(text: string): number {
  return text.length * FONT_SIZE * CHAR_WIDTH_RATIO;
}

/** 1 ページ分の content stream を組み立てる。 */
function pageContent(
  rows: GridCell[][],
  widths: number[],
  pageWidth: number,
  pageHeight: number,
  title: string,
  pageNumber: number,
): string {
  const ops: string[] = ['0.5 w'];

  // タイトル (シート名)
  ops.push(
    `BT /F2 12 Tf ${num(MARGIN)} ${num(pageHeight - MARGIN - 12)} Td ` +
      `(${escapePdfString(title)}) Tj ET`,
  );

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

      const visible = fitText(cell.text, w);
      if (visible.length > 0) {
        const tw = textWidth(visible);
        let tx = x + CELL_PADDING;
        if (style.align === 'center') tx = x + (w - tw) / 2;
        else if (style.align === 'right') tx = x + w - CELL_PADDING - tw;
        if (tx < x + 1) tx = x + 1;
        const font = style.bold ? '/F2' : '/F1';
        if (style.textColor !== undefined) ops.push(colorOp(style.textColor, false));
        else ops.push('0 0 0 rg');
        ops.push(
          `BT ${font} ${FONT_SIZE} Tf ${num(tx)} ${num(bottom + 4)} Td (${escapePdfString(visible)}) Tj ET`,
        );
      }
      x += w;
    });
  });

  // フッター (ページ番号)
  const label = `Page ${pageNumber}`;
  const footerSize = 8;
  const labelWidth = label.length * footerSize * CHAR_WIDTH_RATIO;
  ops.push(
    `BT /F1 ${footerSize} Tf ${num(pageWidth - MARGIN - labelWidth)} ${num(MARGIN - 8)} Td ` +
      `(${escapePdfString(label)}) Tj ET`,
  );

  return ops.join('\n');
}

/** シートをページごとの content stream に分割する。 */
function renderSheet(sheet: Sheet, pageWidth: number, pageHeight: number): string[] {
  const usableWidth = pageWidth - MARGIN * 2;
  const contentHeight = pageHeight - MARGIN * 2 - TITLE_HEIGHT - FOOTER_HEIGHT;
  const { rows, widths } = buildGrid(sheet, usableWidth);
  const title = toAsciiText(sheet.name);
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
      ),
    );
  }
  return pages;
}

// ---------------------------------------------------------------------------
// PDF の組み立て
// ---------------------------------------------------------------------------

/** PDF の日付文字列 (D:YYYYMMDDHHmmSS)。 */
function pdfDate(date = new Date()): string {
  const pad = (n: number): string => String(n).padStart(2, '0');
  return (
    `D:${date.getFullYear()}${pad(date.getMonth() + 1)}${pad(date.getDate())}` +
    `${pad(date.getHours())}${pad(date.getMinutes())}${pad(date.getSeconds())}`
  );
}

/**
 * PDF 全体を組み立てる。
 * オブジェクト番号: 1 = Catalog, 2 = Pages, 3 = Helvetica,
 * 4 = Helvetica-Bold, 5 = Info, 以降はページごとに Page, Content の順で 2 つずつ。
 */
function buildPdf(pages: string[], pageWidth: number, pageHeight: number, title: string): Buffer {
  const objects: string[] = [];
  const pageIds: number[] = [];
  const contentIds: number[] = [];
  let nextId = 6;
  for (let i = 0; i < pages.length; i++) {
    pageIds.push(nextId++);
    contentIds.push(nextId++);
  }

  objects[0] = '<< /Type /Catalog /Pages 2 0 R >>';
  objects[1] =
    `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pages.length} >>`;
  // 標準フォント Helvetica (Type1)。非 ASCII は描けない (上部のコメント参照)。
  objects[2] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>';
  objects[3] = '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>';
  objects[4] =
    `<< /Title (${escapePdfString(title)}) /Producer (xlcompat) /CreationDate (${pdfDate()}) >>`;

  for (let i = 0; i < pages.length; i++) {
    const content = pages[i] ?? '';
    const pageId = pageIds[i]!;
    const contentId = contentIds[i]!;
    objects[pageId - 1] =
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${num(pageWidth)} ${num(pageHeight)}] ` +
      `/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentId} 0 R >>`;
    objects[contentId - 1] =
      `<< /Length ${Buffer.byteLength(content, 'latin1')} >>\nstream\n${content}\nendstream`;
  }

  // オブジェクトを直列化し、バイトオフセットを記録する。
  let out = '%PDF-1.4\n';
  const offsets: number[] = [];
  for (let i = 0; i < objects.length; i++) {
    offsets.push(Buffer.byteLength(out, 'latin1'));
    out += `${i + 1} 0 obj\n${objects[i] ?? ''}\nendobj\n`;
  }
  const xrefOffset = Buffer.byteLength(out, 'latin1');

  // xref テーブル: 各エントリはちょうど 20 バイト。
  out += `xref\n0 ${objects.length + 1}\n`;
  out += '0000000000 65535 f \n';
  for (const offset of offsets) {
    out += `${String(offset).padStart(10, '0')} 00000 n \n`;
  }
  out += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R /Info 5 0 R >>\n`;
  out += `startxref\n${xrefOffset}\n%%EOF\n`;

  // 内容は ASCII のみなので latin1 で 1 文字 = 1 バイト。
  return Buffer.from(out, 'latin1');
}

/**
 * シートを A4 の PDF にして返す。
 *
 * @param workbook 対象のワークブック
 * @param options.sheet 出力するシート名 (省略時は先頭シート)
 * @param options.landscape 横向きにする場合 true
 * @throws 指定したシートが存在しない場合
 */
export function sheetToPdf(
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
  const pages = sheet === undefined ? [''] : renderSheet(sheet, pageWidth, pageHeight);
  return buildPdf(pages, pageWidth, pageHeight, toAsciiText(sheet?.name ?? ''));
}
