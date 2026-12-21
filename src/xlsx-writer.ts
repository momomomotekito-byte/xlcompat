/**
 * 最小限の .xlsx (OOXML) ライター。
 *
 * - ZIP は Node の zlib (deflateRaw) だけで組む (ローカルヘッダ/セントラル
 *   ディレクトリ/EOCD を自前で書き、CRC32 も自前計算)
 * - XML は文字列連結で生成し、特殊文字をエスケープする
 * - 数値・文字列・真偽値・エラー・数式 (キャッシュ値付き) を書き出す
 * - 名前付き範囲と date1904 も workbook.xml に反映する
 *
 * 外部依存なし。
 */

import { deflateRawSync } from 'node:zlib';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { formatRef, parseRef } from './sheet.ts';
import type { CellAlignment, CellBorder, CellFill, CellFont, RichTextRun, Sheet } from './sheet.ts';
import type { ImageExtension, Workbook, WorkbookImage, WorkbookShape, DocumentProperties } from './workbook.ts';
import type { ExcelValue } from './value.ts';
import { isError } from './value.ts';
import { renderChart } from './chart.ts';
import type { ChartDefinition } from './chart.ts';
import type { PivotArea, PivotDefinition, PivotField } from './pivot.ts';
import type { TableDefinition } from './table.ts';
import {
  renderCommentsXml,
  renderConditionalFormattingXml,
  renderDataValidationsXml,
  renderHyperlinksRels,
  renderHyperlinksXml,
  renderSheetProtectionXml,
} from './sheet-extras-writer.ts';
import type { CellComment } from './sheet-extras-writer.ts';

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

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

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
// スタイル (xl/styles.xml)
// ---------------------------------------------------------------------------

/**
 * Excel の組み込み表示形式 (formatCode -> numFmtId)。
 * src/styles.ts の BUILTIN_FORMATS と対応させる。
 */
const BUILTIN_FORMAT_IDS: Record<string, number> = {
  General: 0,
  '0': 1,
  '0.00': 2,
  '#,##0': 3,
  '#,##0.00': 4,
  '0%': 9,
  '0.00%': 10,
  '0.00E+00': 11,
  'm/d/yyyy': 14,
  'd-mmm-yy': 15,
  'd-mmm': 16,
  'mmm-yy': 17,
  'h:mm AM/PM': 18,
  'h:mm:ss AM/PM': 19,
  'h:mm': 20,
  'h:mm:ss': 21,
  'm/d/yyyy h:mm': 22,
  '#,##0 ;(#,##0)': 37,
  '#,##0 ;[Red](#,##0)': 38,
  '#,##0.00;(#,##0.00)': 39,
  '#,##0.00;[Red](#,##0.00)': 40,
  'mm:ss': 45,
  '[h]:mm:ss': 46,
  'mmss.0': 47,
  '##0.0E+0': 48,
  '@': 49,
};

/** 最初のカスタム numFmtId (Excel は 164 以降を自由枠とする)。 */
const FIRST_CUSTOM_NUMFMT_ID = 164;

/** 正規化済みのフォント (既定値で埋めたもの)。 */
interface FontSpec {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  size: number;
  name: string;
  color: string | null;
}

const DEFAULT_FONT: FontSpec = {
  bold: false,
  italic: false,
  underline: false,
  size: 11,
  name: 'Calibri',
  color: null,
};

/** "#ff0000" / "FF0000" を "FF0000" にする。不正値は null。 */
function normalizeRgb(value: string | undefined): string | null {
  if (value === undefined) return null;
  const raw = value.replace(/^#/, '');
  return /^[0-9a-fA-F]{6}$/.test(raw) ? raw.toUpperCase() : null;
}

function fontSpec(font: CellFont | undefined): FontSpec {
  return {
    bold: font?.bold === true,
    italic: font?.italic === true,
    underline: font?.underline === true,
    size: font?.size ?? DEFAULT_FONT.size,
    name: font?.name ?? DEFAULT_FONT.name,
    color: normalizeRgb(font?.color),
  };
}

function fontKey(font: FontSpec): string {
  return [
    font.bold ? 'b' : '',
    font.italic ? 'i' : '',
    font.underline ? 'u' : '',
    font.size,
    font.name,
    font.color ?? '',
  ].join('|');
}

function fontXml(font: FontSpec): string {
  let inner = '';
  if (font.bold) inner += '<b/>';
  if (font.italic) inner += '<i/>';
  if (font.underline) inner += '<u/>';
  inner += `<sz val="${numberText(font.size)}"/>`;
  if (font.color !== null) inner += `<color rgb="FF${font.color}"/>`;
  inner += `<name val="${escapeXml(font.name)}"/>`;
  return `<font>${inner}</font>`;
}

/** 配置の正規化キー。未指定は空文字。 */
function alignmentKey(alignment: CellAlignment | undefined): string {
  if (!alignment) return '';
  return [
    alignment.horizontal ?? '',
    alignment.vertical ?? '',
    alignment.wrapText === true ? '1' : '',
  ].join('|');
}

/** OOXML の vertical 値 ('middle' は 'center')。 */
function ooxmlVertical(v: CellAlignment['vertical']): string | undefined {
  return v === 'middle' ? 'center' : v;
}

function alignmentXml(alignment: CellAlignment | undefined): string {
  if (!alignment) return '';
  const attrs: string[] = [];
  if (alignment.horizontal !== undefined) attrs.push(`horizontal="${alignment.horizontal}"`);
  const vertical = ooxmlVertical(alignment.vertical);
  if (vertical !== undefined) attrs.push(`vertical="${vertical}"`);
  if (alignment.wrapText === true) attrs.push('wrapText="1"');
  return attrs.length === 0 ? '' : `<alignment ${attrs.join(' ')}/>`;
}

/** 罫線の 1 辺 (style と色 RRGGBB)。 */
interface BorderSide {
  style: string;
  color: string | null;
}

/** 正規化済みの罫線 (4 辺)。 */
interface BorderSpec {
  top?: BorderSide;
  bottom?: BorderSide;
  left?: BorderSide;
  right?: BorderSide;
}

/** "thin:FF0000" を { style: 'thin', color: 'FF0000' } にする。 */
function parseBorderSide(side: string | undefined): BorderSide | undefined {
  if (side === undefined || side === '') return undefined;
  const idx = side.indexOf(':');
  if (idx < 0) return { style: side, color: null };
  const style = side.slice(0, idx);
  return { style: style === '' ? 'thin' : style, color: normalizeRgb(side.slice(idx + 1)) };
}

function borderSpec(border: CellBorder | undefined): BorderSpec {
  return {
    top: parseBorderSide(border?.top),
    bottom: parseBorderSide(border?.bottom),
    left: parseBorderSide(border?.left),
    right: parseBorderSide(border?.right),
  };
}

function borderKey(border: BorderSpec): string {
  const side = (s: BorderSide | undefined): string =>
    s === undefined ? '' : `${s.style}:${s.color ?? ''}`;
  return [border.top, border.bottom, border.left, border.right].map(side).join('|');
}

function borderSideXml(name: string, side: BorderSide | undefined): string {
  if (side === undefined) return `<${name}/>`;
  if (side.color === null) return `<${name} style="${side.style}"/>`;
  return `<${name} style="${side.style}"><color rgb="FF${side.color}"/></${name}>`;
}

function borderXml(border: BorderSpec): string {
  return (
    `<border>` +
    borderSideXml('left', border.left) +
    borderSideXml('right', border.right) +
    borderSideXml('top', border.top) +
    borderSideXml('bottom', border.bottom) +
    `<diagonal/>` +
    `</border>`
  );
}

/** cellXfs の 1 要素 (表示形式・フォント・塗りつぶし・罫線・配置の参照)。 */
interface XfRecord {
  numFmtId: number;
  fontId: number;
  fillId: number;
  borderId: number;
  alignment?: CellAlignment;
}

interface StyleRegistry {
  /** <numFmts> に書くカスタム書式 (numFmtId, formatCode)。 */
  numFmts: [number, string][];
  /** <fonts> の内容 (index 0 は既定フォント)。 */
  fonts: FontSpec[];
  /** カスタム <fills> の色 (index 0 が styles.xml 上の fillId 2)。 */
  fills: string[];
  /** <borders> の内容 (index 0 は罫線なし)。 */
  borders: BorderSpec[];
  /** <cellXfs> の内容 (index 0 は Normal)。 */
  xfs: XfRecord[];
  /** セルの (formatCode, font, fill, alignment, border) -> cellXfs 上のスタイル ID。 */
  idOf(
    formatCode: string | undefined,
    font: CellFont | undefined,
    fill: CellFill | undefined,
    alignment?: CellAlignment,
    border?: CellBorder,
  ): number;
}

function buildStyleRegistry(workbook: Workbook): StyleRegistry {
  const numFmts: [number, string][] = [];
  const numFmtIdByCode = new Map<string, number>([['General', 0]]);
  const fonts: FontSpec[] = [DEFAULT_FONT];
  const fontIdByKey = new Map<string, number>([[fontKey(DEFAULT_FONT), 0]]);
  const fills: string[] = [];
  const fillIdByColor = new Map<string, number>();
  const borders: BorderSpec[] = [{}];
  const borderIdByKey = new Map<string, number>([[borderKey({}), 0]]);
  const xfs: XfRecord[] = [{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 }];

  const keyOf = (
    formatCode: string | undefined,
    font: CellFont | undefined,
    fillColor: string | null,
    alignment: CellAlignment | undefined,
    border: CellBorder | undefined,
  ): string =>
    `${formatCode ?? 'General'}|${fontKey(fontSpec(font))}|${fillColor ?? ''}|` +
    `${alignmentKey(alignment)}|${borderKey(borderSpec(border))}`;

  const xfIdByKey = new Map<string, number>([
    [keyOf(undefined, undefined, null, undefined, undefined), 0],
  ]);
  let nextCustomId = FIRST_CUSTOM_NUMFMT_ID;

  const numFmtIdOf = (formatCode: string | undefined): number => {
    if (formatCode === undefined || formatCode === 'General') return 0;
    const known = numFmtIdByCode.get(formatCode);
    if (known !== undefined) return known;
    let numFmtId = BUILTIN_FORMAT_IDS[formatCode];
    if (numFmtId === undefined) {
      numFmtId = nextCustomId++;
      numFmts.push([numFmtId, formatCode]);
    }
    numFmtIdByCode.set(formatCode, numFmtId);
    return numFmtId;
  };

  const register = (
    formatCode: string | undefined,
    font: CellFont | undefined,
    fill: CellFill | undefined,
    alignment: CellAlignment | undefined,
    border: CellBorder | undefined,
  ): void => {
    const spec = fontSpec(font);
    const fKey = fontKey(spec);
    const fillColor = normalizeRgb(fill?.color);
    const bSpec = borderSpec(border);
    const bKey = borderKey(bSpec);
    const key = `${formatCode ?? 'General'}|${fKey}|${fillColor ?? ''}|${alignmentKey(alignment)}|${bKey}`;
    if (xfIdByKey.has(key)) return;

    const numFmtId = numFmtIdOf(formatCode);

    let fontId = fontIdByKey.get(fKey);
    if (fontId === undefined) {
      fontId = fonts.length;
      fonts.push(spec);
      fontIdByKey.set(fKey, fontId);
    }

    let fillId = 0;
    if (fillColor !== null) {
      const known = fillIdByColor.get(fillColor);
      if (known !== undefined) {
        fillId = known;
      } else {
        fillId = fills.length + 2; // 0 = none, 1 = gray125
        fills.push(fillColor);
        fillIdByColor.set(fillColor, fillId);
      }
    }

    let borderId = borderIdByKey.get(bKey);
    if (borderId === undefined) {
      borderId = borders.length;
      borders.push(bSpec);
      borderIdByKey.set(bKey, borderId);
    }

    const id = xfs.length;
    xfs.push({
      numFmtId,
      fontId,
      fillId,
      borderId,
      alignment: alignment === undefined ? undefined : { ...alignment },
    });
    xfIdByKey.set(key, id);
  };

  for (const name of workbook.sheetNames()) {
    const sheet = workbook.getSheet(name);
    if (!sheet) continue;
    const seen = new Set<string>();
    const registerRef = (ref: string): void => {
      register(
        sheet.getFormat(ref),
        sheet.getFont(ref),
        sheet.getFill(ref),
        sheet.getAlignment(ref),
        sheet.getBorder(ref),
      );
    };
    // 既存の書式登録順 (formatEntries の順) を維持する。
    for (const [ref] of sheet.formatEntries()) {
      registerRef(ref);
      seen.add(ref);
    }
    for (const [ref] of sheet.fontEntries()) {
      if (seen.has(ref)) continue;
      registerRef(ref);
      seen.add(ref);
    }
    for (const [ref] of sheet.fillEntries()) {
      if (seen.has(ref)) continue;
      registerRef(ref);
      seen.add(ref);
    }
    for (const [ref] of sheet.alignmentEntries()) {
      if (seen.has(ref)) continue;
      registerRef(ref);
      seen.add(ref);
    }
    for (const [ref] of sheet.borderEntries()) {
      if (seen.has(ref)) continue;
      registerRef(ref);
      seen.add(ref);
    }
  }

  const idOf = (
    formatCode: string | undefined,
    font: CellFont | undefined,
    fill: CellFill | undefined,
    alignment?: CellAlignment,
    border?: CellBorder,
  ): number => {
    const key = keyOf(formatCode, font, normalizeRgb(fill?.color), alignment, border);
    return xfIdByKey.get(key) ?? 0;
  };

  return { numFmts, fonts, fills, borders, xfs, idOf };
}

function stylesXml(registry: StyleRegistry): string {
  const numFmtsXml =
    registry.numFmts.length === 0
      ? ''
      : `<numFmts count="${registry.numFmts.length}">` +
        registry.numFmts
          .map(
            ([id, code]) =>
              `<numFmt numFmtId="${id}" formatCode="${escapeXml(code)}"/>`,
          )
          .join('') +
        `</numFmts>`;

  const fontsXml = registry.fonts.map(fontXml).join('');
  const fillsXml =
    `<fill><patternFill patternType="none"/></fill>` +
    `<fill><patternFill patternType="gray125"/></fill>` +
    registry.fills
      .map(
        (color) =>
          `<fill><patternFill patternType="solid">` +
          `<fgColor rgb="FF${color}"/><bgColor indexed="64"/>` +
          `</patternFill></fill>`,
      )
      .join('');

  const xfsXml = registry.xfs
    .map((xf, i) => {
      const applyNumberFormat = i === 0 ? 0 : 1;
      const applyFont = xf.fontId === 0 ? '' : ' applyFont="1"';
      const applyFill = xf.fillId === 0 ? '' : ' applyFill="1"';
      const alignment = alignmentXml(xf.alignment);
      const applyAlignment = alignment === '' ? '' : ' applyAlignment="1"';
      const open =
        `<xf numFmtId="${xf.numFmtId}" fontId="${xf.fontId}" fillId="${xf.fillId}" borderId="${xf.borderId}" xfId="0"` +
        ` applyNumberFormat="${applyNumberFormat}"${applyFont}${applyFill}${applyAlignment}`;
      return alignment === '' ? `${open}/>` : `${open}>${alignment}</xf>`;
    })
    .join('');

  const bordersXml = registry.borders.map(borderXml).join('');

  // Excel が要求する順序: numFmts, fonts, fills, borders, cellStyleXfs,
  // cellXfs, cellStyles, dxfs
  return (
    `${XML_DECL}` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    numFmtsXml +
    `<fonts count="${registry.fonts.length}">${fontsXml}</fonts>` +
    `<fills count="${2 + registry.fills.length}">${fillsXml}</fills>` +
    `<borders count="${registry.borders.length}">${bordersXml}</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="${registry.xfs.length}">${xfsXml}</cellXfs>` +
    `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
    `<dxfs count="0"/>` +
    `</styleSheet>`
  );
}

// ---------------------------------------------------------------------------
// セルの列挙
// ---------------------------------------------------------------------------

/**
 * セルの列挙。Sheet.cellEntries() が公開 API。
 */
function cellEntries(sheet: Sheet): [string, ExcelValue][] {
  return sheet.cellEntries();
}

// ---------------------------------------------------------------------------
// シート XML
// ---------------------------------------------------------------------------

interface CellRecord {
  ref: string;
  value: ExcelValue;
  formula: string | undefined;
  format: string | undefined;
  font: CellFont | undefined;
  fill: CellFill | undefined;
  alignment: CellAlignment | undefined;
  border: CellBorder | undefined;
  richText: RichTextRun[] | undefined;
}

/** 共有文字列の 1 項目。runs を持てばリッチテキスト (<si><r>...)。 */
interface SharedString {
  text: string;
  runs?: RichTextRun[];
}

/** 値・数式・書式・フォント・塗り・配置・罫線・リッチテキストのいずれかを持つセルか。 */
function hasCellContent(cell: CellRecord): boolean {
  return (
    cell.value !== null ||
    cell.formula !== undefined ||
    cell.format !== undefined ||
    cell.font !== undefined ||
    cell.fill !== undefined ||
    cell.alignment !== undefined ||
    cell.border !== undefined ||
    cell.richText !== undefined
  );
}

function columnIndex(ref: string): number {
  return parseRef(ref).col;
}

function rowIndex(ref: string): number {
  return parseRef(ref).row;
}

function sharedKey(text: string, runs: RichTextRun[] | undefined): string {
  return runs === undefined ? `T:${text}` : `R:${JSON.stringify(runs)}`;
}

function sharedIndex(shared: SharedString[], text: string, runs?: RichTextRun[]): number {
  const key = sharedKey(text, runs);
  const found = shared.findIndex((entry) => sharedKey(entry.text, entry.runs) === key);
  if (found >= 0) return found;
  shared.push(runs === undefined ? { text } : { text, runs: runs.map((run) => ({ ...run })) });
  return shared.length - 1;
}

function cellXml(cell: CellRecord, shared: SharedString[], styles: StyleRegistry): string {
  const attrs: string[] = [`r="${cell.ref}"`];
  let body = '';

  if (
    cell.format !== undefined ||
    cell.font !== undefined ||
    cell.fill !== undefined ||
    cell.alignment !== undefined ||
    cell.border !== undefined
  ) {
    attrs.push(
      `s="${styles.idOf(cell.format, cell.font, cell.fill, cell.alignment, cell.border)}"`,
    );
  }

  if (cell.formula !== undefined) {
    const formula = cell.formula.startsWith('=') ? cell.formula.slice(1) : cell.formula;
    body += `<f>${escapeXml(formula)}</f>`;
  }

  const value = cell.value;
  if (cell.richText !== undefined && cell.formula === undefined) {
    const text = typeof value === 'string' ? value : cell.richText.map((run) => run.text).join('');
    attrs.push('t="s"');
    body += `<v>${sharedIndex(shared, text, cell.richText)}</v>`;
  } else if (value === null) {
    // 空セル: <v> は書かない
  } else if (typeof value === 'number') {
    body += `<v>${numberText(value)}</v>`;
  } else if (typeof value === 'boolean') {
    attrs.push('t="b"');
    body += `<v>${value ? 1 : 0}</v>`;
  } else if (typeof value === 'string') {
    if (cell.formula !== undefined) {
      // 数式のキャッシュ値が文字列の場合は t="str"
      attrs.push('t="str"');
      body += `<v>${escapeXml(value)}</v>`;
    } else {
      attrs.push('t="s"');
      body += `<v>${sharedIndex(shared, value)}</v>`;
    }
  } else if (isError(value)) {
    attrs.push('t="e"');
    body += `<v>${escapeXml(value.code)}</v>`;
  }

  return `<c ${attrs.join(' ')}>${body}</c>`;
}

function sheetXml(
  sheet: Sheet,
  shared: SharedString[],
  styles: StyleRegistry,
  drawingRelId?: string,
  tableRelIds: string[] = [],
  commentsRelId?: string,
): string {
  const cells = new Map<string, CellRecord>();

  const recordOf = (ref: string, value: ExcelValue, formula: string | undefined): CellRecord => ({
    ref,
    value,
    formula,
    format: sheet.getFormat(ref),
    font: sheet.getFont(ref),
    fill: sheet.getFill(ref),
    alignment: sheet.getAlignment(ref),
    border: sheet.getBorder(ref),
    richText: sheet.getRichText(ref),
  });

  for (const [ref, value] of cellEntries(sheet)) {
    cells.set(ref, recordOf(ref, value, sheet.getFormula(ref)));
  }
  for (const [ref, formula] of sheet.formulaEntries()) {
    const existing = cells.get(ref);
    if (existing) {
      existing.formula = formula;
    } else {
      cells.set(ref, recordOf(ref, sheet.get(ref), formula));
    }
  }
  // 値も数式も無いが書式・フォント・塗り・配置・罫線だけを持つセルも書き出す
  const styleOnlyRefs: string[] = [];
  for (const [ref] of sheet.formatEntries()) styleOnlyRefs.push(ref);
  for (const [ref] of sheet.fontEntries()) styleOnlyRefs.push(ref);
  for (const [ref] of sheet.fillEntries()) styleOnlyRefs.push(ref);
  for (const [ref] of sheet.alignmentEntries()) styleOnlyRefs.push(ref);
  for (const [ref] of sheet.borderEntries()) styleOnlyRefs.push(ref);
  for (const [ref] of sheet.richTextEntries()) styleOnlyRefs.push(ref);
  for (const ref of styleOnlyRefs) {
    if (!cells.has(ref)) cells.set(ref, recordOf(ref, null, undefined));
  }

  const records = [...cells.values()]
    .filter(hasCellContent)
    .sort((a, b) => rowIndex(a.ref) - rowIndex(b.ref) || columnIndex(a.ref) - columnIndex(b.ref));

  // 行番号 -> セル XML。行高だけの行も <row> として残す。
  const rowCells = new Map<number, string[]>();
  for (const record of records) {
    const row = rowIndex(record.ref);
    const list = rowCells.get(row) ?? [];
    list.push(cellXml(record, shared, styles));
    rowCells.set(row, list);
  }
  for (const [row] of sheet.rowHeightEntries()) {
    if (!rowCells.has(row)) rowCells.set(row, []);
  }
  for (const row of sheet.hiddenRowEntries()) {
    if (!rowCells.has(row)) rowCells.set(row, []);
  }
  for (const [row] of sheet.rowOutlineEntries()) {
    if (!rowCells.has(row)) rowCells.set(row, []);
  }

  const rows: string[] = [];
  for (const row of [...rowCells.keys()].sort((a, b) => a - b)) {
    const height = sheet.getRowHeight(row);
    const heightAttr =
      height === undefined ? '' : ` ht="${numberText(height)}" customHeight="1"`;
    const hiddenAttr = sheet.isRowHidden(row) ? ' hidden="1"' : '';
    const outline = sheet.getRowOutlineLevel(row);
    const outlineAttr = outline > 0 ? ` outlineLevel="${outline}"` : '';
    rows.push(
      `<row r="${row + 1}"${heightAttr}${hiddenAttr}${outlineAttr}>${(rowCells.get(row) ?? []).join('')}</row>`,
    );
  }

  // 列幅・非表示列 (<cols> は sheetData の前)
  const columnInfo = new Map<number, { width?: number; hidden?: boolean }>();
  for (const [col, width] of sheet.columnWidthEntries()) {
    const info = columnInfo.get(col) ?? {};
    info.width = width;
    columnInfo.set(col, info);
  }
  for (const col of sheet.hiddenColumnEntries()) {
    const info = columnInfo.get(col) ?? {};
    info.hidden = true;
    columnInfo.set(col, info);
  }
  const colsXml =
    columnInfo.size === 0
      ? ''
      : `<cols>` +
        [...columnInfo.entries()]
          .sort((a, b) => a[0] - b[0])
          .map(([col, info]) => {
            const widthAttr =
              info.width === undefined
                ? ''
                : ` width="${numberText(info.width)}" customWidth="1"`;
            const hiddenAttr = info.hidden === true ? ' hidden="1"' : '';
            return `<col min="${col + 1}" max="${col + 1}"${widthAttr}${hiddenAttr}/>`;
          })
          .join('') +
        `</cols>`;

  // 結合セル (sheetData の後)
  const mergedRanges = sheet.mergedRanges;
  const mergeCellsXml =
    mergedRanges.length === 0
      ? ''
      : `<mergeCells count="${mergedRanges.length}">` +
        mergedRanges.map((range) => `<mergeCell ref="${escapeXml(range)}"/>`).join('') +
        `</mergeCells>`;

  const hyperlinksXml = renderHyperlinksXml(sheet.hyperlinks);
  const conditionalXml = renderConditionalFormattingXml(sheet.conditionalFormats);
  const dataValidationsXml = renderDataValidationsXml(sheet.dataValidations);
  const protectionXml =
    sheet.protection === undefined ? '' : renderSheetProtectionXml(sheet.protection);
  const autoFilter = sheet.getAutoFilter();
  const autoFilterXml =
    autoFilter === undefined ? '' : `<autoFilter ref="${escapeXml(autoFilter)}"/>`;

  // タブ色とページ設定 (<sheetPr> は先頭、<pageSetup> は後方)。
  const tabColor = sheet.getTabColor();
  const pageSetup = sheet.getPageSetup();
  const hasOutline = sheet.rowOutlineEntries().length > 0;
  const sheetPrChildren =
    (tabColor === undefined ? '' : `<tabColor rgb="FF${tabColor}"/>`) +
    (hasOutline ? `<outlinePr summaryBelow="1" summaryRight="1"/>` : '') +
    (pageSetup.fitToWidth === undefined ? '' : `<pageSetUpPr fitToPage="1"/>`);
  const sheetPrXml = sheetPrChildren === '' ? '' : `<sheetPr>${sheetPrChildren}</sheetPr>`;

  // 固定ペイン (<sheetViews> は <cols> の前)。
  const freezePanes = sheet.getFreezePanes();
  let sheetViewsXml = '';
  if (freezePanes !== undefined) {
    const { col, row } = parseRef(freezePanes);
    const xSplit = col > 0 ? ` xSplit="${col}"` : '';
    const ySplit = row > 0 ? ` ySplit="${row}"` : '';
    const activePane = col > 0 && row > 0 ? 'bottomRight' : col > 0 ? 'topRight' : 'bottomLeft';
    sheetViewsXml =
      `<sheetViews><sheetView workbookViewId="0">` +
      `<pane${xSplit}${ySplit} topLeftCell="${freezePanes}" activePane="${activePane}" state="frozen"/>` +
      `</sheetView></sheetViews>`;
  }

  const pageSetupAttrs: string[] = [];
  if (pageSetup.orientation !== undefined) pageSetupAttrs.push(`orientation="${pageSetup.orientation}"`);
  if (pageSetup.paperSize !== undefined) pageSetupAttrs.push(`paperSize="${pageSetup.paperSize}"`);
  if (pageSetup.fitToWidth !== undefined) {
    pageSetupAttrs.push(`fitToWidth="${pageSetup.fitToWidth}" fitToHeight="0"`);
  }
  const pageSetupXml =
    pageSetupAttrs.length === 0 ? '' : `<pageSetup ${pageSetupAttrs.join(' ')}/>`;
  const printOptionsXml = pageSetup.printArea === undefined ? '' : `<printOptions/>`;

  const hasRel =
    drawingRelId !== undefined ||
    tableRelIds.length > 0 ||
    commentsRelId !== undefined ||
    hyperlinksXml !== '';
  const relNs = hasRel ? ` xmlns:r="${DOC_REL_NS}"` : '';
  const drawingXml =
    drawingRelId === undefined ? '' : `<drawing r:id="${drawingRelId}"/>`;
  // VML は省略するので、legacyDrawing はコメントパーツへの参照として置く。
  const legacyDrawingXml =
    commentsRelId === undefined ? '' : `<legacyDrawing r:id="${commentsRelId}"/>`;
  const tablePartsXml =
    tableRelIds.length === 0
      ? ''
      : `<tableParts count="${tableRelIds.length}">` +
        tableRelIds.map((id) => `<tablePart r:id="${id}"/>`).join('') +
        `</tableParts>`;

  // OOXML の要素順: cols -> sheetData -> sheetProtection -> mergeCells
  // -> conditionalFormatting -> dataValidations -> hyperlinks -> drawing
  // -> legacyDrawing -> tableParts。
  return (
    `${XML_DECL}` +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"${relNs}>` +
    sheetPrXml +
    sheetViewsXml +
    colsXml +
    `<sheetData>${rows.join('')}</sheetData>` +
    protectionXml +
    autoFilterXml +
    mergeCellsXml +
    conditionalXml +
    dataValidationsXml +
    hyperlinksXml +
    printOptionsXml +
    pageSetupXml +
    drawingXml +
    legacyDrawingXml +
    tablePartsXml +
    `</worksheet>`
  );
}

// ---------------------------------------------------------------------------
// ブック XML
// ---------------------------------------------------------------------------

/** "A1:C10" -> "$A$1:$C$10" (印刷範囲の definedName 用)。 */
function absolutePrintRange(range: string): string {
  return range
    .split(':')
    .map((part) => {
      const m = /^([A-Za-z]+)([0-9]+)$/.exec(part.replace(/\$/g, ''));
      return m === null ? part : `$${m[1]!.toUpperCase()}$${m[2]}`;
    })
    .join(':');
}

function workbookXml(workbook: Workbook): string {
  const names = workbook.sheetNames();
  const sheets = names
    .map((name, i) => {
      const sheet = workbook.getSheet(name);
      const hidden = sheet !== undefined && sheet.isHidden();
      return `<sheet name="${escapeXml(name)}" sheetId="${i + 1}"${hidden ? ' state="hidden"' : ''} r:id="rId${i + 1}"/>`;
    })
    .join('');

  const definedNames: string[] = workbook
    .nameEntries()
    .map(
      ([name, ref]) =>
        `<definedName name="${escapeXml(name)}">${escapeXml(ref)}</definedName>`,
    );
  names.forEach((name, i) => {
    const printArea = workbook.getSheet(name)?.getPageSetup().printArea;
    if (printArea === undefined) return;
    const quoted = `'${name.replace(/'/g, "''")}'`;
    definedNames.push(
      `<definedName name="_xlnm.Print_Area" localSheetId="${i}">${escapeXml(`${quoted}!${absolutePrintRange(printArea)}`)}</definedName>`,
    );
  });
  const definedXml =
    definedNames.length === 0 ? '' : `<definedNames>${definedNames.join('')}</definedNames>`;

  const activeName = workbook.activeSheetName;
  const activeIndex = activeName === undefined ? 0 : Math.max(0, names.indexOf(activeName));
  const bookViewsXml = `<bookViews><workbookView activeTab="${activeIndex}"/></bookViews>`;

  const pr = `<workbookPr date1904="${workbook.date1904 ? '1' : '0'}"/>`;

  return (
    `${XML_DECL}` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
    `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `${pr}${bookViewsXml}<sheets>${sheets}</sheets>${definedXml}</workbook>`
  );
}

// ---------------------------------------------------------------------------
// パッケージ
// ---------------------------------------------------------------------------

const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

const IMAGE_CONTENT_TYPES: Record<ImageExtension, string> = {
  png: 'image/png',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
};

function contentTypesXml(
  sheetCount: number,
  chartCount = 0,
  pivotCount = 0,
  tableCount = 0,
  drawingCount = 0,
  imageExtensions: ImageExtension[] = [],
  hasVbaProject = false,
  commentSheetIndices: number[] = [],
  hasDocumentProperties = false,
  hasTheme = false,
): string {
  const workbookContentType = hasVbaProject
    ? 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
    : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
  const overrides: string[] = [
    `<Override PartName="/xl/workbook.xml" ContentType="${workbookContentType}"/>`,
  ];
  for (let i = 1; i <= sheetCount; i++) {
    overrides.push(
      `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    );
  }
  for (const i of commentSheetIndices) {
    overrides.push(
      `<Override PartName="/xl/comments${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`,
    );
  }
  if (commentSheetIndices.length > 0) {
    overrides.push(
      `<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>`,
    );
  }
  overrides.push(
    `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>`,
  );
  overrides.push(
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`,
  );
  for (let i = 1; i <= drawingCount; i++) {
    overrides.push(
      `<Override PartName="/xl/drawings/drawing${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`,
    );
  }
  for (let i = 1; i <= chartCount; i++) {
    overrides.push(
      `<Override PartName="/xl/charts/chart${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
    );
  }
  for (let i = 1; i <= pivotCount; i++) {
    overrides.push(
      `<Override PartName="/xl/pivotTables/pivotTable${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>`,
    );
    overrides.push(
      `<Override PartName="/xl/pivotCache/pivotCacheDefinition${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>`,
    );
    overrides.push(
      `<Override PartName="/xl/pivotCache/pivotCacheRecords${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/>`,
    );
  }
  for (let i = 1; i <= tableCount; i++) {
    overrides.push(
      `<Override PartName="/xl/tables/table${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`,
    );
  }
  if (hasVbaProject) {
    overrides.push(
      `<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>`,
    );
  }
  if (hasDocumentProperties) {
    overrides.push(
      `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`,
    );
    overrides.push(
      `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`,
    );
  }
  if (hasTheme) {
    overrides.push(
      `<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`,
    );
  }

  return (
    `${XML_DECL}` +
    `<Types xmlns="${CONTENT_TYPES_NS}">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    imageExtensions
      .map((ext) => `<Default Extension="${ext}" ContentType="${IMAGE_CONTENT_TYPES[ext]}"/>`)
      .join('') +
    overrides.join('') +
    `</Types>`
  );
}

function rootRelsXml(hasDocumentProperties = false): string {
  const propsRels = hasDocumentProperties
    ? `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
      `<Relationship Id="rId3" Type="${DOC_REL_NS}/extended-properties" Target="docProps/app.xml"/>`
    : '';
  return (
    `${XML_DECL}` +
    `<Relationships xmlns="${RELS_NS}">` +
    `<Relationship Id="rId1" Type="${DOC_REL_NS}/officeDocument" Target="xl/workbook.xml"/>` +
    propsRels +
    `</Relationships>`
  );
}

const CORE_PROPS_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties';
const DC_NS = 'http://purl.org/dc/elements/1.1/';
const DCTERMS_NS = 'http://purl.org/dc/terms/';
const DCMITYPE_NS = 'http://purl.org/dc/dcmitype/';
const XSI_NS = 'http://www.w3.org/2001/XMLSchema-instance';
const APP_PROPS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const VT_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';

/** docProps/core.xml (タイトル・作成者・日付など)。 */
function corePropsXml(props: DocumentProperties): string {
  const parts: string[] = [];
  if (props.title !== undefined) parts.push(`<dc:title>${escapeXml(props.title)}</dc:title>`);
  if (props.subject !== undefined) parts.push(`<dc:subject>${escapeXml(props.subject)}</dc:subject>`);
  if (props.creator !== undefined) parts.push(`<dc:creator>${escapeXml(props.creator)}</dc:creator>`);
  if (props.keywords !== undefined) parts.push(`<cp:keywords>${escapeXml(props.keywords)}</cp:keywords>`);
  if (props.description !== undefined) {
    parts.push(`<dc:description>${escapeXml(props.description)}</dc:description>`);
  }
  if (props.lastModifiedBy !== undefined) {
    parts.push(`<cp:lastModifiedBy>${escapeXml(props.lastModifiedBy)}</cp:lastModifiedBy>`);
  }
  if (props.created !== undefined) {
    parts.push(
      `<dcterms:created xsi:type="dcterms:W3CDTF">${props.created.toISOString()}</dcterms:created>`,
    );
  }
  if (props.modified !== undefined) {
    parts.push(
      `<dcterms:modified xsi:type="dcterms:W3CDTF">${props.modified.toISOString()}</dcterms:modified>`,
    );
  }
  if (props.category !== undefined) {
    parts.push(`<cp:category>${escapeXml(props.category)}</cp:category>`);
  }
  return (
    `${XML_DECL}` +
    `<cp:coreProperties xmlns:cp="${CORE_PROPS_NS}" xmlns:dc="${DC_NS}" ` +
    `xmlns:dcterms="${DCTERMS_NS}" xmlns:dcmitype="${DCMITYPE_NS}" xmlns:xsi="${XSI_NS}">` +
    `${parts.join('')}</cp:coreProperties>`
  );
}

/** docProps/app.xml (会社名・管理者など)。 */
function appPropsXml(props: DocumentProperties): string {
  const parts: string[] = [];
  if (props.company !== undefined) parts.push(`<Company>${escapeXml(props.company)}</Company>`);
  if (props.manager !== undefined) parts.push(`<Manager>${escapeXml(props.manager)}</Manager>`);
  return (
    `${XML_DECL}` +
    `<Properties xmlns="${APP_PROPS_NS}" xmlns:vt="${VT_NS}">${parts.join('')}</Properties>`
  );
}

function workbookRelsXml(
  sheetCount: number,
  pivotCount = 0,
  hasVbaProject = false,
  hasTheme = false,
): string {
  const rels: string[] = [];
  for (let i = 1; i <= sheetCount; i++) {
    rels.push(
      `<Relationship Id="rId${i}" Type="${DOC_REL_NS}/worksheet" Target="worksheets/sheet${i}.xml"/>`,
    );
  }
  rels.push(
    `<Relationship Id="rId${sheetCount + 1}" Type="${DOC_REL_NS}/sharedStrings" Target="sharedStrings.xml"/>`,
  );
  rels.push(
    `<Relationship Id="rId${sheetCount + 2}" Type="${DOC_REL_NS}/styles" Target="styles.xml"/>`,
  );
  for (let i = 1; i <= pivotCount; i++) {
    rels.push(
      `<Relationship Id="rId${sheetCount + 2 + i}" Type="${DOC_REL_NS}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition${i}.xml"/>`,
    );
  }
  let nextId = sheetCount + 2 + pivotCount + 1;
  if (hasVbaProject) {
    rels.push(
      `<Relationship Id="rId${nextId++}" Type="${DOC_REL_NS}/vbaProject" Target="vbaProject.bin"/>`,
    );
  }
  if (hasTheme) {
    rels.push(
      `<Relationship Id="rId${nextId++}" Type="${DOC_REL_NS}/theme" Target="theme/theme1.xml"/>`,
    );
  }
  return `${XML_DECL}<Relationships xmlns="${RELS_NS}">${rels.join('')}</Relationships>`;
}

function richTextRunXml(run: RichTextRun): string {
  const props: string[] = [];
  if (run.bold === true) props.push('<b/>');
  if (run.italic === true) props.push('<i/>');
  if (run.underline === true) props.push('<u/>');
  if (run.size !== undefined) props.push(`<sz val="${numberText(run.size)}"/>`);
  const color = normalizeRgb(run.color);
  if (color !== null) props.push(`<color rgb="FF${color}"/>`);
  if (run.font !== undefined) props.push(`<rFont val="${escapeXml(run.font)}"/>`);
  const rPr = props.length === 0 ? '' : `<rPr>${props.join('')}</rPr>`;
  return `<r>${rPr}<t xml:space="preserve">${escapeXml(run.text)}</t></r>`;
}

function sharedStringsXml(shared: SharedString[]): string {
  const items = shared
    .map((entry) =>
      entry.runs === undefined
        ? `<si><t xml:space="preserve">${escapeXml(entry.text)}</t></si>`
        : `<si>${entry.runs.map(richTextRunXml).join('')}</si>`,
    )
    .join('');
  return (
    `${XML_DECL}` +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
    `count="${shared.length}" uniqueCount="${shared.length}">${items}</sst>`
  );
}

// ---------------------------------------------------------------------------
// グラフ (drawing + chart)
// ---------------------------------------------------------------------------

const DRAWING_NS = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const CHART_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const DRAWING_MAIN_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/** drawing 内に配置する画像 (媒体番号は xl/media/imageN の N)。 */
interface DrawingImage {
  image: WorkbookImage;
  mediaIndex: number;
}

/** グラフの twoCellAnchor。relId は drawing のリレーション ID。 */
function chartAnchorXml(index: number, relId: string): string {
  const topRow = index * 15;
  return (
    `<xdr:twoCellAnchor>` +
    `<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${topRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
    `<xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${topRow + 14}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
    `<xdr:graphicFrame macro="">` +
    `<xdr:nvGraphicFramePr><xdr:cNvPr id="${index + 2}" name="Chart ${index + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
    `<a:graphic><a:graphicData uri="${CHART_NS}">` +
    `<c:chart xmlns:c="${CHART_NS}" xmlns:r="${DOC_REL_NS}" r:id="${relId}"/>` +
    `</a:graphicData></a:graphic>` +
    `</xdr:graphicFrame>` +
    `<xdr:clientData/>` +
    `</xdr:twoCellAnchor>`
  );
}

/** 画像の twoCellAnchor (xdr:pic + a:blip r:embed)。 */
function imageAnchorXml(entry: DrawingImage, relId: string, shapeId: number): string {
  const a = entry.image.anchor;
  return (
    `<xdr:twoCellAnchor>` +
    `<xdr:from><xdr:col>${a.fromCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${a.fromRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
    `<xdr:to><xdr:col>${a.toCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${a.toRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
    `<xdr:pic>` +
    `<xdr:nvPicPr><xdr:cNvPr id="${shapeId}" name="Picture ${entry.mediaIndex}"/>` +
    `<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
    `<xdr:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
    `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
    `</xdr:pic>` +
    `<xdr:clientData/>` +
    `</xdr:twoCellAnchor>`
  );
}

/** 色文字列を srgbClr 用の 6 桁 HEX にする (不正値は既定色)。 */
function shapeColor(value: string | undefined, fallback: string): string {
  const raw = (value ?? fallback).replace(/^#/, '');
  return /^[0-9a-fA-F]{6}$/.test(raw) ? raw.toUpperCase() : fallback;
}

/**
 * 図形 (xdr:sp) の twoCellAnchor。
 * リレーションを持たないので rId は不要。
 */
function shapeAnchorXml(shape: WorkbookShape, shapeId: number): string {
  const a = shape.anchor;
  const fill = shapeColor(shape.fillColor, 'FFFFFF');
  const line = shapeColor(shape.lineColor, '000000');
  return (
    `<xdr:twoCellAnchor>` +
    `<xdr:from><xdr:col>${a.fromCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${a.fromRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
    `<xdr:to><xdr:col>${a.toCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${a.toRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
    `<xdr:sp macro="" textlink="">` +
    `<xdr:nvSpPr><xdr:cNvPr id="${shapeId}" name="Shape ${shapeId}"/><xdr:cNvSpPr/></xdr:nvSpPr>` +
    `<xdr:spPr>` +
    `<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` +
    `<a:ln><a:solidFill><a:srgbClr val="${line}"/></a:solidFill></a:ln>` +
    `</xdr:spPr>` +
    `<xdr:txBody><a:bodyPr/><a:lstStyle/>` +
    `<a:p><a:r><a:rPr lang="ja-JP" sz="1100"/><a:t>${escapeXml(shape.text)}</a:t></a:r></a:p>` +
    `</xdr:txBody>` +
    `</xdr:sp>` +
    `<xdr:clientData/>` +
    `</xdr:twoCellAnchor>`
  );
}

/**
 * xl/drawings/drawingN.xml。
 * グラフを先に置き (rId1..chartCount)、その後に画像、最後に図形を置く。
 */
function drawingXml(chartCount: number, images: DrawingImage[], shapes: WorkbookShape[] = []): string {
  const anchors: string[] = [];
  for (let i = 0; i < chartCount; i++) {
    anchors.push(chartAnchorXml(i, `rId${i + 1}`));
  }
  images.forEach((entry, j) => {
    anchors.push(
      imageAnchorXml(entry, `rId${chartCount + j + 1}`, chartCount + j + 2),
    );
  });
  shapes.forEach((shape, k) => {
    anchors.push(shapeAnchorXml(shape, chartCount + images.length + k + 2));
  });

  const relNs = images.length > 0 ? ` xmlns:r="${DOC_REL_NS}"` : '';
  return (
    `${XML_DECL}` +
    `<xdr:wsDr xmlns:xdr="${DRAWING_NS}" xmlns:a="${DRAWING_MAIN_NS}"${relNs}>` +
    anchors.join('') +
    `</xdr:wsDr>`
  );
}

/** xl/drawings/_rels/drawingN.xml.rels (rIdN -> chart / image)。 */
function drawingRelsXml(chartCount: number, images: DrawingImage[]): string {
  const rels: string[] = [];
  for (let i = 1; i <= chartCount; i++) {
    rels.push(
      `<Relationship Id="rId${i}" Type="${DOC_REL_NS}/chart" Target="../charts/chart${i}.xml"/>`,
    );
  }
  images.forEach((entry, j) => {
    rels.push(
      `<Relationship Id="rId${chartCount + j + 1}" Type="${DOC_REL_NS}/image" ` +
      `Target="../media/image${entry.mediaIndex}.${entry.image.extension}"/>`,
    );
  });
  return `${XML_DECL}<Relationships xmlns="${RELS_NS}">${rels.join('')}</Relationships>`;
}

interface SheetRelationship {
  id: string;
  type: string;
  target: string;
}

/** xl/worksheets/_rels/sheetN.xml.rels (drawing / table / comments / hyperlink)。 */
function sheetRelsXml(rels: (SheetRelationship | string)[]): string {
  return (
    `${XML_DECL}` +
    `<Relationships xmlns="${RELS_NS}">` +
    rels
      .map((rel) =>
        typeof rel === 'string'
          ? rel
          : `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${escapeXml(rel.target)}"/>`,
      )
      .join('') +
    `</Relationships>`
  );
}

// ---------------------------------------------------------------------------
// ピボットテーブル / ピボットキャッシュ
// ---------------------------------------------------------------------------

const PIVOT_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

function axisOf(field: PivotField): string | undefined {
  switch (field.area) {
    case 'row': return 'axisRow';
    case 'column': return 'axisCol';
    case 'page': return 'axisPage';
    default: return undefined;
  }
}

/** 定義に現れるソースフィールド番号の最大値から、pivotFields の要素数を決める。 */
function pivotFieldCount(def: PivotDefinition): number {
  let max = -1;
  for (const f of def.fields) if (f.sourceIndex > max) max = f.sourceIndex;
  return max + 1;
}

/**
 * xl/pivotTables/pivotTableN.xml を生成する。
 *
 * parsePivotTable が復元できる形にすることを優先し、pivotFields には
 * ソースフィールド番号順で 1 要素ずつ置く (値専用フィールドは dataField="1")。
 */
function pivotTableXml(def: PivotDefinition, index: number): string {
  const count = pivotFieldCount(def);

  // 同じソースフィールドが複数の領域に現れる場合は優先度の高いものを採る。
  const AREA_PRIORITY: Record<PivotArea, number> = {
    row: 4,
    column: 3,
    page: 2,
    data: 1,
    hidden: 0,
  };
  const nameByIndex: string[] = [];
  const areaByIndex: PivotArea[] = [];
  for (const f of def.fields) {
    const i = f.sourceIndex;
    if (nameByIndex[i] === undefined) nameByIndex[i] = f.name;
    const prev = areaByIndex[i];
    if (prev === undefined || AREA_PRIORITY[f.area]! > AREA_PRIORITY[prev]!) {
      areaByIndex[i] = f.area;
    }
  }

  const pivotFields: string[] = [];
  for (let i = 0; i < count; i++) {
    const name = nameByIndex[i] ?? `Field${i}`;
    const area = areaByIndex[i] ?? 'hidden';
    if (area === 'data') {
      pivotFields.push(`<pivotField dataField="1"/>`);
    } else {
      const axis = axisOf({ sourceIndex: i, name, area });
      const axisAttr = axis === undefined ? '' : ` axis="${axis}"`;
      const showAll = axis === undefined ? '' : ' showAll="0"';
      pivotFields.push(`<pivotField name="${escapeXml(name)}"${axisAttr}${showAll}/>`);
    }
  }

  const order = (area: string): number[] =>
    def.fields.filter((f) => f.area === area).map((f) => f.sourceIndex);

  const rowOrder = order('row');
  const colOrder = order('column');
  const pageOrder = order('page');

  const rowXml =
    rowOrder.length === 0
      ? ''
      : `<rowFields count="${rowOrder.length}">${rowOrder.map((x) => `<field x="${x}"/>`).join('')}</rowFields>`;
  const colXml =
    colOrder.length === 0
      ? ''
      : `<colFields count="${colOrder.length}">${colOrder.map((x) => `<field x="${x}"/>`).join('')}</colFields>`;
  const pageXml =
    pageOrder.length === 0
      ? ''
      : `<pageFields count="${pageOrder.length}">${pageOrder.map((x) => `<pageField fld="${x}"/>`).join('')}</pageFields>`;

  const dataFields = def.fields.filter((f) => f.area === 'data');
  const dataXml =
    dataFields.length === 0
      ? ''
      : `<dataFields count="${dataFields.length}">` +
        dataFields
          .map(
            (f) =>
              `<dataField name="${escapeXml(f.name)}" fld="${f.sourceIndex}" subtotal="${f.function ?? 'sum'}"/>`,
          )
          .join('') +
        `</dataFields>`;

  return (
    `${XML_DECL}` +
    `<pivotTableDefinition xmlns="${PIVOT_NS}" name="PivotTable${index}" cacheId="${index}" ` +
    `dataOnRows="1" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" ` +
    `applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1">` +
    `<location ref="A1" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>` +
    `<pivotFields count="${count}">${pivotFields.join('')}</pivotFields>` +
    rowXml +
    colXml +
    pageXml +
    dataXml +
    `</pivotTableDefinition>`
  );
}

/** 最小限のピボットキャッシュ定義。 */
function pivotCacheDefinitionXml(def: PivotDefinition, sheetName: string): string {
  const count = pivotFieldCount(def);
  const names: string[] = [];
  for (const f of def.fields) {
    if (names[f.sourceIndex] === undefined) names[f.sourceIndex] = f.name;
  }
  const fields: string[] = [];
  for (let i = 0; i < count; i++) {
    fields.push(
      `<cacheField name="${escapeXml(names[i] ?? `Field${i}`)}" numFmtId="0"><sharedItems count="0"/></cacheField>`,
    );
  }
  return (
    `${XML_DECL}` +
    `<pivotCacheDefinition xmlns="${PIVOT_NS}" xmlns:r="${DOC_REL_NS}" ` +
    `r:id="rId1" invalid="1" refreshOnLoad="1" recordCount="0">` +
    `<cacheSource type="worksheet">` +
    `<worksheetSource ref="A1" sheet="${escapeXml(sheetName)}"/>` +
    `</cacheSource>` +
    `<cacheFields count="${count}">${fields.join('')}</cacheFields>` +
    `</pivotCacheDefinition>`
  );
}

/** 最小限のピボットキャッシュレコード (0 件)。 */
function pivotCacheRecordsXml(): string {
  return `${XML_DECL}<pivotCacheRecords xmlns="${PIVOT_NS}" count="0"/>`;
}

// ---------------------------------------------------------------------------
// テーブル (ListObject)
// ---------------------------------------------------------------------------

/** ヘッダー行を除いた autoFilter 用の範囲 (集計行は含めない)。 */
function tableFilterRef(def: TableDefinition): string | undefined {
  if (def.headerRowCount <= 0) return undefined;
  const parts = def.ref.split(':');
  const first = parts[0];
  const second = parts[1] ?? first;
  if (!first || !second) return undefined;
  try {
    const a = parseRef(first);
    const b = parseRef(second);
    const row0 = Math.min(a.row, b.row);
    const row1 = Math.max(a.row, b.row) - Math.max(0, def.totalsRowCount);
    if (row1 < row0) return undefined;
    return `${formatRef(Math.min(a.col, b.col), row0)}:${formatRef(Math.max(a.col, b.col), row1)}`;
  } catch {
    return undefined;
  }
}

/** xl/tables/tableN.xml を生成する。 */
function tableXml(def: TableDefinition, index: number): string {
  const header = Math.max(0, def.headerRowCount);
  const totals = Math.max(0, def.totalsRowCount);
  const filterRef = tableFilterRef(def);
  const columns = def.columns
    .map(
      (name, i) =>
        `<tableColumn id="${i + 1}" name="${escapeXml(name)}"/>`,
    )
    .join('');

  return (
    `${XML_DECL}` +
    `<table xmlns="${PIVOT_NS}" id="${index}" name="${escapeXml(def.name)}" ` +
    `displayName="${escapeXml(def.displayName)}" ref="${escapeXml(def.ref)}" ` +
    `headerRowCount="${header}" totalsRowCount="${totals}">` +
    (filterRef === undefined ? '' : `<autoFilter ref="${escapeXml(filterRef)}"/>`) +
    `<tableColumns count="${def.columns.length}">${columns}</tableColumns>` +
    `<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" ` +
    `showRowStripes="1" showColumnStripes="0"/>` +
    `</table>`
  );
}

// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------

/** Workbook を .xlsx のバイト列に変換する。 */
export function writeXlsxBuffer(workbook: Workbook): Buffer {
  const names = workbook.sheetNames();
  const shared: SharedString[] = [];
  const styles = buildStyleRegistry(workbook);
  const theme = workbook.getTheme();
  const documentProperties = workbook.getProperties();
  const hasDocumentProperties = Object.keys(documentProperties).length > 0;
  const charts: ChartDefinition[] = workbook.charts;
  const pivots: PivotDefinition[] = workbook.pivots;
  const tables: TableDefinition[] = workbook.tables;
  // グラフは先頭シートに配置する (シートが無ければパーツも作らない)。
  const hasCharts = charts.length > 0 && names.length > 0;

  // 画像はシートごとにまとめる。media の番号は images 配列の順で振る。
  const images = workbook.images;
  const imageExtensions: ImageExtension[] = [];
  const imagesBySheet = new Map<number, DrawingImage[]>();
  images.forEach((image, i) => {
    // シートが無ければ画像も配置できない (グラフと同じ扱い)。
    if (names.length === 0) return;
    if (!imageExtensions.includes(image.extension)) imageExtensions.push(image.extension);
    let sheetIndex = 0;
    if (image.sheet !== undefined) {
      const key = image.sheet.toUpperCase();
      sheetIndex = names.findIndex((name) => name.toUpperCase() === key);
      if (sheetIndex < 0) {
        throw new Error(`Unknown sheet for image: ${image.sheet}`);
      }
    }
    const list = imagesBySheet.get(sheetIndex) ?? [];
    list.push({ image, mediaIndex: i + 1 });
    imagesBySheet.set(sheetIndex, list);
  });

  // 図形も画像と同じくシートごとにまとめる。
  const shapes = workbook.shapes;
  const shapesBySheet = new Map<number, WorkbookShape[]>();
  for (const shape of shapes) {
    if (names.length === 0) break;
    let sheetIndex = 0;
    if (shape.sheet !== undefined) {
      const key = shape.sheet.toUpperCase();
      sheetIndex = names.findIndex((name) => name.toUpperCase() === key);
      if (sheetIndex < 0) {
        throw new Error(`Unknown sheet for shape: ${shape.sheet}`);
      }
    }
    const list = shapesBySheet.get(sheetIndex) ?? [];
    list.push(shape);
    shapesBySheet.set(sheetIndex, list);
  }

  // シート -> drawing 番号。グラフの drawing1 (先頭シート) を先に確保し、
  // 画像・図形のあるシートへ残りを割り当てる。同じシートでは 1 つの drawing を共有する。
  const drawingBySheet = new Map<number, number>();
  let nextDrawing = 1;
  if (hasCharts) drawingBySheet.set(0, nextDrawing++);
  const drawingSheets = new Set<number>([...imagesBySheet.keys(), ...shapesBySheet.keys()]);
  for (const sheetIndex of [...drawingSheets].sort((a, b) => a - b)) {
    if (!drawingBySheet.has(sheetIndex)) drawingBySheet.set(sheetIndex, nextDrawing++);
  }

  const tablesBySheet = new Map<string, { def: TableDefinition; index: number }[]>();
  tables.forEach((def, i) => {
    const key = def.sheet.toUpperCase();
    const list = tablesBySheet.get(key) ?? [];
    list.push({ def, index: i + 1 });
    tablesBySheet.set(key, list);
  });

  const sheets: ZipFile[] = [];
  const sheetRels: ZipFile[] = [];
  const commentParts: ZipFile[] = [];
  const vmlParts: ZipFile[] = [];
  const commentSheetIndices: number[] = [];
  names.forEach((name, i) => {
    const sheet = workbook.getSheet(name);
    if (!sheet) return;

    const sheetTables = tablesBySheet.get(name.toUpperCase()) ?? [];
    const rels: (SheetRelationship | string)[] = [];
    let nextRelId = 1;
    // ハイパーリンクは rId1 から採番する (renderHyperlinksXml/Rels の規則)。
    const hyperlinkRelsXml = renderHyperlinksRels(sheet.hyperlinks);
    if (hyperlinkRelsXml !== '') {
      rels.push(hyperlinkRelsXml);
      nextRelId += sheet.hyperlinks.filter((link) => !link.target.startsWith('#')).length;
    }
    const drawingIndex = drawingBySheet.get(i);
    const drawingRelId = drawingIndex === undefined ? undefined : `rId${nextRelId++}`;
    if (drawingRelId !== undefined && drawingIndex !== undefined) {
      rels.push({
        id: drawingRelId,
        type: `${DOC_REL_NS}/drawing`,
        target: `../drawings/drawing${drawingIndex}.xml`,
      });
    }
    const tableRelIds = sheetTables.map((entry) => {
      const id = `rId${nextRelId++}`;
      rels.push({
        id,
        type: `${DOC_REL_NS}/table`,
        target: `../tables/table${entry.index}.xml`,
      });
      return id;
    });
    const comments = sheet.comments;
    let legacyRelId: string | undefined;
    if (comments.length > 0) {
      const commentsRelId = `rId${nextRelId++}`;
      rels.push({
        id: commentsRelId,
        type: `${DOC_REL_NS}/comments`,
        target: `../comments${i + 1}.xml`,
      });
      legacyRelId = `rId${nextRelId++}`;
      rels.push({
        id: legacyRelId,
        type: `${DOC_REL_NS}/vmlDrawing`,
        target: `../drawings/vmlDrawing${i + 1}.vml`,
      });
      commentParts.push({
        name: `xl/comments${i + 1}.xml`,
        data: Buffer.from(renderCommentsXml(comments), 'utf8'),
      });
      vmlParts.push({
        name: `xl/drawings/vmlDrawing${i + 1}.vml`,
        data: Buffer.from(renderCommentsVml(comments), 'utf8'),
      });
      commentSheetIndices.push(i + 1);
    }

    sheets.push({
      name: `xl/worksheets/sheet${i + 1}.xml`,
      data: Buffer.from(
        sheetXml(sheet, shared, styles, drawingRelId, tableRelIds, legacyRelId),
        'utf8',
      ),
    });
    if (rels.length > 0) {
      sheetRels.push({
        name: `xl/worksheets/_rels/sheet${i + 1}.xml.rels`,
        data: Buffer.from(sheetRelsXml(rels), 'utf8'),
      });
    }
  });

  const chartParts: ZipFile[] = [];
  if (hasCharts) {
    charts.forEach((def, i) => {
      chartParts.push({
        name: `xl/charts/chart${i + 1}.xml`,
        data: Buffer.from(renderChart(def), 'utf8'),
      });
    });
  }

  // drawing はシート単位で 1 つ (グラフと画像は同じ drawing を共有できる)。
  const drawingParts: ZipFile[] = [];
  const sheetByDrawing = new Map<number, number>();
  for (const [sheetIndex, drawingIndex] of drawingBySheet) {
    sheetByDrawing.set(drawingIndex, sheetIndex);
  }
  for (let n = 1; n <= drawingBySheet.size; n++) {
    const sheetIndex = sheetByDrawing.get(n) ?? 0;
    const chartCount = hasCharts && n === 1 ? charts.length : 0;
    const drawingImages = imagesBySheet.get(sheetIndex) ?? [];
    const drawingShapes = shapesBySheet.get(sheetIndex) ?? [];
    drawingParts.push({
      name: `xl/drawings/drawing${n}.xml`,
      data: Buffer.from(drawingXml(chartCount, drawingImages, drawingShapes), 'utf8'),
    });
    // 図形だけの drawing はリレーションを持たないので rels を省略する。
    if (chartCount > 0 || drawingImages.length > 0) {
      drawingParts.push({
        name: `xl/drawings/_rels/drawing${n}.xml.rels`,
        data: Buffer.from(drawingRelsXml(chartCount, drawingImages), 'utf8'),
      });
    }
  }

  // xl/media/imageN.<ext> は元のバイト列をそのまま格納する。
  const mediaParts: ZipFile[] = [];
  for (const entries of imagesBySheet.values()) {
    for (const entry of entries) {
      mediaParts.push({
        name: `xl/media/image${entry.mediaIndex}.${entry.image.extension}`,
        data: Buffer.from(entry.image.data),
      });
    }
  }

  const pivotParts: ZipFile[] = [];
  pivots.forEach((def, i) => {
    const n = i + 1;
    const sheetName = names[0] ?? 'Sheet1';
    pivotParts.push({
      name: `xl/pivotTables/pivotTable${n}.xml`,
      data: Buffer.from(pivotTableXml(def, n), 'utf8'),
    });
    pivotParts.push({
      name: `xl/pivotCache/pivotCacheDefinition${n}.xml`,
      data: Buffer.from(pivotCacheDefinitionXml(def, sheetName), 'utf8'),
    });
    pivotParts.push({
      name: `xl/pivotCache/pivotCacheRecords${n}.xml`,
      data: Buffer.from(pivotCacheRecordsXml(), 'utf8'),
    });
  });

  const tableParts: ZipFile[] = tables.map((def, i) => ({
    name: `xl/tables/table${i + 1}.xml`,
    data: Buffer.from(tableXml(def, i + 1), 'utf8'),
  }));

  // VBA プロジェクトがあれば .xlsm として書き出す。
  const vbaProject = workbook.vbaProject;
  const vbaParts: ZipFile[] =
    vbaProject === undefined ? [] : [{ name: 'xl/vbaProject.bin', data: vbaProject }];

  const documentPropertyParts: ZipFile[] = hasDocumentProperties
    ? [
        {
          name: 'docProps/core.xml',
          data: Buffer.from(corePropsXml(documentProperties), 'utf8'),
        },
        {
          name: 'docProps/app.xml',
          data: Buffer.from(appPropsXml(documentProperties), 'utf8'),
        },
      ]
    : [];

  const themeParts: ZipFile[] =
    theme === undefined ? [] : [{ name: 'xl/theme/theme1.xml', data: Buffer.from(theme, 'utf8') }];

  const files: ZipFile[] = [
    {
      name: '[Content_Types].xml',
      data: Buffer.from(
        contentTypesXml(
          sheets.length,
          hasCharts ? charts.length : 0,
          pivots.length,
          tables.length,
          drawingBySheet.size,
          imageExtensions,
          vbaProject !== undefined,
          commentSheetIndices,
          hasDocumentProperties,
          theme !== undefined,
        ),
        'utf8',
      ),
    },
    { name: '_rels/.rels', data: Buffer.from(rootRelsXml(hasDocumentProperties), 'utf8') },
    { name: 'xl/workbook.xml', data: Buffer.from(workbookXml(workbook), 'utf8') },
    {
      name: 'xl/_rels/workbook.xml.rels',
      data: Buffer.from(
        workbookRelsXml(sheets.length, pivots.length, vbaProject !== undefined, theme !== undefined),
        'utf8',
      ),
    },
    ...sheets,
    ...sheetRels,
    ...commentParts,
    ...vmlParts,
    ...chartParts,
    ...drawingParts,
    ...mediaParts,
    ...pivotParts,
    ...tableParts,
    ...vbaParts,
    ...documentPropertyParts,
    ...themeParts,
    { name: 'xl/sharedStrings.xml', data: Buffer.from(sharedStringsXml(shared), 'utf8') },
    { name: 'xl/styles.xml', data: Buffer.from(stylesXml(styles), 'utf8') },
  ];

  return buildZip(files);
}

/** Workbook を .xlsx としてファイルに保存する。 */
export function writeXlsx(workbook: Workbook, path: string): void {
  const data = writeXlsxBuffer(workbook);
  const dir = dirname(path);
  if (dir !== '' && dir !== '.') mkdirSync(dir, { recursive: true });
  writeFileSync(path, data);
}

// ---------------------------------------------------------------------------
// コメント用 VML
// ---------------------------------------------------------------------------

/**
 * コメント用の VML drawing。
 * Excel はコメントを表示するために legacyDrawing (VML) を要求する。
 */
function renderCommentsVml(comments: CellComment[]): string {
  const shapes = comments
    .map((c, i) => {
      const { col, row } = parseRef(c.ref);
      return `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:10pt;width:100pt;height:60pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">
<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>
<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>
<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${col + 1}, 15, ${row}, 2, ${col + 3}, 54, ${row + 4}, 14</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData>
</v:shape>`;
    })
    .join('\n');

  return `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">
<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>
<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">
<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/>
</v:shapetype>
${shapes}
</xml>`;
}
