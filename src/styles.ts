/**
 * xl/styles.xml のセルスタイルリーダー。
 *
 * - cellXfs の xf 順序をスタイル ID として扱う
 * - numFmtId はカスタム書式 (numFmts) を優先し、無ければ組み込み書式に解決する
 * - font / fill は ID で参照されるため、それぞれの配列を先に読む
 *
 * 外部依存なし (XML 解析は xlsx.ts の parseXml を利用)。
 */

import { parseXml } from './xlsx.ts';
import type { XmlElement } from './xlsx.ts';

export interface CellStyle {
  numFmtId: number;
  formatCode: string;
  fontId: number;
  fillId: number;
  borderId: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontSize: number;
  fontName: string;
  fontColor: string | null;
  fillColor: string | null;
  horizontal: string | null;
  vertical: string | null;
  wrapText: boolean;
  borderTop: string | null;
  borderBottom: string | null;
  borderLeft: string | null;
  borderRight: string | null;
}

/** Excel の組み込み表示形式 (numFmtId -> formatCode)。 */
const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)',
  38: '#,##0 ;[Red](#,##0)',
  39: '#,##0.00;(#,##0.00)',
  40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

/** 子要素のうち name に一致するものだけを取り出す。 */
function childElements(el: XmlElement, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c !== 'string' && c.name === name) out.push(c);
  }
  return out;
}

/** 最初の子要素 (name 指定) を取り出す。 */
function firstChild(el: XmlElement, name: string): XmlElement | undefined {
  for (const c of el.children) {
    if (typeof c !== 'string' && c.name === name) return c;
  }
  return undefined;
}

/** 数値属性を読む (不正値は fallback)。 */
function numberAttr(el: XmlElement | undefined, name: string, fallback: number): number {
  if (!el) return fallback;
  const raw = el.attrs[name];
  if (raw === undefined || raw === '') return fallback;
  const n = Number(raw);
  return Number.isFinite(n) ? n : fallback;
}

/** on/off 系の空要素 (<b/> など) が有効かどうか。val="0"/"false" は無効。 */
function toggle(el: XmlElement | undefined): boolean {
  if (!el) return false;
  const val = el.attrs.val;
  return val !== '0' && val !== 'false';
}

function readFont(font: XmlElement | undefined): {
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontSize: number;
  fontName: string;
  fontColor: string | null;
} {
  if (!font) {
    return { bold: false, italic: false, underline: false, fontSize: 11, fontName: 'Calibri', fontColor: null };
  }
  const sz = firstChild(font, 'sz');
  const name = firstChild(font, 'name');
  const color = firstChild(font, 'color');
  return {
    bold: toggle(firstChild(font, 'b')),
    italic: toggle(firstChild(font, 'i')),
    underline: firstChild(font, 'u') !== undefined,
    fontSize: numberAttr(sz, 'val', 11),
    fontName: name?.attrs.val ?? 'Calibri',
    fontColor: color?.attrs.rgb ?? null,
  };
}

/** 罫線の 1 辺を "style:RRGGBB" 形式で返す。 */
function readBorderSide(border: XmlElement | undefined, side: string): string | null {
  if (!border) return null;
  const el = firstChild(border, side);
  if (!el) return null;
  const style = el.attrs.style;
  if (style === undefined) return null;
  const rgb = firstChild(el, 'color')?.attrs.rgb;
  const hex = rgb === undefined ? '' : rgb.length === 8 ? rgb.slice(2) : rgb;
  return hex === '' ? style : `${style}:${hex}`;
}

function readFillColor(fill: XmlElement | undefined): string | null {
  if (!fill) return null;
  const pattern = firstChild(fill, 'patternFill');
  if (pattern) {
    const fg = firstChild(pattern, 'fgColor');
    if (fg?.attrs.rgb !== undefined) return fg.attrs.rgb;
    const bg = firstChild(pattern, 'bgColor');
    if (bg?.attrs.rgb !== undefined) return bg.attrs.rgb;
  }
  const gradient = firstChild(fill, 'gradientFill');
  if (gradient) {
    const stop = firstChild(gradient, 'stop');
    if (stop?.attrs.rgb !== undefined) return stop.attrs.rgb;
  }
  return null;
}

/**
 * xl/styles.xml を解析してセルスタイルを返す。
 *
 * @param stylesXml styles.xml の文字列全体
 * @returns `styles` は cellXfs の順序に対応する配列、`byId` はスタイル ID 引き当て関数
 */
export function parseStyles(stylesXml: string): {
  styles: CellStyle[];
  byId: (s: number) => CellStyle | undefined;
} {
  const root = parseXml(stylesXml);

  // カスタム表示形式
  const customFormats = new Map<number, string>();
  const numFmtsEl = firstChild(root, 'numFmts');
  if (numFmtsEl) {
    for (const nf of childElements(numFmtsEl, 'numFmt')) {
      const id = Number(nf.attrs.numFmtId);
      const code = nf.attrs.formatCode;
      if (Number.isInteger(id) && code !== undefined) customFormats.set(id, code);
    }
  }

  // フォント / 塗りつぶし (xf から ID で参照される)
  const fontsEl = firstChild(root, 'fonts');
  const fontEls = fontsEl ? childElements(fontsEl, 'font') : [];
  const fillsEl = firstChild(root, 'fills');
  const fillEls = fillsEl ? childElements(fillsEl, 'fill') : [];
  const bordersEl = firstChild(root, 'borders');
  const borderEls = bordersEl ? childElements(bordersEl, 'border') : [];

  const cellXfsEl = firstChild(root, 'cellXfs');
  const xfEls = cellXfsEl ? childElements(cellXfsEl, 'xf') : [];

  const styles: CellStyle[] = xfEls.map((xf) => {
    const numFmtId = numberAttr(xf, 'numFmtId', 0);
    const fontId = numberAttr(xf, 'fontId', 0);
    const fillId = numberAttr(xf, 'fillId', 0);
    const borderId = numberAttr(xf, 'borderId', 0);

    const formatCode = customFormats.get(numFmtId) ?? BUILTIN_FORMATS[numFmtId] ?? '';
    const font = readFont(fontEls[fontId]);
    const fillColor = readFillColor(fillEls[fillId]);
    const border = borderEls[borderId];
    const alignment = firstChild(xf, 'alignment');

    return {
      numFmtId,
      formatCode,
      fontId,
      fillId,
      borderId,
      bold: font.bold,
      italic: font.italic,
      underline: font.underline,
      fontSize: font.fontSize,
      fontName: font.fontName,
      fontColor: font.fontColor,
      fillColor,
      horizontal: alignment?.attrs.horizontal ?? null,
      vertical: alignment?.attrs.vertical ?? null,
      wrapText: alignment?.attrs.wrapText === '1' || alignment?.attrs.wrapText === 'true',
      borderTop: readBorderSide(border, 'top'),
      borderBottom: readBorderSide(border, 'bottom'),
      borderLeft: readBorderSide(border, 'left'),
      borderRight: readBorderSide(border, 'right'),
    };
  });

  return { styles, byId: (s: number) => styles[s] };
}

/**
 * <c> 要素の属性からスタイル ID (`s`) を取り出す。無ければ 0。
 */
export function cellStyleId(cellAttrs: Record<string, string>): number {
  const raw = cellAttrs.s;
  if (raw === undefined || raw === '') return 0;
  const n = Number(raw);
  return Number.isInteger(n) && n >= 0 ? n : 0;
}
