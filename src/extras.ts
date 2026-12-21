/**
 * シートの付加情報 (条件付き書式・データ検証・保護) の読み取り。
 *
 * worksheet XML の断片を parseXml で読み、必要な要素だけを取り出す。
 * 外部依存なし。
 */

import { parseXml } from './xlsx.ts';
import type { XmlElement } from './xlsx.ts';

// ---------------------------------------------------------------------------
// 公開型
// ---------------------------------------------------------------------------

export interface ConditionalFormat {
  sqref: string;
  type: string;
  operator: string | null;
  formulas: string[];
  priority: number;
  dxfId: number | null;
}

export interface DataValidation {
  sqref: string;
  type: string;
  operator: string | null;
  formula1: string | null;
  formula2: string | null;
  allowBlank: boolean;
  error: string | null;
  prompt: string | null;
}

export interface SheetProtection {
  protected: boolean;
  passwordHash: string | null;
  sheet: boolean;
}

// ---------------------------------------------------------------------------
// XML ヘルパ
// ---------------------------------------------------------------------------

function childElements(el: XmlElement, name?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c !== 'string' && (name === undefined || c.name === name)) out.push(c);
  }
  return out;
}

/** 子孫要素をドキュメント順にすべて集める。 */
function collectElements(el: XmlElement, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const c of el.children) {
    if (typeof c === 'string') continue;
    if (c.name === name) out.push(c);
    out.push(...collectElements(c, name));
  }
  return out;
}

function textContent(el: XmlElement): string {
  let out = '';
  for (const c of el.children) out += typeof c === 'string' ? c : textContent(c);
  return out;
}

/** "1" / "true" を真として解釈する (OOXML のブール表現)。 */
function attrBool(value: string | undefined): boolean {
  return value === '1' || value === 'true';
}

function attrInt(value: string | undefined): number | null {
  if (value === undefined || value === '') return null;
  const n = Number(value);
  return Number.isFinite(n) ? n : null;
}

/** 要素直下の指定名テキストを、空白を除いて返す。無ければ null。 */
function childText(el: XmlElement, name: string): string | null {
  const child = childElements(el, name)[0];
  if (!child) return null;
  return textContent(child).trim();
}

// ---------------------------------------------------------------------------
// 条件付き書式
// ---------------------------------------------------------------------------

export function parseConditionalFormats(sheetXml: string): ConditionalFormat[] {
  const root = parseXml(sheetXml);
  const out: ConditionalFormat[] = [];

  for (const cf of collectElements(root, 'conditionalFormatting')) {
    const sqref = cf.attrs.sqref ?? '';
    for (const rule of childElements(cf, 'cfRule')) {
      out.push({
        sqref,
        type: rule.attrs.type ?? '',
        operator: rule.attrs.operator ?? null,
        formulas: childElements(rule, 'formula').map((f) => textContent(f).trim()),
        priority: attrInt(rule.attrs.priority) ?? 0,
        dxfId: attrInt(rule.attrs.dxfId),
      });
    }
  }
  return out;
}

// ---------------------------------------------------------------------------
// データ検証
// ---------------------------------------------------------------------------

export function parseDataValidations(sheetXml: string): DataValidation[] {
  const root = parseXml(sheetXml);
  const out: DataValidation[] = [];

  for (const dv of collectElements(root, 'dataValidation')) {
    out.push({
      sqref: dv.attrs.sqref ?? '',
      type: dv.attrs.type ?? '',
      operator: dv.attrs.operator ?? null,
      formula1: childText(dv, 'formula1'),
      formula2: childText(dv, 'formula2'),
      allowBlank: attrBool(dv.attrs.allowBlank),
      error: dv.attrs.error ?? null,
      prompt: dv.attrs.prompt ?? null,
    });
  }
  return out;
}

// ---------------------------------------------------------------------------
// シート保護
// ---------------------------------------------------------------------------

export function parseSheetProtection(sheetXml: string): SheetProtection {
  const root = parseXml(sheetXml);
  const el = collectElements(root, 'sheetProtection')[0];
  if (!el) return { protected: false, passwordHash: null, sheet: false };
  return {
    protected: true,
    passwordHash: el.attrs.password ?? null,
    sheet: attrBool(el.attrs.sheet),
  };
}
