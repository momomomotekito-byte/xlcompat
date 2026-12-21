/**
 * シートの付加情報 (条件付き書式・データ検証・保護) の読み取り。
 *
 * worksheet XML の断片を parseXml で読み、必要な要素だけを取り出す。
 * 外部依存なし。
 */
import { parseXml } from './xlsx.js';
// ---------------------------------------------------------------------------
// XML ヘルパ
// ---------------------------------------------------------------------------
function childElements(el, name) {
    const out = [];
    for (const c of el.children) {
        if (typeof c !== 'string' && (name === undefined || c.name === name))
            out.push(c);
    }
    return out;
}
/** 子孫要素をドキュメント順にすべて集める。 */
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
function textContent(el) {
    let out = '';
    for (const c of el.children)
        out += typeof c === 'string' ? c : textContent(c);
    return out;
}
/** "1" / "true" を真として解釈する (OOXML のブール表現)。 */
function attrBool(value) {
    return value === '1' || value === 'true';
}
function attrInt(value) {
    if (value === undefined || value === '')
        return null;
    const n = Number(value);
    return Number.isFinite(n) ? n : null;
}
/** 要素直下の指定名テキストを、空白を除いて返す。無ければ null。 */
function childText(el, name) {
    const child = childElements(el, name)[0];
    if (!child)
        return null;
    return textContent(child).trim();
}
// ---------------------------------------------------------------------------
// 条件付き書式
// ---------------------------------------------------------------------------
export function parseConditionalFormats(sheetXml) {
    const root = parseXml(sheetXml);
    const out = [];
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
export function parseDataValidations(sheetXml) {
    const root = parseXml(sheetXml);
    const out = [];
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
export function parseSheetProtection(sheetXml) {
    const root = parseXml(sheetXml);
    const el = collectElements(root, 'sheetProtection')[0];
    if (!el)
        return { protected: false, passwordHash: null, sheet: false };
    return {
        protected: true,
        passwordHash: el.attrs.password ?? null,
        sheet: attrBool(el.attrs.sheet),
    };
}
