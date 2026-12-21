/**
 * 公開 API。
 *
 *   import { recalc } from 'xlcompat';
 *   recalc('=SUM(A1:A3)*2', sheet)
 */
import { evaluate, WorkbookEvaluator } from './evaluator.js';
import { parseFormula } from './parser.js';
import { Sheet } from './sheet.js';
import { MATH_FUNCTIONS } from './functions/math.js';
import { LOGIC_FUNCTIONS } from './functions/logic.js';
import { TEXT_FUNCTIONS } from './functions/text.js';
import { LOOKUP_FUNCTIONS } from './functions/lookup.js';
import { DATE_FUNCTIONS } from './functions/date.js';
import { CRITERIA_FUNCTIONS } from './functions/criteria.js';
import { STATS_FUNCTIONS } from './functions/stats.js';
import { LOOKUP2_FUNCTIONS } from './functions/lookup2.js';
import { DATE2_FUNCTIONS } from './functions/date2.js';
import { ARRAY_FUNCTIONS } from './functions/array.js';
import { TEXT2_FUNCTIONS } from './functions/text2.js';
import { FINANCIAL_FUNCTIONS } from './functions/financial.js';
import { MATH2_FUNCTIONS } from './functions/math2.js';
import { ENG_FUNCTIONS } from './functions/eng.js';
import { DIST_FUNCTIONS } from './functions/dist.js';
import { STATS2_FUNCTIONS } from './functions/stats2.js';
import { MATRIX_FUNCTIONS } from './functions/matrix.js';
import { TEXT3_FUNCTIONS } from './functions/text3.js';
import { DIST2_FUNCTIONS } from './functions/dist2.js';
import { FINANCIAL2_FUNCTIONS } from './functions/financial2.js';
import { DATE3_FUNCTIONS } from './functions/date3.js';
import { REF_FUNCTIONS } from './functions/ref.js';
import { MATH3_FUNCTIONS } from './functions/math3.js';
import { ENG2_FUNCTIONS } from './functions/eng2.js';
import { STATS3_FUNCTIONS } from './functions/stats3.js';
import { GROUPBY_FUNCTIONS } from './functions/groupby.js';
import { STATS4_FUNCTIONS } from './functions/stats4.js';
import { TEXT4_FUNCTIONS } from './functions/text4.js';
import { FORECAST_FUNCTIONS } from './functions/forecast.js';
import { ENG3_FUNCTIONS } from './functions/eng3.js';
import { TRIG_FUNCTIONS } from './functions/trig.js';
import { STATS5_FUNCTIONS } from './functions/stats5.js';
import { DATE4_FUNCTIONS } from './functions/date4.js';
import { FINANCIAL3_FUNCTIONS } from './functions/financial3.js';
export const FUNCTIONS = new Map([
    ...Object.entries(MATH_FUNCTIONS),
    ...Object.entries(LOGIC_FUNCTIONS),
    ...Object.entries(TEXT_FUNCTIONS),
    ...Object.entries(LOOKUP_FUNCTIONS),
    ...Object.entries(DATE_FUNCTIONS),
    ...Object.entries(CRITERIA_FUNCTIONS),
    ...Object.entries(STATS_FUNCTIONS),
    ...Object.entries(LOOKUP2_FUNCTIONS),
    ...Object.entries(DATE2_FUNCTIONS),
    ...Object.entries(ARRAY_FUNCTIONS),
    ...Object.entries(TEXT2_FUNCTIONS),
    ...Object.entries(FINANCIAL_FUNCTIONS),
    ...Object.entries(MATH2_FUNCTIONS),
    ...Object.entries(ENG_FUNCTIONS),
    ...Object.entries(DIST_FUNCTIONS),
    ...Object.entries(STATS2_FUNCTIONS),
    ...Object.entries(MATRIX_FUNCTIONS),
    ...Object.entries(TEXT3_FUNCTIONS),
    ...Object.entries(DIST2_FUNCTIONS),
    ...Object.entries(FINANCIAL2_FUNCTIONS),
    ...Object.entries(DATE3_FUNCTIONS),
    ...Object.entries(REF_FUNCTIONS),
    ...Object.entries(MATH3_FUNCTIONS),
    ...Object.entries(ENG2_FUNCTIONS),
    ...Object.entries(STATS3_FUNCTIONS),
    ...Object.entries(GROUPBY_FUNCTIONS),
    ...Object.entries(STATS4_FUNCTIONS),
    ...Object.entries(TEXT4_FUNCTIONS),
    ...Object.entries(FORECAST_FUNCTIONS),
    ...Object.entries(ENG3_FUNCTIONS),
    ...Object.entries(TRIG_FUNCTIONS),
    ...Object.entries(STATS5_FUNCTIONS),
    ...Object.entries(DATE4_FUNCTIONS),
    ...Object.entries(FINANCIAL3_FUNCTIONS),
]);
/**
 * 数式を評価して値を返す。
 * sheet に値が入っていれば参照解決できる。
 */
export function recalc(formula, sheet = new Sheet(), functions = FUNCTIONS, workbook) {
    const node = parseFormula(formula);
    const ctx = { sheet, functions, workbook };
    const v = evaluate(node, ctx);
    return Array.isArray(v) ? (v[0]?.[0] ?? null) : v;
}
/** ワークブック全体を再計算する。 */
export function recalcWorkbook(workbook, functions = FUNCTIONS) {
    return new WorkbookEvaluator(workbook, functions).recalcAll();
}
/**
 * 数式を評価して生の結果を返す (範囲・配列を保持する)。
 * recalc は左上の値だけを返す点に注意。
 */
export function recalcArray(formula, sheet = new Sheet(), functions = FUNCTIONS, workbook) {
    const node = parseFormula(formula);
    const ctx = { sheet, functions, workbook };
    return evaluate(node, ctx);
}
export { Sheet } from './sheet.js';
export { Workbook } from './workbook.js';
export { ERR, isError } from './value.js';
export { isValidTableName, resolveTableSelection } from './table.js';
export { parseFormula } from './parser.js';
export { serializeFormula } from './serialize.js';
export { tokenize } from './tokenizer.js';
export { evaluate, WorkbookEvaluator } from './evaluator.js';
export { readXlsx, readXlsxBuffer } from './xlsx.js';
export { writeXlsx, writeXlsxBuffer } from './xlsx-writer.js';
export { writeXls, writeXlsBuffer } from './xls-writer.js';
export { readXls, readXlsBuffer } from './xls-reader.js';
export { encodePtgs } from './xls-ptg.js';
export { writeXlsb, writeXlsbBuffer } from './xlsb-writer.js';
export { encryptXlsx, decryptXlsx, isEncrypted } from './encryption.js';
export { signXlsx, verifyXlsxSignature } from './signature.js';
export { XlsxStreamWriter } from './xlsx-stream-writer.js';
export { parseCsv, toCsv, sheetFromCsv, sheetToCsv } from './csv.js';
export { formatValue } from './format.js';
export { whatIf, whatIf2D } from './whatif.js';
export { toMhtml } from './export3.js';
export { readXlsxAsync, writeXlsxAsync, readXlsxStreamAsync, readCsvAsync, writeCsvAsync, } from './async.js';
export { setLocale, getLocale } from './locale.js';
export { toHtml, toJson, escapeHtml } from './export.js';
export { toMarkdown, toTsv, toSpreadsheetML } from './export2.js';
export { sheetToPdf } from './pdf-export.js';
export { sheetToPdfJa } from './pdf-export-ja.js';
export { sheetToXps } from './xps-export.js';
export { parseStyles, cellStyleId } from './styles.js';
export { readStyledXlsx, readStyles } from './styled.js';
export { readOds, readOdsBuffer } from './ods.js';
export { writeOds, writeOdsBuffer, excelFormulaToOdf } from './ods-writer.js';
export { readXlsxStream } from './xlsx-stream.js';
export { parseConditionalFormats, parseDataValidations, parseSheetProtection } from './extras.js';
export { renderCommentsXml, renderHyperlinksXml, renderHyperlinksRels, renderConditionalFormattingXml, renderDataValidationsXml, renderSheetProtectionXml } from './sheet-extras-writer.js';
export { extractRefs, buildDependencyGraph, findCircularReferences } from './deps.js';
export { planRecalc, dirtyCells } from './recalc-order.js';
export { readXlsb, readXlsbBuffer } from './xlsb.js';
export { computePivot, parsePivotTable } from './pivot.js';
export { parseChart, renderChart, seriesFromRange } from './chart.js';
export { XlError } from './value.js';
