/**
 * 公開 API。
 *
 *   import { recalc } from 'xlcompat';
 *   recalc('=SUM(A1:A3)*2', sheet)
 */

import { evaluate, WorkbookEvaluator, type FunctionImpl, type EvalContext, type ArgValue } from './evaluator.ts';
import { parseFormula } from './parser.ts';
import { Sheet } from './sheet.ts';
import { Workbook } from './workbook.ts';
import { MATH_FUNCTIONS } from './functions/math.ts';
import { LOGIC_FUNCTIONS } from './functions/logic.ts';
import { TEXT_FUNCTIONS } from './functions/text.ts';
import { LOOKUP_FUNCTIONS } from './functions/lookup.ts';
import { DATE_FUNCTIONS } from './functions/date.ts';
import { CRITERIA_FUNCTIONS } from './functions/criteria.ts';
import { STATS_FUNCTIONS } from './functions/stats.ts';
import { LOOKUP2_FUNCTIONS } from './functions/lookup2.ts';
import { DATE2_FUNCTIONS } from './functions/date2.ts';
import { ARRAY_FUNCTIONS } from './functions/array.ts';
import { TEXT2_FUNCTIONS } from './functions/text2.ts';
import { FINANCIAL_FUNCTIONS } from './functions/financial.ts';
import { MATH2_FUNCTIONS } from './functions/math2.ts';
import { ENG_FUNCTIONS } from './functions/eng.ts';
import { DIST_FUNCTIONS } from './functions/dist.ts';
import { STATS2_FUNCTIONS } from './functions/stats2.ts';
import { MATRIX_FUNCTIONS } from './functions/matrix.ts';
import { TEXT3_FUNCTIONS } from './functions/text3.ts';
import { DIST2_FUNCTIONS } from './functions/dist2.ts';
import { FINANCIAL2_FUNCTIONS } from './functions/financial2.ts';
import { DATE3_FUNCTIONS } from './functions/date3.ts';
import { REF_FUNCTIONS } from './functions/ref.ts';
import { MATH3_FUNCTIONS } from './functions/math3.ts';
import { ENG2_FUNCTIONS } from './functions/eng2.ts';
import { STATS3_FUNCTIONS } from './functions/stats3.ts';
import { GROUPBY_FUNCTIONS } from './functions/groupby.ts';
import { STATS4_FUNCTIONS } from './functions/stats4.ts';
import { TEXT4_FUNCTIONS } from './functions/text4.ts';
import { FORECAST_FUNCTIONS } from './functions/forecast.ts';
import { ENG3_FUNCTIONS } from './functions/eng3.ts';
import { TRIG_FUNCTIONS } from './functions/trig.ts';
import { STATS5_FUNCTIONS } from './functions/stats5.ts';
import { DATE4_FUNCTIONS } from './functions/date4.ts';
import { FINANCIAL3_FUNCTIONS } from './functions/financial3.ts';
import type { ExcelValue } from './value.ts';

export const FUNCTIONS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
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
export function recalc(
  formula: string,
  sheet: Sheet = new Sheet(),
  functions: ReadonlyMap<string, FunctionImpl> = FUNCTIONS,
  workbook?: Workbook,
): ExcelValue {
  const node = parseFormula(formula);
  const ctx: EvalContext = { sheet, functions, workbook };
  const v = evaluate(node, ctx);
  return Array.isArray(v) ? (v[0]?.[0] ?? null) : v;
}

/** ワークブック全体を再計算する。 */
export function recalcWorkbook(workbook: Workbook, functions: ReadonlyMap<string, FunctionImpl> = FUNCTIONS): { errors: number } {
  return new WorkbookEvaluator(workbook, functions).recalcAll();
}

/**
 * 数式を評価して生の結果を返す (範囲・配列を保持する)。
 * recalc は左上の値だけを返す点に注意。
 */
export function recalcArray(
  formula: string,
  sheet: Sheet = new Sheet(),
  functions: ReadonlyMap<string, FunctionImpl> = FUNCTIONS,
  workbook?: Workbook,
): ArgValue {
  const node = parseFormula(formula);
  const ctx: EvalContext = { sheet, functions, workbook };
  return evaluate(node, ctx);
}

export { Sheet } from './sheet.ts';
export { Workbook } from './workbook.ts';
export type { DocumentProperties } from './workbook.ts';
export type { FunctionImpl, ArgValue, ArgMeta, EvalContext } from './evaluator.ts';
export { ERR, isError } from './value.ts';
export { isValidTableName, resolveTableSelection } from './table.ts';
export type { TableDefinition } from './table.ts';
export { parseFormula } from './parser.ts';
export { serializeFormula } from './serialize.ts';
export { tokenize } from './tokenizer.ts';
export { evaluate, WorkbookEvaluator } from './evaluator.ts';
export { readXlsx, readXlsxBuffer } from './xlsx.ts';
export type { XlsxWorkbook } from './xlsx.ts';
export { writeXlsx, writeXlsxBuffer } from './xlsx-writer.ts';
export { writeXls, writeXlsBuffer } from './xls-writer.ts';
export { readXls, readXlsBuffer } from './xls-reader.ts';
export { encodePtgs } from './xls-ptg.ts';
export { writeXlsb, writeXlsbBuffer } from './xlsb-writer.ts';
export { encryptXlsx, decryptXlsx, isEncrypted } from './encryption.ts';
export { signXlsx, verifyXlsxSignature } from './signature.ts';
export { XlsxStreamWriter } from './xlsx-stream-writer.ts';
export { parseCsv, toCsv, sheetFromCsv, sheetToCsv } from './csv.ts';
export { formatValue } from './format.ts';
export { whatIf, whatIf2D } from './whatif.ts';
export type { CellAddress } from './whatif.ts';
export { toMhtml } from './export3.ts';
export {
  readXlsxAsync,
  writeXlsxAsync,
  readXlsxStreamAsync,
  readCsvAsync,
  writeCsvAsync,
} from './async.ts';
export { setLocale, getLocale } from './locale.ts';
export type { Locale } from './locale.ts';
export { toHtml, toJson, escapeHtml } from './export.ts';
export { toMarkdown, toTsv, toSpreadsheetML } from './export2.ts';
export { sheetToPdf } from './pdf-export.ts';
export { sheetToPdfJa } from './pdf-export-ja.ts';
export { sheetToXps } from './xps-export.ts';
export { parseStyles, cellStyleId } from './styles.ts';
export type { CellStyle } from './styles.ts';
export { readStyledXlsx, readStyles } from './styled.ts';
export type { StyledWorkbook } from './styled.ts';
export { readOds, readOdsBuffer } from './ods.ts';
export type { OdsWorkbook } from './ods.ts';
export { writeOds, writeOdsBuffer, excelFormulaToOdf } from './ods-writer.ts';
export { readXlsxStream } from './xlsx-stream.ts';
export type { StreamCell } from './xlsx-stream.ts';
export { parseConditionalFormats, parseDataValidations, parseSheetProtection } from './extras.ts';
export type { ConditionalFormat, DataValidation, SheetProtection } from './extras.ts';
export { renderCommentsXml, renderHyperlinksXml, renderHyperlinksRels, renderConditionalFormattingXml, renderDataValidationsXml, renderSheetProtectionXml } from './sheet-extras-writer.ts';
export type { CellComment, Hyperlink, ConditionalFormatRule, DataValidationDef, ProtectionDef } from './sheet-extras-writer.ts';
export { extractRefs, buildDependencyGraph, findCircularReferences } from './deps.ts';
export type { CellRef, RefKind, ExtractedRef, FormulaRefs, DependencyGraph } from './deps.ts';
export { planRecalc, dirtyCells } from './recalc-order.ts';
export type { RecalcPlan } from './recalc-order.ts';
export { readXlsb, readXlsbBuffer } from './xlsb.ts';
export { computePivot, parsePivotTable } from './pivot.ts';
export type { PivotDefinition, PivotField, PivotResult } from './pivot.ts';
export { parseChart, renderChart, seriesFromRange } from './chart.ts';
export type { ChartDefinition, ChartSeries, ChartType } from './chart.ts';
export { XlError } from './value.ts';
export type { ExcelValue } from './value.ts';
export type { Node } from './parser.ts';
