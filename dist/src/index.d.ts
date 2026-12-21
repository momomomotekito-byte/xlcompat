/**
 * 公開 API。
 *
 *   import { recalc } from 'xlcompat';
 *   recalc('=SUM(A1:A3)*2', sheet)
 */
import { type FunctionImpl, type ArgValue } from './evaluator.ts';
import { Sheet } from './sheet.ts';
import { Workbook } from './workbook.ts';
import type { ExcelValue } from './value.ts';
export declare const FUNCTIONS: ReadonlyMap<string, FunctionImpl>;
/**
 * 数式を評価して値を返す。
 * sheet に値が入っていれば参照解決できる。
 */
export declare function recalc(formula: string, sheet?: Sheet, functions?: ReadonlyMap<string, FunctionImpl>, workbook?: Workbook): ExcelValue;
/** ワークブック全体を再計算する。 */
export declare function recalcWorkbook(workbook: Workbook, functions?: ReadonlyMap<string, FunctionImpl>): {
    errors: number;
};
/**
 * 数式を評価して生の結果を返す (範囲・配列を保持する)。
 * recalc は左上の値だけを返す点に注意。
 */
export declare function recalcArray(formula: string, sheet?: Sheet, functions?: ReadonlyMap<string, FunctionImpl>, workbook?: Workbook): ArgValue;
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
export { readXlsxAsync, writeXlsxAsync, readXlsxStreamAsync, readCsvAsync, writeCsvAsync, } from './async.ts';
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
