/**
 * What-If 分析 (データ テーブル)。
 *
 * 入力セルを 1 つずつ変えながら数式セルを再計算して結果を返す。
 * Excel の [データ] > [What-If 分析] > [データ テーブル] の 1 変数版に相当する。
 */

import { WorkbookEvaluator } from './evaluator.ts';
import type { FunctionImpl } from './evaluator.ts';
import type { Workbook } from './workbook.ts';
import type { ExcelValue } from './value.ts';

export interface CellAddress {
  sheet: string;
  ref: string;
}

/**
 * formulaCell を inputCell の各値で評価した結果を返す。
 * 入力セルは最後の値が残る。
 */
export function whatIf(
  workbook: Workbook,
  formulaCell: CellAddress,
  inputCell: CellAddress,
  values: ExcelValue[],
  functions: ReadonlyMap<string, FunctionImpl>,
): ExcelValue[] {
  const inputSheet = workbook.getSheet(inputCell.sheet);
  if (!inputSheet) return [];

  const out: ExcelValue[] = [];
  for (const v of values) {
    inputSheet.set(inputCell.ref, v);
    // 入力が変わったので評価器のキャッシュを作り直す
    const evaluator = new WorkbookEvaluator(workbook, functions);
    out.push(evaluator.getValue(formulaCell.sheet, formulaCell.ref));
  }
  return out;
}

/**
 * 2 変数データ テーブル。
 * 行の値 (rowInput) と列の値 (colInput) の全組み合わせで formulaCell を評価する。
 */
export function whatIf2D(
  workbook: Workbook,
  formulaCell: CellAddress,
  rowInput: CellAddress,
  rowValues: ExcelValue[],
  colInput: CellAddress,
  colValues: ExcelValue[],
  functions: ReadonlyMap<string, FunctionImpl>,
): ExcelValue[][] {
  const out: ExcelValue[][] = [];
  const rowSheet = workbook.getSheet(rowInput.sheet);
  const colSheet = workbook.getSheet(colInput.sheet);
  if (!rowSheet || !colSheet) return [];

  for (const rv of rowValues) {
    const row: ExcelValue[] = [];
    rowSheet.set(rowInput.ref, rv);
    for (const cv of colValues) {
      colSheet.set(colInput.ref, cv);
      const evaluator = new WorkbookEvaluator(workbook, functions);
      row.push(evaluator.getValue(formulaCell.sheet, formulaCell.ref));
    }
    out.push(row);
  }
  return out;
}
