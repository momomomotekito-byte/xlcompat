/**
 * What-If 分析 (データ テーブル)。
 *
 * 入力セルを 1 つずつ変えながら数式セルを再計算して結果を返す。
 * Excel の [データ] > [What-If 分析] > [データ テーブル] の 1 変数版に相当する。
 */
import { WorkbookEvaluator } from './evaluator.js';
/**
 * formulaCell を inputCell の各値で評価した結果を返す。
 * 入力セルは最後の値が残る。
 */
export function whatIf(workbook, formulaCell, inputCell, values, functions) {
    const inputSheet = workbook.getSheet(inputCell.sheet);
    if (!inputSheet)
        return [];
    const out = [];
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
export function whatIf2D(workbook, formulaCell, rowInput, rowValues, colInput, colValues, functions) {
    const out = [];
    const rowSheet = workbook.getSheet(rowInput.sheet);
    const colSheet = workbook.getSheet(colInput.sheet);
    if (!rowSheet || !colSheet)
        return [];
    for (const rv of rowValues) {
        const row = [];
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
