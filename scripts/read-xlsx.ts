/**
 * .xlsx を読み、セル値と数式を表示し、数式を自前エンジンで評価する。
 *
 *   node scripts/read-xlsx.ts oracle/sample.xlsx
 */

import { readXlsx } from '../src/xlsx.ts';
import { WorkbookEvaluator, FUNCTIONS } from '../src/index.ts';

const path = process.argv[2] ?? 'oracle/sample.xlsx';
const wb = readXlsx(path);

console.log(`sheets: ${wb.workbook.sheetNames().join(', ')}`);

for (const name of wb.workbook.sheetNames()) {
  const sheet = wb.workbook.getSheet(name)!;
  console.log(`\n== ${name} ==`);
  for (const [ref, formula] of sheet.formulaEntries()) {
    console.log(`${ref}: ${formula}`);
    console.log(`  cached : ${JSON.stringify(sheet.get(ref))}`);
    console.log(`  engine : ${JSON.stringify(new WorkbookEvaluator(wb.workbook, FUNCTIONS).getValue(name, ref))}`);
  }
}
