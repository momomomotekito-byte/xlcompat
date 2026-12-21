/**
 * Excel 本体で開くエンドツーエンド検証用のファイル群を生成する。
 *
 *   node scripts/make-e2e.ts
 */
import { writeFileSync } from 'node:fs';
import {
  Workbook,
  writeXlsx,
  writeXlsxBuffer,
  encryptXlsx,
} from '../src/index.ts';

// 1x1 の透明 PNG
const PNG = Buffer.from([
  137, 80, 78, 71, 13, 10, 26, 10,
  0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 31, 21, 196, 137,
  0, 0, 0, 13, 73, 68, 65, 84, 120, 156, 99, 248, 207, 192, 240, 31, 0, 5, 5, 2, 0, 111, 168, 68, 64,
  0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
]);

// 1. 値・スタイル・数式
{
  const wb = new Workbook();
  const s = wb.addSheet('Values');
  s.set('A1', 1234.5);
  s.setFormat('A1', '#,##0.00');
  s.set('B1', '日本語');
  s.set('C1', true);
  s.setFormula('A2', '=A1*2');
  writeXlsx(wb, 'oracle/e2e-values.xlsx');
}

// 2. コメント・リンク・条件付き書式・データ検証・保護
{
  const wb = new Workbook();
  const s = wb.addSheet('Extras');
  s.set('A1', 1);
  s.addComment({ ref: 'A1', author: 'me', text: 'hello' });
  s.addHyperlink({ ref: 'B1', target: 'https://example.com' });
  s.addConditionalFormat({ sqref: 'A1:A3', type: 'cellIs', operator: 'greaterThan', formulas: ['0'], priority: 1 });
  s.addDataValidation({ sqref: 'A1:A3', type: 'list', formula1: '"a,b,c"' });
  s.setProtection({ sheet: true });
  writeXlsx(wb, 'oracle/e2e-extras.xlsx');
}

// 3. テーブル
{
  const wb = new Workbook();
  const s = wb.addSheet('T');
  s.set('A1', 'Name');
  s.set('B1', 'Amount');
  s.set('A2', 'x');
  s.set('B2', 10);
  s.set('A3', 'y');
  s.set('B3', 20);
  wb.addTable({
    name: 'Table1',
    displayName: 'Table1',
    ref: 'A1:B3',
    headerRowCount: 1,
    totalsRowCount: 0,
    columns: ['Name', 'Amount'],
    sheet: 'T',
  });
  writeXlsx(wb, 'oracle/e2e-table.xlsx');
}

// 4. グラフ
{
  const wb = new Workbook();
  const s = wb.addSheet('C');
  s.set('A1', 1);
  s.set('A2', 2);
  s.set('A3', 3);
  wb.addChart({
    type: 'column',
    title: 'My Chart',
    series: [{ nameRef: null, categoryRef: 'C!$A$1:$A$3', valueRef: 'C!$A$1:$A$3' }],
  });
  writeXlsx(wb, 'oracle/e2e-chart.xlsx');
}

// 5. ピボット
{
  const wb = new Workbook();
  const s = wb.addSheet('P');
  s.set('A1', 'Region');
  s.set('B1', 'Amount');
  s.set('A2', 'east');
  s.set('B2', 10);
  s.set('A3', 'west');
  s.set('B3', 20);
  wb.addPivot({
    fields: [
      { sourceIndex: 0, name: 'Region', area: 'row' },
      { sourceIndex: 1, name: 'Amount', area: 'data', function: 'sum' },
    ],
  });
  writeXlsx(wb, 'oracle/e2e-pivot.xlsx');
}

// 6. 画像・図形
{
  const wb = new Workbook();
  wb.addSheet('S');
  wb.addImage({ data: PNG, extension: 'png', anchor: { fromCol: 1, fromRow: 1, toCol: 3, toRow: 3 } });
  wb.addShape({ text: 'Hello', anchor: { fromCol: 5, fromRow: 1, toCol: 8, toRow: 3 } });
  writeXlsx(wb, 'oracle/e2e-shapes.xlsx');
}

// 7. 暗号化 (Excel にパスワードで開いてもらう)
{
  const wb = new Workbook();
  wb.addSheet('E').set('A1', 42);
  writeFileSync('oracle/e2e-encrypted.xlsx', encryptXlsx(writeXlsxBuffer(wb), 'secret'));
}

console.log('generated oracle/e2e-*.xlsx');
