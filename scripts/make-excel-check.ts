/**
 * xlsx ライターの出力を Excel で開いて検証するための入力ファイルを作る。
 *
 *   node scripts/make-excel-check.ts
 */
import { Workbook, writeXlsx } from '../src/index.ts';

const wb = new Workbook();
const s = wb.addSheet('Check');

s.set('A1', 10);
s.set('A2', 20);
s.setFormula('A3', '=SUM(A1:A2)');
s.set('B1', 'hello');
s.set('B2', '日本語');
s.setFormula('B3', '=A3*2');
s.setFormat('A1', '#,##0.00');
s.addComment({ ref: 'A1', author: 'me', text: 'note' });
s.addHyperlink({ ref: 'C1', target: 'https://example.com' });

// 2 枚目のシートとシート間参照
const s2 = wb.addSheet('Data');
s2.set('A1', 123);
s.setFormula('C2', '=Data!A1+1');

writeXlsx(wb, 'oracle/roundtrip.xlsx');
console.log('wrote oracle/roundtrip.xlsx');
