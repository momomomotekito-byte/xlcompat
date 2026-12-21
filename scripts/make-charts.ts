/**
 * 各グラフ種類の xlsx を作る (Excel でのオープン検証用)。
 */
import { Workbook, writeXlsx } from '../src/index.ts';
import type { ChartType } from '../src/index.ts';

const types: ChartType[] = ['column', 'bar', 'line', 'pie', 'scatter', 'area'];
for (const t of types) {
  const wb = new Workbook();
  const s = wb.addSheet('Data');
  s.set('A1', 1);
  s.set('A2', 2);
  s.set('A3', 3);
  s.set('B1', 10);
  s.set('B2', 20);
  s.set('B3', 30);
  wb.addChart({
    type: t,
    title: `My ${t}`,
    series: [{ nameRef: null, categoryRef: 'Data!$A$1:$A$3', valueRef: 'Data!$B$1:$B$3' }],
  });
  writeXlsx(wb, `oracle/chart-${t}.xlsx`);
  console.log(`wrote oracle/chart-${t}.xlsx`);
}
