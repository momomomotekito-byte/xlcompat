/**
 * Excel で開けるかを段階的に検証するためのファイル群を作る。
 */
import { Workbook, writeXlsx } from '../src/index.ts';

interface Opts {
  formula?: boolean;
  comment?: boolean;
  link?: boolean;
  multi?: boolean;
  format?: boolean;
}

function make(name: string, opts: Opts): void {
  const wb = new Workbook();
  const s = wb.addSheet('Check');
  s.set('A1', 10);
  s.set('A2', 20);
  if (opts.format) s.setFormat('A1', '#,##0.00');
  if (opts.formula) s.setFormula('A3', '=SUM(A1:A2)');
  if (opts.comment) s.addComment({ ref: 'A1', author: 'me', text: 'note' });
  if (opts.link) s.addHyperlink({ ref: 'C1', target: 'https://example.com' });
  if (opts.multi) {
    const d = wb.addSheet('Data');
    d.set('A1', 123);
    s.setFormula('C2', '=Data!A1+1');
  }
  writeXlsx(wb, `oracle/${name}.xlsx`);
  console.log(`wrote oracle/${name}.xlsx`);
}

make('step1', { formula: true });
make('step2', { formula: true, comment: true });
make('step3', { formula: true, comment: true, link: true });
make('step4', { formula: true, comment: true, link: true, multi: true });
make('step5', { formula: true, comment: true, link: true, multi: true, format: true });
