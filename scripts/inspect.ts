/**
 * オラクル結果から、指定された数式のケース (セル値つき) を表示する。
 *   node scripts/inspect.ts oracle/results.generated.json "MATCH(2.5"
 */
import { readFileSync } from 'node:fs';

interface OracleCase {
  formula: string;
  cells: Record<string, number | string> | null;
  value: number | string | boolean | null;
}

const path = process.argv[2] ?? 'oracle/results.generated.json';
const needles = process.argv.slice(3);
const data = JSON.parse(readFileSync(path, 'utf8').replace(/^\uFEFF/, '')) as OracleCase[];

for (const c of data) {
  if (needles.length === 0 || needles.some((n) => c.formula.includes(n))) {
    console.log(JSON.stringify({ formula: c.formula, cells: c.cells, value: c.value }));
  }
}
