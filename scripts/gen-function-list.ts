/**
 * README 用の関数一覧を生成する。
 *   node scripts/gen-function-list.ts
 */
import { FUNCTIONS } from '../src/index.ts';

const names = [...FUNCTIONS.keys()].sort();
const lines: string[] = [];
for (let i = 0; i < names.length; i += 8) {
  lines.push(names.slice(i, i + 8).map((n) => '`' + n + '`').join(' '));
}
console.log(lines.join('\n'));
console.error(`count: ${names.length}`);
