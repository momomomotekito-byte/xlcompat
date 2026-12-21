import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, FUNCTIONS } from '../src/index.ts';
import { whatIf, whatIf2D } from '../src/whatif.ts';

function makeBook(): Workbook {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 10); // 入力
  s.setFormula('B1', '=A1*2'); // 結果
  s.set('A2', 1); // 入力2
  s.setFormula('B2', '=A1*A2');
  return wb;
}

test('whatIf: 1 変数テーブル', () => {
  const wb = makeBook();
  const out = whatIf(wb, { sheet: 'S', ref: 'B1' }, { sheet: 'S', ref: 'A1' }, [1, 2, 3], FUNCTIONS);
  assert.deepEqual(out, [2, 4, 6]);
});

test('whatIf: 最後の入力値が残る', () => {
  const wb = makeBook();
  whatIf(wb, { sheet: 'S', ref: 'B1' }, { sheet: 'S', ref: 'A1' }, [7, 8], FUNCTIONS);
  assert.equal(wb.getSheet('S')!.get('A1'), 8);
});

test('whatIf: 数式が入力に依存', () => {
  const wb = makeBook();
  const out = whatIf(wb, { sheet: 'S', ref: 'B2' }, { sheet: 'S', ref: 'A2' }, [1, 2, 3], FUNCTIONS);
  assert.deepEqual(out, [10, 20, 30]);
});

test('whatIf2D: 2 変数テーブル', () => {
  const wb = makeBook();
  const out = whatIf2D(
    wb,
    { sheet: 'S', ref: 'B2' },
    { sheet: 'S', ref: 'A1' },
    [1, 2],
    { sheet: 'S', ref: 'A2' },
    [10, 20],
    FUNCTIONS,
  );
  assert.deepEqual(out, [[10, 20], [20, 40]]);
});
