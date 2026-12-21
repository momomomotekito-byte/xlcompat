import { test } from 'node:test';
import assert from 'node:assert/strict';

import { parseFormula } from '../src/parser.ts';
import { serializeFormula } from '../src/serialize.ts';
import { evaluate } from '../src/evaluator.ts';
import { FUNCTIONS, Sheet } from '../src/index.ts';

function ev(formula: string, sheet: Sheet = new Sheet()): unknown {
  return evaluate(parseFormula(formula), { sheet, functions: FUNCTIONS });
}

/** 数式文字列 -> AST -> 文字列 -> AST のラウンドトリップ (AST の一致で検証) */
function assertRoundTrip(formula: string): void {
  const first = parseFormula(formula);
  const serialized = serializeFormula(first);
  const second = parseFormula(serialized);
  assert.equal(
    JSON.stringify(second),
    JSON.stringify(first),
    `round-trip failed: ${formula} -> ${serialized}`,
  );
}

test('配列定数: パースで rows が行×列になる', () => {
  assert.deepEqual(parseFormula('={1,2;3,4}'), {
    kind: 'array',
    rows: [
      [
        { kind: 'number', value: 1 },
        { kind: 'number', value: 2 },
      ],
      [
        { kind: 'number', value: 3 },
        { kind: 'number', value: 4 },
      ],
    ],
  });
});

test('配列定数: 1 行・1 列・文字列/真偽値も扱える', () => {
  assert.deepEqual(ev('={1,2,3}'), [[1, 2, 3]]);
  assert.deepEqual(ev('={1;2;3}'), [[1], [2], [3]]);
  assert.deepEqual(ev('={"a",TRUE;FALSE,2}'), [['a', true], [false, 2]]);
});

test('配列定数: serialize で {1,2;3,4} に戻る', () => {
  assert.equal(serializeFormula(parseFormula('={1,2;3,4}')), '{1,2;3,4}');
  assert.equal(serializeFormula(parseFormula('={1,2,3}')), '{1,2,3}');
});

test('配列定数: 評価すると ExcelValue[][] になる', () => {
  assert.deepEqual(ev('={1,2;3,4}'), [[1, 2], [3, 4]]);
});

test('配列定数: SUM({1,2;3,4}) は 10', () => {
  assert.equal(ev('=SUM({1,2;3,4})'), 10);
  assert.equal(ev('=SUM({1,2;3,4},10)'), 20);
});

test('スピル演算子: A1# のパースと評価 (単一セル)', () => {
  const ast = parseFormula('=A1#');
  assert.deepEqual(ast, {
    kind: 'spill',
    ref: { kind: 'ref', ref: 'A1', sheet: undefined, book: undefined },
  });

  const sheet = new Sheet();
  sheet.set('A1', 5);
  assert.deepEqual(ev('=A1#', sheet), [[5]]);
  assert.equal(serializeFormula(ast), 'A1#');
});

test('スピル演算子: 範囲参照はそのまま返る', () => {
  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('A3', 3);
  // 簡易実装では A1# は単一セルの 1x1 範囲
  assert.deepEqual(ev('=A1#', sheet), [[1]]);
});

test('暗黙の交差: @A1:B3 は左上を返す', () => {
  const sheet = new Sheet();
  sheet.set('A1', 7);
  sheet.set('B1', 8);
  sheet.set('A2', 9);
  sheet.set('B2', 10);
  sheet.set('A3', 11);
  sheet.set('B3', 12);

  assert.deepEqual(parseFormula('=@A1:B3'), {
    kind: 'implicit',
    expr: { kind: 'range', from: 'A1', to: 'B3', sheet: undefined, book: undefined },
  });
  assert.equal(ev('=@A1:B3', sheet), 7);
  assert.equal(serializeFormula(parseFormula('=@A1:B3')), '@A1:B3');
});

test('既存の数式が壊れない: =1+2, =SUM(A1:A3), =Table1[Amount]', () => {
  assert.equal(ev('=1+2'), 3);

  const sheet = new Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('A3', 3);
  assert.equal(ev('=SUM(A1:A3)', sheet), 6);

  assert.deepEqual(parseFormula('=Table1[Amount]'), {
    kind: 'structured',
    table: 'Table1',
    selector: 'Amount',
  });
  assert.equal(serializeFormula(parseFormula('=Table1[Amount]')), 'Table1[Amount]');
  // 構造化参照の [#All] はスピル演算子と誤認しない
  assert.deepEqual(parseFormula('=Table1[[#All],[Amount]]'), {
    kind: 'structured',
    table: 'Table1',
    selector: '[#All],[Amount]',
  });
});

test('serialize -> parse のラウンドトリップ', () => {
  const formulas = [
    '=1+2',
    '=SUM(A1:A3)',
    '=Table1[Amount]',
    '={1,2;3,4}',
    '=SUM({1,2;3,4})',
    '=A1#',
    '=@A1:B3',
    '=@SUM(A1:A3)',
    '={1,2;3,4}+A1#',
    '=IF(A1>0,@A1:B3,{0;0})',
  ];
  for (const formula of formulas) assertRoundTrip(formula);
});
