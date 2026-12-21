import { test } from 'node:test';
import assert from 'node:assert/strict';

import { parseFormula } from '../src/parser.ts';
import { serializeFormula } from '../src/serialize.ts';

/**
 * 数式文字列 -> AST -> 文字列 -> AST のラウンドトリップ。
 * 出力文字列そのものではなく、AST (JSON) の一致だけを検証する。
 */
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

const FORMULAS = [
  // 二項演算子の優先順位
  '=1+2*3',
  '=(1+2)*3',
  '=1*2+3',
  '=1-2-3',
  '=1-(2-3)',
  '=1/(2/3)',
  '=1/2/3',
  '=2^3^2',
  '=2^(3^2)',
  '=1+2&3=4',
  '=A1&"x"&B1',
  '=A1<>B1',
  '=A1<=B1',
  '=A1>=B1',
  // 単項演算子とパーセント
  '=-2^2',
  '=-2',
  '=+2',
  '=--2',
  '=1%',
  '=1+2%',
  '=(1+2)%',
  '=-1%',
  '=2^-3',
  // 関数呼び出し
  '=SUM(A1:A3,B1)',
  '=SUM(1,,2)',
  '=IF(A1>0,"a""b",C1)',
  '=IF(A1,SUM(B1:B2),MAX(C1,D1))',
  '=NOW()',
  // 参照・範囲・シート修飾
  '=Sheet1!A1+\'My Sheet\'!B2',
  '=Sheet1!A1:B3',
  '=\'My Sheet\'!A1:B3',
  '=$A$1+B$2',
  '=A1',
  // 文字列・真偽値・エラー
  '="hello"',
  '=""',
  '=TRUE+FALSE',
  '=#N/A',
  '=#DIV/0!',
  '=MyName',
  // 数値の表記
  '=1.5',
  '=0.0000001',
  '=1e21',
  '=1E-7',
  '=.5',
];

test('serializeFormula: ラウンドトリップで AST が一致する', () => {
  for (const formula of FORMULAS) {
    assertRoundTrip(formula);
  }
});

test('serializeFormula: 入れ子の深い数式でも AST が一致する', () => {
  const nested = [
    '=((1+2)*(3-4))/(5^2)',
    '=IF((A1+B1)*2>10,(C1-D1)/2,"x")',
    '=SUM((1+2)%*3,A1:A2&"z")',
    '=-(-(1+2)*3)%',
  ];
  for (const formula of nested) {
    assertRoundTrip(formula);
  }
});

test('serializeFormula: 出力は "=" で始まらない', () => {
  const text = serializeFormula(parseFormula('=1+2'));
  assert.equal(text.startsWith('='), false);
});
