import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { CRITERIA_FUNCTIONS } from '../src/functions/criteria.ts';
import type { FunctionImpl } from '../src/evaluator.ts';
import type { ExcelValue } from '../src/value.ts';

// index.ts は編集しない。criteria 関数だけを合成した関数表で評価する。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(CRITERIA_FUNCTIONS),
]);

function calc(formula: string, sheet: Sheet): ExcelValue {
  return recalc(formula, sheet, ALL);
}

function makeSheet(): Sheet {
  const s = new Sheet();
  const numbers = [1, 2, 3, 4, 5];
  const fruits = ['apple', 'banana', 'apricot', 'cherry', 'avocado'];
  const tens = [10, 20, 30, 40, 50];
  numbers.forEach((n, i) => s.set(`A${i + 1}`, n));
  fruits.forEach((f, i) => s.set(`B${i + 1}`, f));
  tens.forEach((n, i) => s.set(`C${i + 1}`, n));
  // D: 数値文字列・空文字列・空セル・数値・テキスト
  s.set('D1', '10');
  s.set('D2', '');
  s.set('D4', 7);
  s.set('D5', 'x');
  return s;
}

const ERROR_CODE = (v: ExcelValue): string | null => (v instanceof XlError ? v.code : null);

test('SUMIF: 演算子・省略時合計範囲', () => {
  const s = makeSheet();
  assert.equal(calc('=SUMIF(A1:A5,">2")', s), 12); // 3+4+5
  assert.equal(calc('=SUMIF(A1:A5,"<5")', s), 10); // 1+2+3+4
  assert.equal(calc('=SUMIF(A1:A5,">=3",C1:C5)', s), 120); // 30+40+50
  assert.equal(calc('=SUMIF(A1:A5,3,C1:C5)', s), 30);
  assert.equal(calc('=SUMIF(A1:A5,"<>3",A1:A5)', s), 12); // 1+2+4+5
});

test('SUMIF: ワイルドカードと大文字小文字', () => {
  const s = makeSheet();
  assert.equal(calc('=SUMIF(B1:B5,"a*",A1:A5)', s), 9); // apple1 + apricot3 + avocado5
  assert.equal(calc('=SUMIF(B1:B5,"?anana",A1:A5)', s), 2); // banana
  assert.equal(calc('=SUMIF(B1:B5,"APPLE",A1:A5)', s), 1);
});

test('SUMIF: 合計範囲のテキスト・空セルは無視', () => {
  const s = makeSheet();
  assert.equal(calc('=SUMIF(A1:A5,">0",D1:D5)', s), 7); // D4 の 7 のみ、'10' や空は無視
});

test('COUNTIF: 数値・テキスト・ワイルドカード・空セル', () => {
  const s = makeSheet();
  assert.equal(calc('=COUNTIF(A1:A5,">=4")', s), 2);
  assert.equal(calc('=COUNTIF(A1:A5,"<5")', s), 4);
  assert.equal(calc('=COUNTIF(B1:B5,"a*")', s), 3);
  assert.equal(calc('=COUNTIF(B1:B5,"=apple")', s), 1);
  assert.equal(calc('=COUNTIF(C1:C5,">=30")', s), 3);
});

test('COUNTIF: 空セルは "" として扱う', () => {
  const s = makeSheet();
  assert.equal(calc('=COUNTIF(D1:D5,"")', s), 2); // '' と空セル
  assert.equal(calc('=COUNTIF(D1:D5,"<>")', s), 3); // 非空白
  assert.equal(calc('=COUNTIF(D1:D5,"<>x")', s), 4);
});

test('COUNTIF: 数値 criteria は数値文字列とも比較', () => {
  const s = makeSheet();
  assert.equal(calc('=COUNTIF(D1:D5,10)', s), 1); // D1 の "10"
  assert.equal(calc('=COUNTIF(D1:D5,"=7")', s), 1); // D4 の 7
});

test('COUNTIFS: 複数条件の AND', () => {
  const s = makeSheet();
  assert.equal(calc('=COUNTIFS(A1:A5,">1",A1:A5,"<5")', s), 3); // 2,3,4
  assert.equal(calc('=COUNTIFS(B1:B5,"a*",A1:A5,">=5")', s), 1); // avocado
});

test('SUMIFS: 複数条件の合計', () => {
  const s = makeSheet();
  assert.equal(calc('=SUMIFS(C1:C5,A1:A5,">1",B1:B5,"a*")', s), 80); // apricot30 + avocado50
  assert.equal(calc('=SUMIFS(C1:C5,A1:A5,">=2",A1:A5,"<=4")', s), 90); // 20+30+40
});

test('AVERAGEIF: 平均と #DIV/0!', () => {
  const s = makeSheet();
  assert.equal(calc('=AVERAGEIF(A1:A5,">2")', s), 4); // (3+4+5)/3
  assert.equal(calc('=AVERAGEIF(A1:A5,">2",C1:C5)', s), 40); // (30+40+50)/3
  assert.equal(ERROR_CODE(calc('=AVERAGEIF(A1:A5,">10")', s)), '#DIV/0!');
});
