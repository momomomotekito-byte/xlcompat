import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, Sheet, XlError } from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';
import { STATS4_FUNCTIONS } from '../src/functions/stats4.ts';
import type { ArgValue, FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、stats4 の関数を足したマップをテスト側で合成して渡す
const FNS: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(STATS4_FUNCTIONS),
]);

function evalWith(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, FNS);
}

/** 関数を直接呼び、エラーならコードを返す。 */
function call(name: string, args: ArgValue[]): ExcelValue {
  const fn = STATS4_FUNCTIONS[name];
  assert.ok(fn, `${name} is not registered`);
  return fn(args);
}

function errCode(v: ExcelValue): string | undefined {
  return v instanceof XlError ? v.code : undefined;
}

function sheetFrom(columns: Record<string, ExcelValue[]>): Sheet {
  const sheet = new Sheet();
  for (const [col, values] of Object.entries(columns)) {
    values.forEach((v, i) => sheet.set(`${col}${i + 1}`, v));
  }
  return sheet;
}

// --- PERCENTRANK.EXC ------------------------------------------------------

test('PERCENTRANK.EXC: 一致する値は (位置)/(n+1)', () => {
  const sheet = sheetFrom({ A: [1, 2, 3, 4, 5] });
  assert.equal(evalWith('=PERCENTRANK.EXC(A1:A5,3)', sheet), 0.5);
});

test('PERCENTRANK.EXC: 値の間は線形補間する', () => {
  const sheet = sheetFrom({ A: [1, 2, 3, 4, 5] });
  // (3 + 0.5) / 6 = 0.58333... -> 3 桁で切り捨て
  assert.equal(evalWith('=PERCENTRANK.EXC(A1:A5,3.5)', sheet), 0.583);
});

test('PERCENTRANK.EXC: significance で桁を切り捨てる', () => {
  const sheet = sheetFrom({ A: [1, 2, 3, 4, 5] });
  assert.equal(evalWith('=PERCENTRANK.EXC(A1:A5,3.5,2)', sheet), 0.58);
  assert.equal(evalWith('=PERCENTRANK.EXC(A1:A5,3.5,1)', sheet), 0.5);
});

test('PERCENTRANK.EXC: 最小値・最大値は端を含まない', () => {
  const sheet = sheetFrom({ A: [1, 2, 3, 4, 5] });
  assert.equal(evalWith('=PERCENTRANK.EXC(A1:A5,1)', sheet), 0.166);
  assert.equal(evalWith('=PERCENTRANK.EXC(A1:A5,5)', sheet), 0.833);
});

test('PERCENTRANK.EXC: 範囲外は #N/A', () => {
  const sheet = sheetFrom({ A: [1, 2, 3, 4, 5] });
  assert.equal(errCode(evalWith('=PERCENTRANK.EXC(A1:A5,0)', sheet)), '#N/A');
  assert.equal(errCode(evalWith('=PERCENTRANK.EXC(A1:A5,6)', sheet)), '#N/A');
});

test('PERCENTRANK.EXC: テキスト・空セルは無視して n を数える', () => {
  const sheet = sheetFrom({ A: [1, 'x', 3] });
  // 数値は [1,3] (n=2)、x=3 は 2 番目 -> 2/3
  assert.equal(evalWith('=PERCENTRANK.EXC(A1:A3,3)', sheet), 0.666);
});

test('PERCENTRANK.EXC: significance < 1 は #NUM!', () => {
  const sheet = sheetFrom({ A: [1, 2, 3] });
  assert.equal(errCode(evalWith('=PERCENTRANK.EXC(A1:A3,2,0)', sheet)), '#NUM!');
});

// --- LOOKUP ---------------------------------------------------------------

test('LOOKUP: 昇順ベクトルの近似一致と result_vector', () => {
  const sheet = sheetFrom({ A: [1, 3, 5, 7], B: ['a', 'b', 'c', 'd'] });
  assert.equal(evalWith('=LOOKUP(4,A1:A4,B1:B4)', sheet), 'b');
  assert.equal(evalWith('=LOOKUP(5,A1:A4,B1:B4)', sheet), 'c');
});

test('LOOKUP: 完全一致はその値', () => {
  const sheet = sheetFrom({ A: [1, 3, 5, 7], B: ['a', 'b', 'c', 'd'] });
  assert.equal(evalWith('=LOOKUP(7,A1:A4,B1:B4)', sheet), 'd');
});

test('LOOKUP: 最小値より小さいと #N/A', () => {
  const sheet = sheetFrom({ A: [1, 3, 5, 7], B: ['a', 'b', 'c', 'd'] });
  assert.equal(errCode(evalWith('=LOOKUP(0,A1:A4,B1:B4)', sheet)), '#N/A');
});

test('LOOKUP: result_vector 省略時は lookup_vector の値を返す', () => {
  const sheet = sheetFrom({ A: [1, 3, 5, 7] });
  assert.equal(evalWith('=LOOKUP(4,A1:A4)', sheet), 3);
});

test('LOOKUP: テキスト検索', () => {
  const sheet = sheetFrom({ A: ['apple', 'banana', 'cherry'] });
  assert.equal(evalWith('=LOOKUP("blueberry",A1:A3)', sheet), 'banana');
});

test('LOOKUP: 検索値と型が違う要素は無視する', () => {
  const sheet = sheetFrom({ A: [1, 2, 'a', 'b'] });
  assert.equal(evalWith('=LOOKUP(1.5,A1:A4)', sheet), 1);
  assert.equal(evalWith('=LOOKUP("a",A1:A4)', sheet), 'a');
});

// --- AREAS / SHEET / SHEETS / ISFORMULA -----------------------------------

test('AREAS: 単一範囲は 1', () => {
  assert.equal(evalWith('=AREAS(A1:B2)'), 1);
});

test('SHEET / SHEETS: コンテキストがないので常に 1', () => {
  assert.equal(evalWith('=SHEET()'), 1);
  assert.equal(evalWith('=SHEETS(A1:B2)'), 1);
});

test('ISFORMULA: 近似として常に FALSE', () => {
  assert.equal(evalWith('=ISFORMULA(A1)'), false);
});

// --- FACTDOUBLE -----------------------------------------------------------

test('FACTDOUBLE: 二重階乗', () => {
  assert.equal(evalWith('=FACTDOUBLE(5)'), 15); // 5*3*1
  assert.equal(evalWith('=FACTDOUBLE(6)'), 48); // 6*4*2
  assert.equal(evalWith('=FACTDOUBLE(0)'), 1);
  assert.equal(evalWith('=FACTDOUBLE(1)'), 1);
});

test('FACTDOUBLE: 小数は切り捨て、負数は #NUM!', () => {
  assert.equal(evalWith('=FACTDOUBLE(5.9)'), 15);
  assert.equal(errCode(evalWith('=FACTDOUBLE(-1)')), '#NUM!');
  assert.equal(errCode(evalWith('=FACTDOUBLE("x")')), '#VALUE!');
});

// --- FILTERXML ------------------------------------------------------------

const XML =
  '<root><item id="1">one</item><item id="2">two</item>' +
  '<group><item id="3">three</item></group><empty/></root>';

test('FILTERXML: 子パスと位置指定', () => {
  assert.equal(call('FILTERXML', [XML, '/root/item[1]']), 'one');
  assert.equal(call('FILTERXML', [XML, '/root/item[2]']), 'two');
  assert.equal(call('FILTERXML', [XML, '/root/group/item']), 'three');
});

test('FILTERXML: // は子孫を探索する', () => {
  assert.equal(call('FILTERXML', [XML, '//item[2]']), 'two');
  assert.equal(call('FILTERXML', [XML, '//group/item']), 'three');
});

test('FILTERXML: @attr で属性値', () => {
  // XML のテキストは Excel と同様に数値へ解釈される
  assert.equal(call('FILTERXML', [XML, '/root/item[1]/@id']), 1);
  assert.equal(call('FILTERXML', [XML, '//item/@id']), 1);
});

test('FILTERXML: 実体参照と自己終了タグ', () => {
  const xml = "<a><b x='&amp;'>t&amp;t</b><c/></a>";
  assert.equal(call('FILTERXML', [xml, '/a/b']), 't&t');
  assert.equal(call('FILTERXML', [xml, '/a/b/@x']), '&');
  assert.equal(call('FILTERXML', [xml, '/a/c']), '');
});

test('FILTERXML: 一致なし・不正な XPath は #VALUE!', () => {
  assert.equal(errCode(call('FILTERXML', [XML, '/root/missing'])), '#VALUE!');
  assert.equal(errCode(call('FILTERXML', [XML, '/root/item[abc]'])), '#VALUE!');
  assert.equal(errCode(call('FILTERXML', ['<broken', '/a'])), '#VALUE!');
});

test('FILTERXML: recalc 経由で評価できる', () => {
  assert.equal(evalWith('=FILTERXML("<r><a>hi</a></r>","/r/a")'), 'hi');
});

// --- 登録 -----------------------------------------------------------------

test('STATS4_FUNCTIONS: 必要な関数が登録されている', () => {
  const expected = [
    'PERCENTRANK.EXC', 'LOOKUP', 'AREAS', 'SHEET', 'SHEETS', 'ISFORMULA', 'FILTERXML', 'FACTDOUBLE',
    'STDEVA', 'STDEVPA', 'VARA', 'VARPA',
  ];
  for (const name of expected) assert.ok(STATS4_FUNCTIONS[name], `${name} missing`);
  assert.equal(Object.keys(STATS4_FUNCTIONS).length, expected.length);
});
