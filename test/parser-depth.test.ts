/**
 * パーサの深掘り検証 (parser depth tests)。
 *
 * 方針:
 *  - 各ケースで「パース成功/失敗」「評価結果」「serialize -> 再パースの AST 一致」を確認する。
 *  - 優先順位は、Excel の優先順位表から機械的に括弧を補った式と
 *    括弧なしの式の AST / 評価値が一致するかで検証する (全二項演算子ペア)。
 *  - 失敗時は node:assert のメッセージに式・期待値・実際の値が残る。
 *
 * 実行: node --test "test/parser-depth.test.ts"
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';

import {
  parseFormula,
  serializeFormula,
  tokenize,
  recalc,
  recalcArray,
  Sheet,
  Workbook,
  FUNCTIONS,
  XlError,
} from '../src/index.ts';
import type { Node } from '../src/parser.ts';
import { ParseError } from '../src/parser.ts';
import { TokenizeError } from '../src/tokenizer.ts';

// --------------------------------------------------------------------------
// ヘルパ
// --------------------------------------------------------------------------

function reparse(formula: string): Node {
  const first = parseFormula(formula);
  const serialized = serializeFormula(first);
  const text = serialized.startsWith('=') ? serialized : '=' + serialized;
  const second = parseFormula(text);
  assert.deepEqual(
    second,
    first,
    `round-trip 不一致: ${formula} -> ${serialized}`,
  );
  return first;
}

/**
 * 深い AST 用のラウンドトリップ。assert.deepEqual は再帰比較で
 * 2500 段の左深木だとスタックを使い切るため、JSON 比較にする。
 */
function reparseDeep(formula: string): Node {
  const first = parseFormula(formula);
  const serialized = serializeFormula(first);
  const second = parseFormula('=' + serialized);
  assert.equal(
    JSON.stringify(second),
    JSON.stringify(first),
    `round-trip 不一致: ${formula.slice(0, 20)}... -> ${serialized.slice(0, 20)}...`,
  );
  return first;
}

function assertAstEqual(a: string, b: string): void {
  assert.deepEqual(
    parseFormula(a),
    parseFormula(b),
    `AST 不一致: ${a} と ${b}`,
  );
}

function evalWith(
  formula: string,
  sheet: Sheet = new Sheet(),
  workbook?: Workbook,
) {
  return recalc(formula, sheet, FUNCTIONS, workbook);
}

function arrayWith(
  formula: string,
  sheet: Sheet = new Sheet(),
  workbook?: Workbook,
) {
  return recalcArray(formula, sheet, FUNCTIONS, workbook);
}

function assertEval(
  formula: string,
  expected: unknown,
  sheet: Sheet = new Sheet(),
  workbook?: Workbook,
): void {
  const actual = evalWith(formula, sheet, workbook);
  if (typeof expected === 'number' && !Number.isInteger(expected)) {
    assert.equal(
      typeof actual,
      'number',
      `${formula}: 数値を期待したが ${JSON.stringify(actual)}`,
    );
    assert.ok(
      Math.abs((actual as number) - expected) < 1e-12,
      `${formula}: 期待値 ${expected}, 実際 ${String(actual)}`,
    );
    return;
  }
  assert.deepEqual(actual, expected, `${formula}: 期待値 ${JSON.stringify(expected)}, 実際 ${JSON.stringify(actual)}`);
}

function assertArray(
  formula: string,
  expected: unknown,
  sheet: Sheet = new Sheet(),
  workbook?: Workbook,
): void {
  const actual = arrayWith(formula, sheet, workbook);
  assert.deepEqual(
    actual,
    expected,
    `${formula}: 期待値 ${JSON.stringify(expected)}, 実際 ${JSON.stringify(actual)}`,
  );
}

function assertErrorValue(value: unknown, code: string): void {
  if (!(value instanceof XlError)) {
    assert.fail(`エラー ${code} を期待したが ${JSON.stringify(value)} だった`);
  }
  assert.equal(value.code, code);
}

function assertInvalid(formula: string): void {
  let thrown: unknown;
  try {
    parseFormula(formula);
  } catch (e) {
    thrown = e;
  }
  assert.notEqual(thrown, undefined, `${formula}: 例外が投げられなかった`);
  assert.ok(
    thrown instanceof ParseError || thrown instanceof TokenizeError,
    `${formula}: ParseError/TokenizeError を期待したが ${String(thrown)} だった`,
  );
}

/** 値の付いたワークブック (シート参照・構造化参照・外部参照用) */
function makeWorkbook(): { workbook: Workbook; sheet: Sheet } {
  const workbook = new Workbook();
  const sheet = workbook.addSheet('Sheet1');
  sheet.set('A1', 42);
  sheet.set('B1', 7);
  sheet.set('A2', 1);
  sheet.set('B2', 2);
  sheet.set('A3', 3);
  sheet.set('B3', 4);

  const other = workbook.addSheet("It's");
  other.set('A1', 99);

  const spaced = workbook.addSheet('My Sheet');
  spaced.set('A1', 5);

  workbook.addTable({
    name: 'Table1',
    displayName: 'Table1',
    ref: 'A1:B3',
    headerRowCount: 1,
    totalsRowCount: 0,
    columns: ['Col', 'B'],
    sheet: 'Sheet1',
  });
  workbook.addTable({
    name: 'Table2',
    displayName: 'Table2',
    ref: 'A1:B3',
    headerRowCount: 1,
    totalsRowCount: 0,
    columns: ['A', 'B'],
    sheet: 'Sheet1',
  });

  return { workbook, sheet };
}

// --------------------------------------------------------------------------
// 1. 演算子の優先順位 (全ペア)
// --------------------------------------------------------------------------

/** Excel の二項演算子の優先順位 (大きいほど強い)。 */
const PREC: Record<string, number> = {
  '=': 1,
  '<>': 1,
  '<': 1,
  '>': 1,
  '<=': 1,
  '>=': 1,
  '&': 2,
  '+': 3,
  '-': 3,
  '*': 4,
  '/': 4,
  '^': 5,
};

const BINARY_OPS = Object.keys(PREC);

test('優先順位: 全二項演算子ペアで括弧なし = 優先順位どおりの括弧付き (AST と評価値)', () => {
  for (const a of BINARY_OPS) {
    for (const b of BINARY_OPS) {
      const plain = `=2${a}3${b}4`;
      // b が a より強いなら右側が先、そうでなければ (同順位含む) 左が先。
      const grouped =
        PREC[b]! > PREC[a]!
          ? `=2${a}(3${b}4)`
          : `=(2${a}3)${b}4`;

      assert.deepEqual(
        parseFormula(plain),
        parseFormula(grouped),
        `優先順位不一致: ${plain} は ${grouped} と同じ AST になるべき`,
      );
      assert.deepEqual(
        evalWith(plain),
        evalWith(grouped),
        `評価値不一致: ${plain} と ${grouped}`,
      );
      reparse(plain);
      reparse(grouped);
    }
  }
});

test('優先順位: Excel の代表例 (具体値)', () => {
  assertEval('=2+3*4', 14);
  assertEval('=(2+3)*4', 20);
  assertEval('=2*3+4', 10);
  assertEval('=2^3^2', 64); // 左結合
  assertEval('=-2^2', 4); // 単項マイナスが累乗より強い
  assertEval('=2-3-4', -5); // 左結合
  assertEval('=2/4/2', 0.25);
  assertEval('=2&3+4', '27'); // & は + より弱い
  assertEval('=2+3&4', '54');
  assertEval('=1<2', true);
  assertEval('=1+1=2', true);

  assertAstEqual('=2+3*4', '=2+(3*4)');
  assertAstEqual('=2^3^2', '=(2^3)^2');
  assertAstEqual('=-2^2', '=(-2)^2');
  assertAstEqual('=2&3+4', '=2&(3+4)');
  assertAstEqual('=2+3&4', '=(2+3)&4');
  assertAstEqual('=2=3<4', '=(2=3)<4');
});

test('優先順位: パーセント (%) は単項・累乗より強く、後置', () => {
  const pairs: Array<[string, string]> = [
    ['=2+3%', '=2+(3%)'],
    ['=2*3%', '=2*(3%)'],
    ['=2^3%', '=2^(3%)'],
    ['=2%+3', '=(2%)+3'],
    ['=2%^3', '=(2%)^3'],
    ['=-2%', '=-(2%)'],
    ['=2%%', '=(2%)%'],
  ];
  for (const [plain, grouped] of pairs) {
    assertAstEqual(plain, grouped);
    assert.equal(evalWith(plain), evalWith(grouped), `評価値不一致: ${plain}`);
    reparse(plain);
  }
  assertEval('=50%', 0.5);
  assertEval('=50%%', 0.005);
  assertEval('=-2%', -0.02);
  assertEval('=2+3%', 2.03);
});

// --------------------------------------------------------------------------
// 2. 単項演算子
// --------------------------------------------------------------------------

test('単項演算子: 連鎖・パーセント・累乗との組み合わせ', () => {
  const sheet = new Sheet();
  sheet.set('A1', 2);

  assertEval('=- - 1', 1);
  assertEval('=+ + 1', 1);
  assertEval('=--A1', 2, sheet);
  assertEval('=-A1%', -0.02, sheet);
  assertEval('=2^-3', 0.125);
  assertEval('=2^+3', 8);
  assertEval('=-2^-2', 0.25);

  assertAstEqual('=- - 1', '=-(-1)');
  assertAstEqual('=+ + 1', '=+(+1)');
  assertAstEqual('=2^-3', '=2^(-3)');
  assertAstEqual('=-2^-2', '=(-2)^(-2)');

  for (const s of ['=- - 1', '=+ + 1', '=--A1', '=-A1%', '=2^-3', '=2^+3', '=-2^-2']) {
    reparse(s);
  }
});

// --------------------------------------------------------------------------
// 3. 文字列
// --------------------------------------------------------------------------

test('文字列: エスケープ・日本語・連結・空文字', () => {
  assertEval('="a""b"', 'a"b');
  assertEval('="日本語"', '日本語');
  assertEval('="a"&"b"&"c"', 'abc');
  assertEval('=""&1', '1');
  assertEval('=1&""', '1');
  assertEval('=""', '');
  assertEval('="a""""b"', 'a""b');

  for (const s of ['="a""b"', '="日本語"', '="a"&"b"&"c"', '=""&1', '=1&""', '=""', '="a""""b"']) {
    reparse(s);
  }
});

test('文字列: tokenize が "" を 1 個の " にデコードする', () => {
  const tokens = tokenize('"a""b"');
  assert.equal(tokens[0]?.type, 'string');
  assert.equal(tokens[0]?.value, 'a"b');
});

// --------------------------------------------------------------------------
// 4. 参照 / 5. シート参照
// --------------------------------------------------------------------------

test('参照: 絶対・相対の各組合せと範囲', () => {
  const sheet = new Sheet();
  sheet.set('A1', 42);
  sheet.set('B1', 7);
  sheet.set('A2', 1);
  sheet.set('B2', 2);

  for (const s of ['=$A$1', '=A$1', '=$A1', '=A1']) {
    assertEval(s, 42, sheet);
    reparse(s);
  }
  assertEval('=A1:B2', 42, sheet); // recalc は左上
  assertEval('=$A$1:$B$2', 42, sheet);
  assertArray('=A1:B2', [[42, 7], [1, 2]], sheet);
  assertArray('=$A$1:$B$2', [[42, 7], [1, 2]], sheet);
  reparse('=A1:B2');
  reparse('=$A$1:$B$2');
});

test('シート参照: 通常名・空白入り・アポストロフィ入り', () => {
  const { workbook, sheet } = makeWorkbook();

  assertEval('=Sheet1!A1', 42, sheet, workbook);
  assertEval("='My Sheet'!A1", 5, sheet, workbook);
  assertEval("='It''s'!A1", 99, sheet, workbook);
  assertEval("='It''s'!A1:B2", 99, sheet, workbook);

  for (const s of ['=Sheet1!A1', "='My Sheet'!A1", "='It''s'!A1", "='It''s'!A1:B2"]) {
    reparse(s);
  }

  const node = parseFormula("='It''s'!A1");
  assert.equal(node.kind, 'ref');
  if (node.kind === 'ref') assert.equal(node.sheet, "It's");
});

// --------------------------------------------------------------------------
// 6. 構造化参照
// --------------------------------------------------------------------------

test('構造化参照: 列・ヘッダー・列範囲', () => {
  const { workbook, sheet } = makeWorkbook();

  assertArray('=Table1[Col]', [[1], [3]], sheet, workbook);
  assertEval('=Table1[[#Headers],[Col]]', 42, sheet, workbook);
  assertArray('=Table2[[A]:[B]]', [[1, 2], [3, 4]], sheet, workbook);

  for (const s of [
    '=Table1[Col]',
    '=Table1[[#Headers],[Col]]',
    '=Table2[[A]:[B]]',
    '=Table1[[#All],[Col]]',
    '=Table1[@Col]',
  ]) {
    reparse(s);
  }

  assert.deepEqual(parseFormula('=Table1[[#Headers],[Col]]'), {
    kind: 'structured',
    table: 'Table1',
    selector: '[#Headers],[Col]',
  });
});

// --------------------------------------------------------------------------
// 7. 配列定数
// --------------------------------------------------------------------------

test('配列定数: 数値・文字列・真偽値', () => {
  assertArray('={1,2;3,4}', [[1, 2], [3, 4]]);
  assertArray('={"a","b"}', [['a', 'b']]);
  assertArray('={TRUE,FALSE}', [[true, false]]);
  assertArray('={1,2,3}', [[1, 2, 3]]);
  assertArray('={1;2;3}', [[1], [2], [3]]);

  for (const s of ['={1,2;3,4}', '={"a","b"}', '={TRUE,FALSE}', '={1,2,3}', '={1;2;3}']) {
    reparse(s);
  }
});

test('配列定数: スマートクォートは Excel 同様に不正 (TokenizeError)', () => {
  assertInvalid('={“a”,"b"}');
});

// --------------------------------------------------------------------------
// 8. スピル / 暗黙の交差
// --------------------------------------------------------------------------

test('スピル演算子と暗黙の交差', () => {
  const sheet = new Sheet();
  sheet.set('A1', 42);
  sheet.set('B1', 7);
  sheet.set('A2', 1);
  sheet.set('B2', 2);
  sheet.set('A3', 3);
  sheet.set('B3', 4);

  assertEval('=A1#', 42, sheet);
  assertEval('=@A1:B3', 42, sheet);

  assert.deepEqual(parseFormula('=A1#'), {
    kind: 'spill',
    ref: { kind: 'ref', ref: 'A1', sheet: undefined, book: undefined },
  });
  assert.deepEqual(parseFormula('=@A1:B3'), {
    kind: 'implicit',
    expr: { kind: 'range', from: 'A1', to: 'B3', sheet: undefined, book: undefined },
  });

  reparse('=A1#');
  reparse('=@A1:B3');
  reparse('=@SUM(A1:A3)');
});

// --------------------------------------------------------------------------
// 9. 外部参照
// --------------------------------------------------------------------------

test('外部参照: [Book]Sheet!A1 は book/sheet に分解され、外部値で評価できる', () => {
  const { workbook, sheet } = makeWorkbook();
  workbook.setExternalValue('Book1.xlsx', 'Sheet1', 'A1', 123);

  assertEval('=[Book1.xlsx]Sheet1!A1', 123, sheet, workbook);
  const node = reparse('=[Book1.xlsx]Sheet1!A1');
  assert.equal(node.kind, 'ref');
  if (node.kind === 'ref') {
    assert.equal(node.book, 'Book1.xlsx');
    assert.equal(node.sheet, 'Sheet1');
    assert.equal(node.ref, 'A1');
  }
});

test("外部参照: '[Book 1.xlsx]Sheet 1'!A1 もパース・ラウンドトリップできる", () => {
  const node = reparse("='[Book 1.xlsx]Sheet 1'!A1");
  assert.equal(node.kind, 'ref');
});

// --------------------------------------------------------------------------
// 10. 関数のネスト
// --------------------------------------------------------------------------

test('関数のネスト: SUM 64 段', () => {
  let formula = '=1';
  for (let i = 0; i < 64; i++) formula = `=SUM(${formula.slice(1)})`;
  assert.equal(evalWith(formula), 1);
  reparse(formula);
});

test('関数のネスト: IF 3 段', () => {
  const formula = '=IF(IF(IF(TRUE,TRUE,TRUE),TRUE,TRUE),1,2)';
  assertEval(formula, 1);
  reparse(formula);
});

// --------------------------------------------------------------------------
// 11. 空白
// --------------------------------------------------------------------------

test('空白: 演算子の前後・引数内・改行', () => {
  assertEval('= 1 + 2', 3);
  assertEval('=SUM( 1 , 2 )', 3);
  assertEval('=1+\n2', 3);
  assertEval('=SUM(\n1,\n2\n)', 3);
  assertAstEqual('= 1 + 2', '=1+2');
  assertAstEqual('=SUM( 1 , 2 )', '=SUM(1,2)');

  for (const s of ['= 1 + 2', '=SUM( 1 , 2 )', '=1+\n2', '=SUM(\n1,\n2\n)']) {
    reparse(s);
  }
});

// --------------------------------------------------------------------------
// 12. エラーリテラル
// --------------------------------------------------------------------------

test('エラーリテラル: 単体・演算・ISERROR', () => {
  assertErrorValue(evalWith('=#N/A'), '#N/A');
  assertErrorValue(evalWith('=#DIV/0!'), '#DIV/0!');
  assertErrorValue(evalWith('=#VALUE!+1'), '#VALUE!');
  assertEval('=ISERROR(#REF!)', true);

  for (const s of ['=#N/A', '=#DIV/0!', '=#VALUE!+1', '=ISERROR(#REF!)']) {
    reparse(s);
  }
});

// --------------------------------------------------------------------------
// 13. 長い式
// --------------------------------------------------------------------------

test('長い式: ちょうど 5000 文字の =1+1+... がパース・評価・ラウンドトリップできる', () => {
  const formula = '=' + Array.from({ length: 2500 }, () => '1').join('+');
  assert.equal(formula.length, 5000);
  assert.equal(evalWith(formula), 2500);
  reparseDeep(formula);
});

// --------------------------------------------------------------------------
// 14. 不正な式
// --------------------------------------------------------------------------

test('不正な式: ParseError または TokenizeError を投げる', () => {
  const invalid = [
    '=(1',
    "=)'",
    '=1+',
    '=(=)"',
    '=@',
    '=#FOO!',
    '={1,2',
    '=SUM(',
    '=1 2',
    '=',
  ];
  for (const s of invalid) assertInvalid(s);
});

// --------------------------------------------------------------------------
// 既知の逸脱 (TODO: 失敗するが、現状の挙動を記録する)
// --------------------------------------------------------------------------

test('既知の逸脱: 未終端の文字列 "abc は Excel では不正', { todo: true }, () => {
  assertInvalid('="abc');
});

test("既知の逸脱: '[Book 1.xlsx]Sheet 1'!A1 の book が分解されない", { todo: true }, () => {
  const node = parseFormula("='[Book 1.xlsx]Sheet 1'!A1");
  assert.equal(node.kind, 'ref');
  if (node.kind === 'ref') {
    assert.equal(node.book, 'Book 1.xlsx');
    assert.equal(node.sheet, 'Sheet 1');
  }
});
