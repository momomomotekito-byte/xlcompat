import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { ENG_FUNCTIONS } from '../src/functions/eng.ts';
import type { FunctionImpl } from '../src/evaluator.ts';
import type { ExcelValue } from '../src/value.ts';

// index.ts は編集しない。eng 関数だけを合成した関数表で評価する。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map<string, FunctionImpl>([
  ...FUNCTIONS,
  ...Object.entries(ENG_FUNCTIONS),
]);

function calc(formula: string, sheet: Sheet = new Sheet()): ExcelValue {
  return recalc(formula, sheet, ALL);
}

const ERROR_CODE = (v: ExcelValue): string | null => (v instanceof XlError ? v.code : null);

// ---------------------------------------------------------------------------
// 基数変換
// ---------------------------------------------------------------------------

test('BIN2DEC: 正数・10 bit の負数・境界', () => {
  assert.equal(calc('=BIN2DEC("1010")'), 10);
  assert.equal(calc('=BIN2DEC("0")'), 0);
  assert.equal(calc('=BIN2DEC("1111111111")'), -1);
  assert.equal(calc('=BIN2DEC("1000000000")'), -512);
  assert.equal(calc('=BIN2DEC("111111111")'), 511);
  assert.equal(calc('=BIN2DEC(1010)'), 10); // 数値引数も可
});

test('BIN2HEX / BIN2OCT: places と負数の 2 の補数', () => {
  assert.equal(calc('=BIN2HEX("1010")'), 'A');
  assert.equal(calc('=BIN2HEX("1010",4)'), '000A');
  assert.equal(calc('=BIN2HEX("1111111111")'), 'FFFFFFFFFF'); // -1
  assert.equal(calc('=BIN2HEX("1000000000")'), 'FFFFFFFE00'); // -512
  assert.equal(calc('=BIN2OCT("1000")'), '10');
  assert.equal(calc('=BIN2OCT("1111111111")'), '7777777777'); // -1
});

test('DEC2BIN: 正数・places・負数', () => {
  assert.equal(calc('=DEC2BIN(9)'), '1001');
  assert.equal(calc('=DEC2BIN(9,6)'), '001001');
  assert.equal(calc('=DEC2BIN(0)'), '0');
  assert.equal(calc('=DEC2BIN(-1)'), '1111111111');
  assert.equal(calc('=DEC2BIN(-512)'), '1000000000');
  assert.equal(calc('=DEC2BIN("5")'), '101'); // 数値文字列
});

test('DEC2BIN: 範囲外・places 不正は #NUM!、負数は places 無視', () => {
  assert.equal(ERROR_CODE(calc('=DEC2BIN(512)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=DEC2BIN(-513)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=DEC2BIN(9,2)')), '#NUM!'); // 桁不足
  assert.equal(ERROR_CODE(calc('=DEC2BIN(9,0)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=DEC2BIN(9,-1)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=DEC2BIN(9,11)')), '#NUM!');
  assert.equal(calc('=DEC2BIN(-1,0)'), '1111111111'); // 負数は places 無視
});

test('DEC2HEX / DEC2OCT: 変換と負数', () => {
  assert.equal(calc('=DEC2HEX(255)'), 'FF');
  assert.equal(calc('=DEC2HEX(255,4)'), '00FF');
  assert.equal(calc('=DEC2HEX(-1)'), 'FFFFFFFFFF');
  assert.equal(calc('=DEC2HEX(549755813887)'), '7FFFFFFFFF');
  assert.equal(calc('=DEC2OCT(8)'), '10');
  assert.equal(calc('=DEC2OCT(-1)'), '7777777777');
});

test('DEC2HEX / DEC2OCT: 範囲チェック', () => {
  assert.equal(ERROR_CODE(calc('=DEC2HEX(549755813888)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=DEC2HEX(-549755813889)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=DEC2OCT(536870912)')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=DEC2OCT(-536870913)')), '#NUM!');
});

test('HEX2DEC: 正数・40 bit の負数・境界', () => {
  assert.equal(calc('=HEX2DEC("FF")'), 255);
  assert.equal(calc('=HEX2DEC("ffffffffff")'), -1); // 小文字も可
  assert.equal(calc('=HEX2DEC("8000000000")'), -549755813888);
  assert.equal(calc('=HEX2DEC("7FFFFFFFFF")'), 549755813887);
});

test('HEX2BIN: 変換先の範囲チェックと負数', () => {
  assert.equal(calc('=HEX2BIN("1FF")'), '111111111'); // 511
  assert.equal(calc('=HEX2BIN("FFFFFFFF00")'), '1100000000'); // -256
  assert.equal(calc('=HEX2BIN("FFFFFFFE00")'), '1000000000'); // -512
  assert.equal(ERROR_CODE(calc('=HEX2BIN("200")')), '#NUM!'); // 512
  assert.equal(ERROR_CODE(calc('=HEX2BIN("FFFFFFFDFF")')), '#NUM!'); // -513
});

test('HEX2OCT: 変換と範囲チェック', () => {
  assert.equal(calc('=HEX2OCT("FF")'), '377');
  assert.equal(calc('=HEX2OCT("FFFFFFFFFF")'), '7777777777'); // -1
  assert.equal(ERROR_CODE(calc('=HEX2OCT("20000000")')), '#NUM!'); // 536870912
});

test('OCT2DEC / OCT2BIN / OCT2HEX: 変換と範囲チェック', () => {
  assert.equal(calc('=OCT2DEC("777")'), 511);
  assert.equal(calc('=OCT2DEC("7777777777")'), -1);
  assert.equal(calc('=OCT2DEC("4000000000")'), -536870912);
  assert.equal(calc('=OCT2BIN("777")'), '111111111');
  assert.equal(calc('=OCT2BIN("7777777000")'), '1000000000'); // -512
  assert.equal(ERROR_CODE(calc('=OCT2BIN("1000")')), '#NUM!'); // 512
  assert.equal(ERROR_CODE(calc('=OCT2BIN("7777776777")')), '#NUM!'); // -513
  assert.equal(calc('=OCT2HEX("7777777777")'), 'FFFFFFFFFF'); // -1
  assert.equal(calc('=OCT2HEX("0")'), '0');
});

test('基数変換: 不正な桁・桁数超過・型はエラー', () => {
  assert.equal(ERROR_CODE(calc('=BIN2DEC("2")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BIN2DEC("")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=BIN2DEC("10101010101")')), '#NUM!'); // 11 桁
  assert.equal(ERROR_CODE(calc('=HEX2DEC("G")')), '#NUM!');
  assert.equal(ERROR_CODE(calc('=HEX2DEC("1234567890A")')), '#NUM!'); // 11 桁
  assert.equal(ERROR_CODE(calc('=BIN2DEC(TRUE)')), '#VALUE!');
  assert.equal(ERROR_CODE(calc('=DEC2BIN(1/0)')), '#DIV/0!'); // エラー伝播
});

// ---------------------------------------------------------------------------
// データベース関数
// ---------------------------------------------------------------------------

/**
 * A1:C6 = データベース (1 行目が見出し)
 *   Name / Age / Score
 *   Alice 30 90 / Bob 25 75 / alice 35 88 / Carol 25 60 / Bob 40 95
 * 以降は条件範囲をいろいろな位置に置く。
 */
function makeDbSheet(): Sheet {
  const s = new Sheet();
  const rows: [string, string | number, string | number][] = [
    ['Name', 'Age', 'Score'],
    ['Alice', 30, 90],
    ['Bob', 25, 75],
    ['alice', 35, 88],
    ['Carol', 25, 60],
    ['Bob', 40, 95],
  ];
  rows.forEach((row, r) => {
    row.forEach((v, c) => s.set(`${'ABC'[c]}${r + 1}`, v));
  });

  // E: Age > 28
  s.set('E1', 'Age');
  s.set('E2', '>28');
  // F: Name = bob
  s.set('F1', 'Name');
  s.set('F2', 'bob');
  // G: Age > 30 OR Age < 26 (複数行は OR)
  s.set('G1', 'Age');
  s.set('G2', '>30');
  s.set('G3', '<26');
  // H: Name = A* (ワイルドカード)
  s.set('H1', 'Name');
  s.set('H2', 'A*');
  // I: Score > 90 (DGET 用)
  s.set('I1', 'Score');
  s.set('I2', '>90');
  // J: 一致なし
  s.set('J1', 'Name');
  s.set('J2', 'Zoe');
  // K: Name = ALICE (大文字小文字無視)
  s.set('K1', 'Name');
  s.set('K2', 'ALICE');
  // L: Age 条件セルが空 = 任意
  s.set('L1', 'Age');
  // M: 見出しのみ = 全レコード
  s.set('M1', 'Name');
  // N:O = Age > 28 AND Name = bob
  s.set('N1', 'Age');
  s.set('N2', '>28');
  s.set('O1', 'Name');
  s.set('O2', 'bob');
  // P: 存在しない見出し
  s.set('P1', 'Nope');
  s.set('P2', 'x');
  // Q: Age = 25 (数値セル)
  s.set('Q1', 'Age');
  s.set('Q2', 25);
  // R: Name <> bob
  s.set('R1', 'Name');
  s.set('R2', '<>bob');
  return s;
}

const DB = 'A1:C6';

test('DSUM: フィールド名・列番号・条件', () => {
  const s = makeDbSheet();
  assert.equal(calc(`=DSUM(${DB},"Score",E1:E2)`, s), 273); // 90+88+95
  assert.equal(calc(`=DSUM(${DB},3,E1:E2)`, s), 273); // 列番号でも同じ
  assert.equal(calc(`=DSUM(${DB},"Score",F1:F2)`, s), 170); // Bob 75+95
  assert.equal(calc(`=DSUM(${DB},"Age",F1:F2)`, s), 65); // 25+40
});

test('DCOUNT / DCOUNTA: 数値のみ・非空白', () => {
  const s = makeDbSheet();
  assert.equal(calc(`=DCOUNT(${DB},"Age",E1:E2)`, s), 3);
  assert.equal(calc(`=DCOUNTA(${DB},"Name",E1:E2)`, s), 3);
  assert.equal(calc(`=DCOUNT(${DB},"Age",Q1:Q2)`, s), 2); // Age = 25
});

test('DAVERAGE / DMAX / DMIN', () => {
  const s = makeDbSheet();
  assert.equal(calc(`=DAVERAGE(${DB},"Score",E1:E2)`, s), 91); // 273/3
  assert.equal(calc(`=DMAX(${DB},"Score",E1:E2)`, s), 95);
  assert.equal(calc(`=DMIN(${DB},"Score",E1:E2)`, s), 88);
  assert.equal(ERROR_CODE(calc(`=DAVERAGE(${DB},"Score",J1:J2)`, s)), '#DIV/0!');
  assert.equal(calc(`=DMAX(${DB},"Score",J1:J2)`, s), 0); // 一致なし
  assert.equal(calc(`=DMIN(${DB},"Score",J1:J2)`, s), 0);
});

test('DPRODUCT: 一致レコードの積', () => {
  const s = makeDbSheet();
  assert.equal(calc(`=DPRODUCT(${DB},"Age",F1:F2)`, s), 1000); // 25*40
  assert.equal(calc(`=DPRODUCT(${DB},"Age",J1:J2)`, s), 0); // 一致なし
});

test('DGET: 1 件のみ値、0 件・複数件は #VALUE!', () => {
  const s = makeDbSheet();
  assert.equal(calc(`=DGET(${DB},"Name",I1:I2)`, s), 'Bob'); // Score>90 は 1 件
  assert.equal(ERROR_CODE(calc(`=DGET(${DB},"Name",F1:F2)`, s)), '#VALUE!'); // Bob 2 件
  assert.equal(ERROR_CODE(calc(`=DGET(${DB},"Name",J1:J2)`, s)), '#VALUE!'); // 0 件
});

test('複数行の条件は OR、1 行内の複数列は AND', () => {
  const s = makeDbSheet();
  // G: Age>30 OR Age<26 -> 35,40,25,25
  assert.equal(calc(`=DSUM(${DB},"Score",G1:G3)`, s), 318); // 88+95+75+60
  assert.equal(calc(`=DCOUNT(${DB},"Age",G1:G3)`, s), 4);
  // N:O: Age>28 AND Name=bob -> Bob 40 のみ
  assert.equal(calc(`=DSUM(${DB},"Score",N1:O2)`, s), 95);
});

test('テキスト条件: 大文字小文字無視・ワイルドカード・<>', () => {
  const s = makeDbSheet();
  assert.equal(calc(`=DSUM(${DB},"Score",K1:K2)`, s), 178); // ALICE -> Alice+alice
  assert.equal(calc(`=DSUM(${DB},"Score",H1:H2)`, s), 178); // A*
  assert.equal(calc(`=DCOUNT(${DB},"Age",R1:R2)`, s), 3); // Name <> bob
});

test('空の条件セルは任意、見出しのみは全レコード', () => {
  const s = makeDbSheet();
  assert.equal(calc(`=DSUM(${DB},"Score",L1:L2)`, s), 408); // 全合計
  assert.equal(calc(`=DSUM(${DB},"Score",M1:M2)`, s), 408);
  assert.equal(calc(`=DCOUNT(${DB},"Age",M1:M2)`, s), 5);
});

test('不正なフィールド・条件見出しは #VALUE!', () => {
  const s = makeDbSheet();
  assert.equal(ERROR_CODE(calc(`=DSUM(${DB},"Nope",E1:E2)`, s)), '#VALUE!');
  assert.equal(ERROR_CODE(calc(`=DSUM(${DB},4,E1:E2)`, s)), '#VALUE!');
  assert.equal(ERROR_CODE(calc(`=DSUM(${DB},"Score",P1:P2)`, s)), '#VALUE!');
  assert.equal(ERROR_CODE(calc('=DSUM(1,"Score",E1:E2)', s)), '#VALUE!'); // database が範囲でない
});
