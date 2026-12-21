import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { TEXT4_FUNCTIONS } from '../src/functions/text4.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、既存関数に text4 を足したマップをテスト側で作る。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map([
  ...FUNCTIONS,
  ...Object.entries(TEXT4_FUNCTIONS),
]);

function xl(formula: string, sheet?: Sheet) {
  return recalc(formula, sheet ?? new Sheet(), ALL);
}

function errCode(formula: string): string | undefined {
  const v = xl(formula);
  return v instanceof XlError ? v.code : undefined;
}

function approx(actual: unknown, expected: number, tol = 1e-4): void {
  assert.equal(typeof actual, 'number');
  assert.ok(
    Math.abs((actual as number) - expected) <= tol,
    `expected ${expected} ± ${tol}, got ${actual}`,
  );
}

/* ------------------------------------------------------------------ */
/* バイト単位の文字列関数                                              */
/* ------------------------------------------------------------------ */

test('LENB: 半角 1 バイト・全角 2 バイト', () => {
  assert.equal(xl('=LENB("abc")'), 3);
  assert.equal(xl('=LENB("あいう")'), 6);
  assert.equal(xl('=LENB("Aあ")'), 3);
  assert.equal(xl('=LENB("")'), 0);
  assert.equal(xl('=LENB(123)'), 3);
  // 半角カナは 1 バイト
  assert.equal(xl('=LENB("ｱｲ")'), 2);
});

test('LEFTB: 左からバイト数で切り出す (端数は空白埋め)', () => {
  assert.equal(xl('=LEFTB("abcdef",3)'), 'abc');
  assert.equal(xl('=LEFTB("あいう",4)'), 'あい');
  assert.equal(xl('=LEFTB("あいう",5)'), 'あい ');
  assert.equal(xl('=LEFTB("あいう",10)'), 'あいう');
  assert.equal(xl('=LEFTB("あいう",0)'), '');
  assert.equal(xl('=LEFTB("abc")'), 'a');
});

test('RIGHTB: 右からバイト数で切り出す (端数は空白埋め)', () => {
  assert.equal(xl('=RIGHTB("abcdef",3)'), 'def');
  assert.equal(xl('=RIGHTB("あいうえお",4)'), 'えお');
  assert.equal(xl('=RIGHTB("あいうえお",5)'), ' えお');
  assert.equal(xl('=RIGHTB("あいう",0)'), '');
  assert.equal(xl('=RIGHTB("abc")'), 'c');
});

test('MIDB: 開始バイト位置とバイト数', () => {
  assert.equal(xl('=MIDB("あいうえお",3,4)'), 'いう');
  assert.equal(xl('=MIDB("abcdef",2,3)'), 'bcd');
  // 文字の途中から始まるとその端数は空白になる
  assert.equal(xl('=MIDB("あいうえお",2,2)'), '  ');
  assert.equal(xl('=MIDB("あいう",10,2)'), '');
  assert.equal(errCode('=MIDB("あいう",0,2)'), '#VALUE!');
  assert.equal(errCode('=MIDB("あいう",1,-1)'), '#VALUE!');
});

test('FINDB / SEARCHB: バイト位置で検索', () => {
  assert.equal(xl('=FINDB("b","abc")'), 2);
  assert.equal(xl('=FINDB("う","あいう")'), 5);
  assert.equal(xl('=FINDB("い","あいい")'), 3);
  assert.equal(xl('=FINDB("い","あいい",4)'), 5);
  assert.equal(errCode('=FINDB("x","abc")'), '#VALUE!');
  assert.equal(errCode('=FINDB("a","abc",0)'), '#VALUE!');
  // SEARCHB は大文字小文字を区別しない
  assert.equal(xl('=SEARCHB("B","abc")'), 2);
  assert.equal(xl('=SEARCHB("い","あいう")'), 3);
  assert.equal(errCode('=SEARCHB("x","abc")'), '#VALUE!');
});

test('REPLACEB: バイト範囲を置換', () => {
  assert.equal(xl('=REPLACEB("abcdef",2,3,"XY")'), 'aXYef');
  assert.equal(xl('=REPLACEB("あいう",3,2,"X")'), 'あXう');
  assert.equal(xl('=REPLACEB("あいう",1,2,"X")'), 'Xいう');
  assert.equal(xl('=REPLACEB("abc",10,2,"X")'), 'abcX');
  assert.equal(errCode('=REPLACEB("abc",0,1,"X")'), '#VALUE!');
});

/* ------------------------------------------------------------------ */
/* 旧互換名: 正規分布                                                  */
/* ------------------------------------------------------------------ */

test('NORMSDIST / NORMSINV', () => {
  approx(xl('=NORMSDIST(0)'), 0.5);
  approx(xl('=NORMSDIST(1.96)'), 0.975, 1e-3);
  approx(xl('=NORMSINV(0.975)'), 1.95996, 1e-3);
  approx(xl('=NORMSINV(0.5)'), 0, 1e-9);
  assert.equal(errCode('=NORMSINV(0)'), '#NUM!');
  assert.equal(errCode('=NORMSINV(1)'), '#NUM!');
});

test('NORMDIST / NORMINV', () => {
  approx(xl('=NORMDIST(0,0,1,TRUE)'), 0.5);
  approx(xl('=NORMDIST(0,0,1,FALSE)'), 0.398942, 1e-5);
  approx(xl('=NORMINV(0.5,10,2)'), 10, 1e-9);
  assert.equal(errCode('=NORMDIST(0,0,0,TRUE)'), '#NUM!');
  assert.equal(errCode('=NORMINV(0,0,1)'), '#NUM!');
});

/* ------------------------------------------------------------------ */
/* 旧互換名: 指数・ポアソン・二項                                       */
/* ------------------------------------------------------------------ */

test('EXPONDIST', () => {
  approx(xl('=EXPONDIST(1,1,TRUE)'), 0.632121, 1e-5);
  approx(xl('=EXPONDIST(1,1,FALSE)'), 0.367879, 1e-5);
  assert.equal(errCode('=EXPONDIST(-1,1,TRUE)'), '#NUM!');
});

test('POISSON', () => {
  approx(xl('=POISSON(2,2,FALSE)'), 0.270671, 1e-5);
  approx(xl('=POISSON(2,2,TRUE)'), 0.676676, 1e-5);
  assert.equal(errCode('=POISSON(-1,2,TRUE)'), '#NUM!');
});

test('BINOMDIST', () => {
  approx(xl('=BINOMDIST(2,10,0.5,FALSE)'), 0.043945, 1e-5);
  approx(xl('=BINOMDIST(2,10,0.5,TRUE)'), 0.054688, 1e-5);
  assert.equal(errCode('=BINOMDIST(11,10,0.5,TRUE)'), '#NUM!');
});

/* ------------------------------------------------------------------ */
/* 旧互換名: ベータ・カイ二乗・F・t                                    */
/* ------------------------------------------------------------------ */

test('BETADIST / BETAINV', () => {
  approx(xl('=BETADIST(0.5,2,2)'), 0.5);
  approx(xl('=BETADIST(2,2,2,0,4)'), 0.5);
  approx(xl('=BETAINV(0.5,2,2)'), 0.5, 1e-6);
  assert.equal(errCode('=BETADIST(2,2,2,0,1)'), '#NUM!');
  assert.equal(errCode('=BETAINV(0,2,2)'), '#NUM!');
});

test('CHIDIST / CHIINV', () => {
  approx(xl('=CHIDIST(3.8414588,1)'), 0.05, 1e-4);
  approx(xl('=CHIINV(0.05,1)'), 3.84146, 1e-3);
  assert.equal(errCode('=CHIDIST(-1,1)'), '#NUM!');
  assert.equal(errCode('=CHIINV(1.5,1)'), '#NUM!');
});

test('FDIST / FINV', () => {
  approx(xl('=FDIST(4.9646,1,10)'), 0.05, 1e-4);
  approx(xl('=FINV(0.05,1,10)'), 4.9646, 1e-2);
  assert.equal(errCode('=FDIST(-1,1,10)'), '#NUM!');
  assert.equal(errCode('=FINV(0,1,10)'), '#NUM!');
});

test('TDIST / TINV', () => {
  approx(xl('=TDIST(2,10,1)'), 0.036694, 1e-4);
  approx(xl('=TDIST(2,10,2)'), 0.073388, 1e-4);
  approx(xl('=TINV(0.05,10)'), 2.22814, 1e-3);
  assert.equal(errCode('=TDIST(-1,10,1)'), '#NUM!');
  assert.equal(errCode('=TDIST(1,10,3)'), '#NUM!');
  assert.equal(errCode('=TINV(0,10)'), '#NUM!');
});

/* ------------------------------------------------------------------ */
/* 旧互換名: ガンマ・対数正規・超幾何・負の二項・ワイブル・信頼区間    */
/* ------------------------------------------------------------------ */

test('GAMMADIST / GAMMAINV', () => {
  approx(xl('=GAMMADIST(2,1,1,TRUE)'), 1 - Math.exp(-2), 1e-6);
  approx(xl('=GAMMAINV(0.864665,1,1)'), 2, 1e-3);
  assert.equal(errCode('=GAMMADIST(-1,1,1,TRUE)'), '#NUM!');
  assert.equal(errCode('=GAMMAINV(1,1,1)'), '#NUM!');
});

test('LOGNORMDIST / LOGINV', () => {
  approx(xl('=LOGNORMDIST(2,0,1)'), 0.755891, 1e-4);
  approx(xl('=LOGINV(0.5,0,1)'), 1, 1e-9);
  assert.equal(errCode('=LOGNORMDIST(0,0,1)'), '#NUM!');
  assert.equal(errCode('=LOGINV(0,0,1)'), '#NUM!');
});

test('HYPGEOMDIST / NEGBINOMDIST / WEIBULL', () => {
  approx(xl('=HYPGEOMDIST(1,4,8,20)'), 0.363262, 1e-5);
  approx(xl('=NEGBINOMDIST(10,5,0.25)'), 0.055048, 1e-5);
  approx(xl('=WEIBULL(2,2,2,TRUE)'), 0.632121, 1e-5);
  approx(xl('=WEIBULL(2,2,2,FALSE)'), 0.367879, 1e-5);
  assert.equal(errCode('=HYPGEOMDIST(9,4,8,20)'), '#NUM!');
  assert.equal(errCode('=NEGBINOMDIST(-1,5,0.25)'), '#NUM!');
});

test('CONFIDENCE', () => {
  approx(xl('=CONFIDENCE(0.05,1,100)'), 0.195996, 1e-5);
  assert.equal(errCode('=CONFIDENCE(0,1,100)'), '#NUM!');
  assert.equal(errCode('=CONFIDENCE(0.05,1,0)'), '#NUM!');
});
