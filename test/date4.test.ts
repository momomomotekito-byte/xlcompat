import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { DATE4_FUNCTIONS } from '../src/functions/date4.ts';
import { dateToSerial } from '../src/functions/date.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、既存関数に date4 を足したマップをテスト側で作る。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map([
  ...FUNCTIONS,
  ...Object.entries(DATE4_FUNCTIONS),
]);

function xl(formula: string, sheet?: Sheet) {
  return recalc(formula, sheet ?? new Sheet(), ALL);
}

function errCode(formula: string, sheet?: Sheet): string | undefined {
  const v = xl(formula, sheet);
  return v instanceof XlError ? v.code : undefined;
}

function near(actual: unknown, expected: number, eps = 1e-9) {
  assert.equal(typeof actual, 'number');
  assert.ok(
    Math.abs((actual as number) - expected) <= eps,
    `expected ${expected}, got ${String(actual)}`,
  );
}

/** A1:C3 に 1..9 を行優先で入れたシート (A1=1, B1=2, C1=3, A2=4, …) */
function grid(): Sheet {
  const sheet = new Sheet();
  let n = 1;
  for (let r = 1; r <= 3; r++) {
    for (const col of ['A', 'B', 'C']) {
      sheet.set(`${col}${r}`, n++);
    }
  }
  return sheet;
}

test('DATE4_FUNCTIONS: 全関数が登録されている', () => {
  assert.deepEqual(Object.keys(DATE4_FUNCTIONS).sort(), ['DATEVALUE', 'NOW', 'OFFSET', 'TODAY']);
});

/* ------------------------------------------------------------------ */
/* DATEVALUE                                                           */
/* ------------------------------------------------------------------ */

test('DATEVALUE: 区切り文字と並び順の各形式', () => {
  assert.equal(xl('=DATEVALUE("2024-01-15")'), xl('=DATE(2024,1,15)'));
  assert.equal(xl('=DATEVALUE("2024/1/15")'), xl('=DATE(2024,1,15)'));
  assert.equal(xl('=DATEVALUE("1/15/2024")'), xl('=DATE(2024,1,15)'));
  assert.equal(xl('=DATEVALUE("15/1/2024")'), xl('=DATE(2024,1,15)')); // 1 つ目が 12 超なら D/M/Y
  assert.equal(xl('=DATEVALUE("2024.1.15")'), xl('=DATE(2024,1,15)'));
  assert.equal(xl('=DATEVALUE("15.1.2024")'), xl('=DATE(2024,1,15)'));
  // 空白区切りも数値 3 連として解釈する
  assert.equal(xl('=DATEVALUE("2024 1 15")'), xl('=DATE(2024,1,15)'));
});

test('DATEVALUE: 月名を含む形式', () => {
  assert.equal(xl('=DATEVALUE("15-Jan-2024")'), xl('=DATE(2024,1,15)'));
  assert.equal(xl('=DATEVALUE("15 January 2024")'), xl('=DATE(2024,1,15)'));
  assert.equal(xl('=DATEVALUE("Jan 15, 2024")'), xl('=DATE(2024,1,15)'));
  assert.equal(xl('=DATEVALUE("September 3, 2021")'), xl('=DATE(2021,9,3)'));
  assert.equal(xl('=DATEVALUE("29-Feb-2024")'), xl('=DATE(2024,2,29)'));
});

test('DATEVALUE: 2 桁年の扱い (0-29 → 2000 年代, 30-99 → 1900 年代)', () => {
  assert.equal(xl('=DATEVALUE("1/2/24")'), xl('=DATE(2024,1,2)'));
  assert.equal(xl('=DATEVALUE("1/2/99")'), xl('=DATE(1999,1,2)'));
  assert.equal(xl('=DATEVALUE("1/2/30")'), xl('=DATE(1930,1,2)'));
});

test('DATEVALUE: 時刻部分は加算する', () => {
  near(xl('=DATEVALUE("2024-01-15 12:30")'), xl('=DATE(2024,1,15)') as number + 12.5 / 24);
  near(xl('=DATEVALUE("2024-01-15 2:30 PM")'), xl('=DATE(2024,1,15)') as number + 14.5 / 24);
  near(xl('=DATEVALUE("1/15/2024 00:00:01")'), xl('=DATE(2024,1,15)') as number + 1 / 86400);
});

test('DATEVALUE: 不正な入力は #VALUE!', () => {
  assert.equal(errCode('=DATEVALUE("abc")'), '#VALUE!');
  assert.equal(errCode('=DATEVALUE("")'), '#VALUE!');
  assert.equal(errCode('=DATEVALUE("2024-02-30")'), '#VALUE!');
  assert.equal(errCode('=DATEVALUE("2024-13-01")'), '#VALUE!');
  assert.equal(errCode('=DATEVALUE("2024-01-00")'), '#VALUE!');
  assert.equal(errCode('=DATEVALUE("2024-01")'), '#VALUE!');
  assert.equal(errCode('=DATEVALUE("Foo-15-2024")'), '#VALUE!');
  assert.equal(errCode('=DATEVALUE("1899-12-31")'), '#VALUE!'); // 1900 年より前
  assert.equal(errCode('=DATEVALUE("2024-01-15 25:00")'), '#VALUE!');
  // 数値・真偽値は受け付けない
  assert.equal(errCode('=DATEVALUE(45000)'), '#VALUE!');
  assert.equal(errCode('=DATEVALUE(TRUE)'), '#VALUE!');
  // エラー値はそのまま伝播する
  assert.equal(errCode('=DATEVALUE(1/0)'), '#DIV/0!');
});

/* ------------------------------------------------------------------ */
/* NOW / TODAY                                                         */
/* ------------------------------------------------------------------ */

test('NOW/TODAY: 現在日時のシリアル値 (範囲検証)', () => {
  const now = xl('=NOW()');
  const today = xl('=TODAY()');
  assert.equal(typeof now, 'number');
  assert.equal(typeof today, 'number');
  assert.equal(today, Math.floor(today as number)); // TODAY は整数
  assert.ok((now as number) >= (today as number));
  assert.ok((now as number) < (today as number) + 2); // 日境界をまたいでも許容
  assert.ok((today as number) > xl('=DATE(2024,1,1)')); // 2024 年より後

  // テスト実行時のローカル日付と一致する
  const d = new Date();
  const expected = dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate());
  assert.ok(Math.abs((today as number) - expected) <= 1);
});

/* ------------------------------------------------------------------ */
/* OFFSET                                                              */
/* ------------------------------------------------------------------ */

test('OFFSET: 範囲内の相対移動', () => {
  const s = grid();
  assert.equal(xl('=OFFSET(A1:C3,0,0)', s), 1);
  assert.equal(xl('=OFFSET(A1:C3,1,1,1,1)', s), 5);
  assert.equal(xl('=OFFSET(A1:C3,2,0,1,3)', s), 7);
  assert.equal(xl('=OFFSET(A1:C3,0,2,3,1)', s), 3);
  // 範囲を受け取る関数と組み合わせる
  assert.equal(xl('=SUM(OFFSET(A1:C3,1,1,2,2))', s), 5 + 6 + 8 + 9);
  assert.equal(xl('=SUM(OFFSET(A1:C3,0,1,3,2))', s), 2 + 3 + 5 + 6 + 8 + 9);
  // 行列入れ替え的な取得 (1 行)
  assert.equal(xl('=SUM(OFFSET(A1:C3,2,0,1,2))', s), 7 + 8);
});

test('OFFSET: 正方向のはみ出しは値を返し、負の移動・サイズ 0 は #REF!', () => {
  const s = grid();
  // シート内で正方向にはみ出すのは有効 (未設定セルは null)
  assert.equal(xl('=OFFSET(A1:C3,3,0,1,1)', s), null);
  assert.equal(xl('=OFFSET(A1:C3,0,3,1,1)', s), null);
  assert.equal(xl('=OFFSET(A1:C3,0,0,4,1)', s), 1);
  assert.equal(xl('=OFFSET(A1:C3,0,0,1,4)', s), 1);
  // height/width を省略すると reference と同じサイズ
  assert.equal(xl('=OFFSET(A1:C3,1,0)', s), 4);

  // 負の移動・サイズ 0 は範囲として成立しない
  assert.equal(errCode('=OFFSET(A1:C3,-1,0,1,1)', s), '#REF!');
  assert.equal(errCode('=OFFSET(A1:C3,0,-1,1,1)', s), '#REF!');
  assert.equal(errCode('=OFFSET(A1:C3,0,0,0,1)', s), '#REF!');
  assert.equal(errCode('=OFFSET(A1:C3,0,0,1,0)', s), '#REF!');
});

test('OFFSET: 単一セル参照と既定サイズ', () => {
  const sheet = new Sheet();
  sheet.set('A1', 42);
  assert.equal(xl('=OFFSET(A1,0,0)', sheet), 42);
  assert.equal(xl('=OFFSET(A1,0,0,1,1)', sheet), 42);
  // 未設定セルへの移動は null
  assert.equal(xl('=OFFSET(A1,1,0)', sheet), null);
  assert.equal(xl('=OFFSET(A1,0,1)', sheet), null);
});

test('OFFSET: 引数のエラー伝播と省略', () => {
  const s = grid();
  assert.equal(errCode('=OFFSET(A1:C3,1/0,0)', s), '#DIV/0!');
  assert.equal(errCode('=OFFSET(A1:C3,0,1/0)', s), '#DIV/0!');
  assert.equal(errCode('=OFFSET(A1:C3,0,0,1/0,1)', s), '#DIV/0!');
  // rows/cols を省略すると 0 扱い
  assert.equal(xl('=OFFSET(A1:C3,,)', s), 1);
});
