import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { DATE3_FUNCTIONS } from '../src/functions/date3.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、既存関数に date3 を足したマップをテスト側で作る。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map([
  ...FUNCTIONS,
  ...Object.entries(DATE3_FUNCTIONS),
]);

function xl(formula: string, sheet?: Sheet) {
  return recalc(formula, sheet ?? new Sheet(), ALL);
}

function errCode(formula: string): string | undefined {
  const v = xl(formula);
  return v instanceof XlError ? v.code : undefined;
}

function near(actual: unknown, expected: number, eps = 1e-9) {
  assert.equal(typeof actual, 'number');
  assert.ok(
    Math.abs((actual as number) - expected) <= eps,
    `expected ${expected}, got ${String(actual)}`,
  );
}

test('DATE3_FUNCTIONS: 全関数が登録されている', () => {
  const keys = Object.keys(DATE3_FUNCTIONS).sort();
  assert.deepEqual(keys, [
    'DAYS360', 'HOUR', 'ISOWEEKNUM', 'MINUTE', 'NETWORKDAYS.INTL', 'SECOND',
    'TIME', 'TIMEVALUE', 'WORKDAY.INTL', 'YEARFRAC',
  ]);
});

test('ISOWEEKNUM: ISO 8601 の週番号', () => {
  assert.equal(xl('=ISOWEEKNUM(DATE(2024,1,1))'), 1);
  assert.equal(xl('=ISOWEEKNUM(DATE(2021,1,1))'), 53); // 金曜 → 2020 年の第 53 週
  assert.equal(xl('=ISOWEEKNUM(DATE(2020,12,31))'), 53);
  assert.equal(xl('=ISOWEEKNUM(DATE(2023,1,1))'), 52); // 日曜 → 2022 年の第 52 週
  assert.equal(xl('=ISOWEEKNUM(DATE(2024,12,30))'), 1); // 月曜 → 2025 年の第 1 週
  assert.equal(xl('=ISOWEEKNUM(DATE(2019,12,30))'), 1);
  assert.equal(xl('=ISOWEEKNUM(DATE(2024,6,1))'), 22);
  assert.equal(xl('=ISOWEEKNUM(DATE(1900,1,1))'), 1);
  assert.equal(errCode('=ISOWEEKNUM(-1)'), '#NUM!');
});

test('WORKDAY.INTL: 既定の週末 (土日)', () => {
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),1)'), xl('=DATE(2024,1,2)'));
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,5),1)'), xl('=DATE(2024,1,8)')); // 金 → 月
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),20)'), xl('=DATE(2024,1,29)'));
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),20,1,DATE(2024,1,15))'), xl('=DATE(2024,1,30)'));
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,31),-1)'), xl('=DATE(2024,1,30)'));
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),0)'), xl('=DATE(2024,1,1)'));
  // 空引数は既定の週末
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),1,)'), xl('=DATE(2024,1,2)'));
});

test('WORKDAY.INTL: weekend の数値コードと文字列', () => {
  // 11 = 日曜のみ: 土曜は稼働日
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),5,11)'), xl('=DATE(2024,1,6)'));
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),6,11)'), xl('=DATE(2024,1,8)')); // 日曜を飛ばす
  // 17 = 土曜のみ
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,5),1,17)'), xl('=DATE(2024,1,7)')); // 金 5 + 1 → 土 6 は週末 → 日 7
  // 2 = 日曜+月曜
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,5),1,2)'), xl('=DATE(2024,1,6)'));
  // 文字列 0000011 = 土日
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),1,"0000011")'), xl('=DATE(2024,1,2)'));
  // 文字列 1000000 = 月曜のみ週末
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,1),1,"1000000")'), xl('=DATE(2024,1,2)'));
  // 祝日が週末でも 1 回だけ飛ばす
  assert.equal(xl('=WORKDAY.INTL(DATE(2024,1,5),1,1,DATE(2024,1,8))'), xl('=DATE(2024,1,9)'));
  assert.equal(errCode('=WORKDAY.INTL(DATE(2024,1,1),1,8)'), '#NUM!');
  assert.equal(errCode('=WORKDAY.INTL(DATE(2024,1,1),1,"000011")'), '#VALUE!');
  assert.equal(errCode('=WORKDAY.INTL(DATE(2024,1,1),1,"0000012")'), '#VALUE!');
});

test('NETWORKDAYS.INTL: 既定の週末 (土日)', () => {
  const s = 'DATE(2024,1,1)';
  const e = 'DATE(2024,1,31)';
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e})`), 23);
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},1,DATE(2024,1,1))`), 22);
  assert.equal(xl(`=NETWORKDAYS.INTL(${e},${s})`), -23); // 逆順は負値
  // 土曜の祝日は二重に引かない
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},1,DATE(2024,1,6))`), 23);
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},"0000011")`), 23);
});

test('NETWORKDAYS.INTL: weekend の数値コードと文字列', () => {
  const s = 'DATE(2024,1,1)';
  const e = 'DATE(2024,1,31)';
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},11)`), 27); // 日曜のみ
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},17)`), 27); // 土曜のみ
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},2)`), 22);  // 日曜+月曜
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},7)`), 23);  // 金+土
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},"1000000")`), 26); // 月曜のみ週末
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},"1111111")`), 0);
  // 祝日が範囲外なら無視
  assert.equal(xl(`=NETWORKDAYS.INTL(${s},${e},1,DATE(2024,2,1))`), 23);
  assert.equal(errCode(`=NETWORKDAYS.INTL(${s},${e},0)`), '#NUM!');
  assert.equal(errCode(`=NETWORKDAYS.INTL(${s},${e},"111111")`), '#VALUE!');
});

test('NETWORKDAYS.INTL: 範囲の祝日 (シート参照)', () => {
  const sheet = new Sheet();
  sheet.set('A1', xl('=DATE(2024,1,1)'));
  sheet.set('A2', xl('=DATE(2024,1,2)'));
  assert.equal(
    xl('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),1,A1:A2)', sheet),
    21,
  );
});

test('YEARFRAC: basis 0/2/3/4', () => {
  const s = 'DATE(2024,1,1)';
  const e = 'DATE(2024,7,1)';
  assert.equal(xl(`=YEARFRAC(${s},${e})`), 0.5); // 既定は basis 0
  assert.equal(xl(`=YEARFRAC(${s},${e},0)`), 0.5);
  near(xl(`=YEARFRAC(${s},${e},2)`), 182 / 360);
  near(xl(`=YEARFRAC(${s},${e},3)`), 182 / 365);
  assert.equal(xl(`=YEARFRAC(${s},${e},4)`), 0.5);
  near(xl(`=YEARFRAC(${e},${s},2)`), -182 / 360); // 逆順は負値
  assert.equal(errCode(`=YEARFRAC(${s},${e},5)`), '#NUM!');
});

test('YEARFRAC: basis 1 (実際/実際)', () => {
  near(xl('=YEARFRAC(DATE(2024,1,1),DATE(2024,7,1),1)'), 182 / 366);
  near(xl('=YEARFRAC(DATE(2023,1,1),DATE(2024,1,1),1)'), 1); // 365/365
  near(xl('=YEARFRAC(DATE(2024,1,1),DATE(2025,1,1),1)'), 1); // 366/366
  // 複数年は対象年の平均日数が分母
  near(xl('=YEARFRAC(DATE(2022,6,1),DATE(2024,6,1),1)'), 731 / ((365 + 365 + 366) / 3));
});

test('DAYS360: US 法と欧州法', () => {
  assert.equal(xl('=DAYS360(DATE(2024,1,1),DATE(2025,1,1))'), 360);
  assert.equal(xl('=DAYS360(DATE(2024,1,30),DATE(2024,2,1))'), 1);
  assert.equal(xl('=DAYS360(DATE(2024,1,31),DATE(2024,3,31))'), 60);
  // 開始日 29 日 (30 未満) で終了日が 31 日: US は 31 のまま、欧州は 30 に丸める
  assert.equal(xl('=DAYS360(DATE(2024,1,29),DATE(2024,3,31))'), 62);
  assert.equal(xl('=DAYS360(DATE(2024,1,29),DATE(2024,3,31),TRUE)'), 61);
  assert.equal(xl('=DAYS360(DATE(2024,1,31),DATE(2024,2,29),TRUE)'), 29);
});

test('TIME: 時分秒 → シリアルの時刻部分', () => {
  near(xl('=TIME(14,30,0)'), 52200 / 86400);
  near(xl('=TIME(25,0,0)'), 1 / 24); // 24 時間で折り返す
  near(xl('=TIME(0,90,0)'), 5400 / 86400);
  assert.equal(xl('=TIME(0,0,0)'), 0);
  near(xl('=TIME(23,59,59)'), 86399 / 86400);
  assert.equal(errCode('=TIME(-1,0,0)'), '#NUM!');
});

test('HOUR/MINUTE/SECOND: 時刻の分解', () => {
  assert.equal(xl('=HOUR(TIME(14,30,45))'), 14);
  assert.equal(xl('=MINUTE(TIME(14,30,45))'), 30);
  assert.equal(xl('=SECOND(TIME(14,30,45))'), 45);
  assert.equal(xl('=HOUR(0.5)'), 12);
  assert.equal(xl('=MINUTE(0.5)'), 0);
  // 日付部分は無視される
  assert.equal(xl('=HOUR(DATE(2024,1,1)+TIME(9,15,30))'), 9);
  assert.equal(xl('=MINUTE(DATE(2024,1,1)+TIME(9,15,30))'), 15);
  assert.equal(xl('=SECOND(DATE(2024,1,1)+TIME(9,15,30))'), 30);
  assert.equal(errCode('=HOUR(-0.1)'), '#NUM!');
});

test('TIMEVALUE: 時刻文字列 → シリアル', () => {
  near(xl('=TIMEVALUE("14:30:00")'), 52200 / 86400);
  near(xl('=TIMEVALUE("2:30 PM")'), 52200 / 86400);
  assert.equal(xl('=TIMEVALUE("12:00 AM")'), 0);
  near(xl('=TIMEVALUE("12:30:15")'), (12 * 3600 + 30 * 60 + 15) / 86400);
  near(xl('=TIMEVALUE("1:2:3.5")'), 3723.5 / 86400);
  assert.equal(errCode('=TIMEVALUE("abc")'), '#VALUE!');
  assert.equal(errCode('=TIMEVALUE("25:00")'), '#VALUE!');
  assert.equal(errCode('=TIMEVALUE(0.5)'), '#VALUE!');
});
