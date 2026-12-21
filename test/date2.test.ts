import { test } from 'node:test';
import assert from 'node:assert/strict';
import { recalc, Sheet, FUNCTIONS, XlError } from '../src/index.ts';
import { DATE2_FUNCTIONS } from '../src/functions/date2.ts';
import type { FunctionImpl } from '../src/evaluator.ts';

// index.ts は編集しないので、既存関数に date2 を足したマップをテスト側で作る。
const ALL: ReadonlyMap<string, FunctionImpl> = new Map([
  ...FUNCTIONS,
  ...Object.entries(DATE2_FUNCTIONS),
]);

function xl(formula: string, sheet?: Sheet) {
  return recalc(formula, sheet ?? new Sheet(), ALL);
}

function errCode(formula: string): string | undefined {
  const v = xl(formula);
  return v instanceof XlError ? v.code : undefined;
}

test('EDATE: 月加算と月末クランプ', () => {
  assert.equal(xl('=EDATE(DATE(2024,1,31),1)'), xl('=DATE(2024,2,29)'));
  assert.equal(xl('=EDATE(DATE(2024,3,31),-1)'), xl('=DATE(2024,2,29)'));
  assert.equal(xl('=EDATE(DATE(2024,1,15),12)'), xl('=DATE(2025,1,15)'));
  assert.equal(xl('=EDATE(DATE(2024,1,31),0)'), xl('=DATE(2024,1,31)'));
  // 1900 年 2 月はうるう年バグで 29 日
  assert.equal(xl('=EDATE(DATE(1900,1,31),1)'), xl('=DATE(1900,2,29)'));
});

test('EOMONTH: その月の末日', () => {
  assert.equal(xl('=EOMONTH(DATE(2024,1,15),0)'), xl('=DATE(2024,1,31)'));
  assert.equal(xl('=EOMONTH(DATE(2024,1,15),1)'), xl('=DATE(2024,2,29)'));
  assert.equal(xl('=EOMONTH(DATE(2024,3,1),-1)'), xl('=DATE(2024,2,29)'));
  assert.equal(xl('=EOMONTH(DATE(1900,1,1),0)'), 31);
  assert.equal(xl('=EOMONTH(DATE(1900,1,1),1)'), 60);
});

test('WEEKDAY: type 1/2/3', () => {
  assert.equal(xl('=WEEKDAY(DATE(2024,1,1))'), 2); // 月曜
  assert.equal(xl('=WEEKDAY(DATE(2024,1,1),1)'), 2);
  assert.equal(xl('=WEEKDAY(DATE(2024,1,1),2)'), 1);
  assert.equal(xl('=WEEKDAY(DATE(2024,1,1),3)'), 0);
  assert.equal(xl('=WEEKDAY(DATE(2024,1,7))'), 1); // 日曜
  assert.equal(xl('=WEEKDAY(DATE(2024,1,7),2)'), 7);
  assert.equal(xl('=WEEKDAY(DATE(2024,1,7),3)'), 6);
  assert.equal(xl('=WEEKDAY(1)'), 1); // Excel の 1900 年バグ挙動
  assert.equal(errCode('=WEEKDAY(1,4)'), '#NUM!');
});

test('WEEKNUM: type 1/2', () => {
  assert.equal(xl('=WEEKNUM(DATE(2024,1,1))'), 1);
  assert.equal(xl('=WEEKNUM(DATE(2024,1,7),1)'), 2);
  assert.equal(xl('=WEEKNUM(DATE(2024,1,7),2)'), 1);
  assert.equal(xl('=WEEKNUM(DATE(2024,1,8),2)'), 2);
  assert.equal(xl('=WEEKNUM(DATE(2020,12,31),1)'), 53);
  assert.equal(errCode('=WEEKNUM(DATE(2024,1,1),3)'), '#NUM!');
});

test('DATEDIF: Y/M/D/MD/YM/YD', () => {
  const s = 'DATE(2020,1,15)';
  const e = 'DATE(2023,4,20)';
  assert.equal(xl(`=DATEDIF(${s},${e},"Y")`), 3);
  assert.equal(xl(`=DATEDIF(${s},${e},"M")`), 39);
  assert.equal(xl(`=DATEDIF(${s},${e},"D")`), xl(`=${e}-${s}`));
  assert.equal(xl(`=DATEDIF(${s},${e},"MD")`), 5);
  assert.equal(xl(`=DATEDIF(${s},${e},"YM")`), 3);
  assert.equal(xl(`=DATEDIF(${s},${e},"YD")`), xl(`=${e}-DATE(2023,1,15)`));
  assert.equal(xl(`=DATEDIF(${s},${s},"D")`), 0);
  assert.equal(xl(`=DATEDIF(${s},${e},"y")`), 3); // 小文字も可
  assert.equal(errCode(`=DATEDIF(${e},${s},"D")`), '#NUM!');
  assert.equal(errCode(`=DATEDIF(${s},${e},"X")`), '#NUM!');
});

test('DAYS: 日数差', () => {
  assert.equal(xl('=DAYS(DATE(2024,3,1),DATE(2024,2,1))'), 29);
  assert.equal(xl('=DAYS(DATE(2024,2,1),DATE(2024,3,1))'), -29);
  assert.equal(xl('=DAYS(DATE(2024,1,1),DATE(2023,1,1))'), 365);
});

test('NETWORKDAYS: 土日と祝日を除外', () => {
  const s = 'DATE(2024,1,1)';
  const e = 'DATE(2024,1,31)';
  assert.equal(xl(`=NETWORKDAYS(${s},${e})`), 23);
  assert.equal(xl(`=NETWORKDAYS(${s},${e},DATE(2024,1,1))`), 22);
  assert.equal(xl(`=NETWORKDAYS(${e},${s})`), -23); // 逆順は負値
  // 土曜の祝日は二重に引かない
  assert.equal(xl(`=NETWORKDAYS(${s},${e},DATE(2024,1,6))`), 23);

  const sheet = new Sheet();
  sheet.set('A1', xl('=DATE(2024,1,1)'));
  sheet.set('A2', xl('=DATE(2024,1,2)'));
  assert.equal(xl(`=NETWORKDAYS(${s},${e},A1:A2)`, sheet), 21);
});

test('WORKDAY: 稼働日の加減算', () => {
  assert.equal(xl('=WORKDAY(DATE(2024,1,1),1)'), xl('=DATE(2024,1,2)'));
  assert.equal(xl('=WORKDAY(DATE(2024,1,5),1)'), xl('=DATE(2024,1,8)')); // 金 → 月
  assert.equal(xl('=WORKDAY(DATE(2024,1,1),20)'), xl('=DATE(2024,1,29)'));
  assert.equal(xl('=WORKDAY(DATE(2024,1,1),20,DATE(2024,1,15))'), xl('=DATE(2024,1,30)'));
  assert.equal(xl('=WORKDAY(DATE(2024,1,31),-1)'), xl('=DATE(2024,1,30)'));
  assert.equal(xl('=WORKDAY(DATE(2024,1,1),0)'), xl('=DATE(2024,1,1)'));
});
