import { test } from 'node:test';
import assert from 'node:assert/strict';
import { formatValue } from '../src/format.ts';
import { XlError } from '../src/value.ts';

// ---------------------------------------------------------------------------
// 基本の数値書式
// ---------------------------------------------------------------------------

test('数値: 固定小数と桁区切り', () => {
  assert.equal(formatValue(1234.5, '#,##0.00'), '1,234.50');
  assert.equal(formatValue(1234.5, '0'), '1235');
  assert.equal(formatValue(1234.5, '#,##0'), '1,235');
  assert.equal(formatValue(-1234.5, '#,##0.00'), '-1,234.50');
  assert.equal(formatValue(1234567890, '#,##0'), '1,234,567,890');
  assert.equal(formatValue(1234, '0,000'), '1,234');
});

test('数値: 丸め（0.5 は切り上げ、浮動小数誤差を吸収）', () => {
  assert.equal(formatValue(2.675, '0.00'), '2.68');
  assert.equal(formatValue(9.999, '0.00'), '10.00');
  assert.equal(formatValue(0.0001, '0.00'), '0.00');
});

test('数値: # と ? による省略・詰め', () => {
  assert.equal(formatValue(1.5, '0.#'), '1.5');
  assert.equal(formatValue(1, '0.#'), '1.');
  assert.equal(formatValue(0.5, '#.##'), '.5');
  assert.equal(formatValue(0, '#'), '');
  assert.equal(formatValue(0.5, '0.0#'), '0.5');
});

test('数値: 末尾カンマによるスケーリング', () => {
  assert.equal(formatValue(1234567, '#,##0,'), '1,235');
  assert.equal(formatValue(1234567890, '#,##0,,'), '1,235');
});

test('数値: パーセント', () => {
  assert.equal(formatValue(0.5, '0%'), '50%');
  assert.equal(formatValue(0.1234, '0.00%'), '12.34%');
  assert.equal(formatValue(0.5, '#%'), '50%');
});

test('数値: 指数表記', () => {
  assert.equal(formatValue(12345, '0.00E+00'), '1.23E+04');
  assert.equal(formatValue(0.00012, '0.00E+00'), '1.20E-04');
  assert.equal(formatValue(12345, '0.00E00'), '1.23E04');
  assert.equal(formatValue(0, '0.00E+00'), '0.00E+00');
});

test('数値: 分数', () => {
  assert.equal(formatValue(1.5, '# ?/?'), '1 1/2');
  assert.equal(formatValue(0.75, '# ?/?'), ' 3/4');
  assert.equal(formatValue(1.5, '?/?'), '3/2');
  assert.equal(formatValue(0.333, '?/?'), '1/3');
  assert.equal(formatValue(-1.5, '# ?/?'), '-1 1/2');
});

// ---------------------------------------------------------------------------
// セクション（正;負;ゼロ;テキスト）
// ---------------------------------------------------------------------------

test('セクション: 2 セクション（負は括弧）', () => {
  assert.equal(formatValue(-1234.5, '#,##0.00;(#,##0.00)'), '(1,234.50)');
  assert.equal(formatValue(1234.5, '#,##0.00;(#,##0.00)'), '1,234.50');
  assert.equal(formatValue(0, '0.0;-0.0'), '0.0');
});

test('セクション: 3 セクション（ゼロ専用）', () => {
  assert.equal(formatValue(0, '0.0;-0.0;"zero"'), 'zero');
  assert.equal(formatValue(-2.5, '0.0;-0.0;"zero"'), '-2.5');
});

test('セクション: 空のゼロセクションは非表示', () => {
  assert.equal(formatValue(0, '0;-0;;@'), '');
});

test('セクション: 4 セクションのテキスト', () => {
  assert.equal(formatValue('abc', '0;0;0;"<"@">"'), '<abc>');
  assert.equal(formatValue('abc', '0;0;0;0'), 'abc');
});

test('セクション: パーセント付き負セクション', () => {
  assert.equal(formatValue(-0.5, '0%;-0%'), '-50%');
});

// ---------------------------------------------------------------------------
// リテラル・エスケープ・幅・詰め
// ---------------------------------------------------------------------------

test('リテラル: 引用符・バックスラッシュ・通貨', () => {
  assert.equal(formatValue(1234.5, '"$"#,##0.00'), '$1,234.50');
  assert.equal(formatValue(1234.5, '\\$#,##0.00'), '$1,234.50');
  assert.equal(formatValue(12, '"USD "0.00'), 'USD 12.00');
});

test('リテラル: _ は幅スペース、* は詰め文字（幅不明のため無視）', () => {
  assert.equal(formatValue(5, '0_)'), '5 ');
  assert.equal(formatValue(5, '0* '), '5');
});

test('リテラル: 色指定と条件付き書式は無視', () => {
  assert.equal(formatValue(5, '[Red]0.00'), '5.00');
  assert.equal(formatValue(5, '[>=100]0.00'), '5.00');
  assert.equal(formatValue(150, '[>=100]0.0'), '150.0');
});

// ---------------------------------------------------------------------------
// テキスト書式 @
// ---------------------------------------------------------------------------

test('テキスト: @ 置換', () => {
  assert.equal(formatValue('abc', '@'), 'abc');
  assert.equal(formatValue('abc', '"["@"]"'), '[abc]');
  assert.equal(formatValue('abc', '@"!"'), 'abc!');
});

test('テキスト: 数値書式はテキストをそのまま返す', () => {
  assert.equal(formatValue('abc', '0.00'), 'abc');
  assert.equal(formatValue('abc', '0.00;(0.00)'), 'abc');
});

// ---------------------------------------------------------------------------
// 日付・時刻
// ---------------------------------------------------------------------------

test('日付: 基本', () => {
  assert.equal(formatValue(45292, 'yyyy-mm-dd'), '2024-01-01');
  assert.equal(formatValue(45292, 'yy/m/d'), '24/1/1');
});

test('日付: 月・曜日の名前', () => {
  assert.equal(formatValue(45292, 'mmm d, yyyy'), 'Jan 1, 2024');
  assert.equal(formatValue(45292, 'mmmm d, yyyy'), 'January 1, 2024');
  assert.equal(formatValue(45292, 'dddd'), 'Monday');
  assert.equal(formatValue(45292, 'ddd'), 'Mon');
});

test('日付: 時刻', () => {
  assert.equal(formatValue(0.5, 'hh:mm:ss'), '12:00:00');
  assert.equal(formatValue(0.75, 'h:mm AM/PM'), '6:00 PM');
  assert.equal(formatValue(0.25, 'h:mm A/P'), '6:00 A');
});

test('日付: 月と分の判別', () => {
  assert.equal(formatValue(45292.5, 'm/d/yyyy h:mm'), '1/1/2024 12:00');
  assert.equal(formatValue(45292.75, 'yyyy-mm-dd hh:mm'), '2024-01-01 18:00');
  assert.equal(formatValue(0.5, 'mm:ss'), '00:00');
});

test('日付: 秒', () => {
  const serial = (12 * 3600 + 34 * 60 + 56) / 86400;
  assert.equal(formatValue(serial, 'hh:mm:ss'), '12:34:56');
});

test('日付: 1900 年のうるう年バグを再現', () => {
  assert.equal(formatValue(60, 'yyyy-mm-dd'), '1900-02-29');
  assert.equal(formatValue(61, 'yyyy-mm-dd'), '1900-03-01');
});

test('日付: 引用符付きリテラルとの混在', () => {
  assert.equal(formatValue(45292, 'yyyy"年"m"月"d"日"'), '2024年1月1日');
});

// ---------------------------------------------------------------------------
// その他の値
// ---------------------------------------------------------------------------

test('General', () => {
  assert.equal(formatValue(1234.5, 'General'), '1234.5');
  assert.equal(formatValue(0.1 + 0.2, 'General'), '0.3');
  assert.equal(formatValue(true, 'General'), 'TRUE');
  assert.equal(formatValue('abc', 'General'), 'abc');
});

test('boolean / null / エラー', () => {
  assert.equal(formatValue(true, '0'), 'TRUE');
  assert.equal(formatValue(false, 'General'), 'FALSE');
  assert.equal(formatValue(null, '0.00'), '');
  assert.equal(formatValue(new XlError('#DIV/0!'), '0.00'), '#DIV/0!');
});
