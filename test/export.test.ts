import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/workbook.ts';
import { XlError } from '../src/value.ts';
import { escapeHtml, toHtml, toJson } from '../src/export.ts';

/** 1 シートに値を入れたワークブックを作る。 */
function makeWorkbook(): Workbook {
  const wb = new Workbook();
  const s = wb.addSheet('Sheet1');
  s.set('A1', 1);
  s.set('B1', 'text');
  s.set('A2', true);
  s.set('C2', new XlError('#DIV/0!'));
  return wb;
}

test('toHtml: DOCTYPE・head・title・h2・table を含む', () => {
  const html = toHtml(makeWorkbook());
  assert.ok(html.startsWith('<!DOCTYPE html>'));
  assert.ok(html.includes('<meta charset="utf-8">'));
  assert.ok(html.includes('<title>Sheet1</title>'));
  assert.ok(html.includes('<h2>Sheet1</h2>'));
  assert.ok(html.includes('<table>'));
  assert.ok(html.includes('</html>'));
});

test('toHtml: 値の種類ごとの class と内容', () => {
  const html = toHtml(makeWorkbook());
  assert.ok(html.includes('<td class="num">1</td>'));
  assert.ok(html.includes('<td class="str">text</td>'));
  assert.ok(html.includes('<td class="bool">TRUE</td>'));
  assert.ok(html.includes('<td class="err">#DIV/0!</td>'));
});

test('toHtml: HTML エスケープ (& < > " \')', () => {
  const wb = new Workbook();
  wb.addSheet('S').set('A1', `a & b < c > d " e ' f`);
  const html = toHtml(wb);
  assert.ok(html.includes('a &amp; b &lt; c &gt; d &quot; e &#39; f'));
  assert.equal(escapeHtml(`&<>"'`), '&amp;&lt;&gt;&quot;&#39;');
});

test('toHtml: 空セルを飛ばしても列位置はずれない', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 1);
  s.set('C1', 3);
  const html = toHtml(wb);
  assert.ok(html.includes('<tr><td class="num">1</td><td></td><td class="num">3</td></tr>'));
});

test('toHtml: table:false は <tr>/<td> のみ', () => {
  const html = toHtml(makeWorkbook(), { table: false });
  assert.ok(!html.includes('<!DOCTYPE'));
  assert.ok(!html.includes('<table'));
  assert.ok(!html.includes('<h2>'));
  assert.ok(html.includes('<tr>'));
  assert.ok(html.includes('<td class="num">1</td>'));
});

test('toHtml: sheet オプションで 1 シートだけ出力', () => {
  const wb = makeWorkbook();
  wb.addSheet('Other').set('A1', 99);
  const html = toHtml(wb, { sheet: 'Sheet1' });
  assert.ok(html.includes('<h2>Sheet1</h2>'));
  assert.ok(!html.includes('<h2>Other</h2>'));
  assert.ok(!html.includes('99'));
});

test('toHtml: 複数シートを両方出力する', () => {
  const wb = makeWorkbook();
  wb.addSheet('Other').set('A1', 99);
  const html = toHtml(wb);
  assert.ok(html.includes('<h2>Sheet1</h2>'));
  assert.ok(html.includes('<h2>Other</h2>'));
  assert.ok(html.includes('<td class="num">99</td>'));
});

test('toJson: 値・エラー文字列・空セル省略', () => {
  const json = toJson(makeWorkbook());
  assert.deepEqual(JSON.parse(json), {
    Sheet1: { A1: 1, B1: 'text', A2: true, C2: '#DIV/0!' },
  });
  // D1 は未設定なのでキー自体が無い
  assert.ok(!json.includes('D1'));
});

test('toJson: pretty は 2 スペースインデント', () => {
  const pretty = toJson(makeWorkbook(), { pretty: true });
  assert.ok(pretty.includes('\n  "Sheet1": {'));
  assert.ok(pretty.includes('\n    "A1": 1'));
  assert.deepEqual(JSON.parse(pretty), JSON.parse(toJson(makeWorkbook())));
});

test('toJson: 複数シートと sheet オプション', () => {
  const wb = makeWorkbook();
  wb.addSheet('Other').set('B2', 'x');
  const all = JSON.parse(toJson(wb));
  assert.deepEqual(Object.keys(all), ['Sheet1', 'Other']);
  assert.deepEqual(all.Other, { B2: 'x' });

  const only = JSON.parse(toJson(wb, { sheet: 'Other' }));
  assert.deepEqual(only, { Other: { B2: 'x' } });
});
