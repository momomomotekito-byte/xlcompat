import { test } from 'node:test';
import assert from 'node:assert/strict';

import { Workbook } from '../src/workbook.ts';
import { sheetToPdf } from '../src/pdf-export.ts';
import { sheetToPdfJa } from '../src/pdf-export-ja.ts';

function pdfText(wb: Workbook, options?: { sheet?: string; landscape?: boolean }): string {
  return sheetToPdf(wb, options).toString('latin1');
}

/** getPageSetup を後付けしたシート (Sheet 本体を編集せずに印刷範囲を再現する)。 */
function withPrintArea(
  sheet: ReturnType<Workbook['addSheet']>,
  printArea: string,
): void {
  (sheet as unknown as { getPageSetup?: () => { printArea: string } }).getPageSetup = () => ({
    printArea,
  });
}

test('pdf-quality: タイトルとページ番号が各ページに描かれる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Quality');
  s.set('A1', 'hello');
  const text = pdfText(wb);
  // タイトル (シート名)
  assert.ok(text.includes('(Quality) Tj'), 'タイトルが content stream にある');
  // フッター
  assert.ok(text.includes('(Page 1) Tj'), 'ページ番号が content stream にある');
});

test('pdf-quality: 罫線・テキスト・ページ番号・タイトルが content stream に含まれる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Styled');
  s.set('A1', 'Name');
  s.set('A2', 'apple');
  s.setBorder('A1', { top: 'thin:FF0000', bottom: 'thin:FF0000' });
  const text = pdfText(wb);
  assert.ok(/\d+(\.\d+)? \d+(\.\d+)? \d+(\.\d+)? 16 re S/.test(text), '罫線 (re S)');
  assert.ok(text.includes('(apple) Tj'), 'セルのテキスト');
  assert.ok(text.includes('(Page 1) Tj'), 'ページ番号');
  assert.ok(text.includes('(Styled) Tj'), 'タイトル');
});

test('pdf-quality: 塗りつぶし・罫線色/太さ・太字・配置を反映する', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Format');
  s.set('A1', 'X');
  s.setFill('A1', { color: 'FF0000' });
  s.setBorder('A1', { left: 'medium:0000FF', right: 'medium:0000FF' });
  s.setFont('A1', { bold: true });
  s.setAlignment('A1', { horizontal: 'right' });
  const text = pdfText(wb);

  // 背景 (re f)
  assert.ok(text.includes('1 0 0 rg'), '塗りつぶし色 (rg)');
  assert.ok(/\d+(\.\d+)? \d+(\.\d+)? \d+(\.\d+)? 16 re f/.test(text), '背景は re f');
  // 罫線の色と太さ
  assert.ok(text.includes('0 0 1 RG'), '罫線色 (RG)');
  assert.ok(text.includes('1 w'), '罫線の太さ (medium = 1pt)');
  // 太字フォント
  assert.ok(text.includes('/F2 9 Tf'), '太字は /F2 を使う');
});

test('pdf-quality: 右揃えは左揃えよりテキストの x 座標が大きい', () => {
  const leftWb = new Workbook();
  leftWb.addSheet('L').set('A1', 'abc');
  const rightWb = new Workbook();
  const rs = rightWb.addSheet('L');
  rs.set('A1', 'abc');
  rs.setAlignment('A1', { horizontal: 'right' });

  const xOf = (text: string): number => {
    const m = /BT \/F1 9 Tf ([\d.]+) [\d.]+ Td \(abc\) Tj/.exec(text);
    assert.ok(m !== null, 'テキストの Td が見つかる');
    return Number(m![1]);
  };
  assert.ok(xOf(pdfText(rightWb)) > xOf(pdfText(leftWb)));
});

test('pdf-quality: getColumnWidth が列幅に反映される', () => {
  const narrow = new Workbook();
  narrow.addSheet('W').set('A1', 'a');
  const wide = new Workbook();
  const ws = wide.addSheet('W');
  ws.set('A1', 'a');
  ws.setColumnWidth(0, 30);
  assert.notEqual(pdfText(wide), pdfText(narrow));
});

test('pdf-quality: 横長データで複数ページになる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Big');
  for (let r = 1; r <= 200; r++) {
    s.set(`A${r}`, r);
    s.set(`B${r}`, `row ${r}`);
  }
  const text = pdfText(wb);
  const m = /\/Type \/Pages[^>]*\/Count (\d+)/.exec(text);
  assert.ok(m !== null);
  assert.ok(Number(m![1]) >= 2, `/Count が 2 以上 (実際: ${m![1]})`);
  // ページごとの番号が振られる。
  assert.ok(text.includes('(Page 1) Tj'));
  assert.ok(text.includes('(Page 2) Tj'));
});

test('pdf-quality: printArea を指定すると範囲が限定される', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Print');
  s.set('A1', 'OUTSIDE');
  s.set('B2', 'INSIDE');
  s.set('C3', 'ALSOINSIDE');
  s.set('D9', 'FAROUTSIDE');
  withPrintArea(s, 'B2:C3');

  const text = pdfText(wb);
  assert.ok(text.includes('(INSIDE) Tj'));
  assert.ok(text.includes('(ALSOINSIDE) Tj'));
  assert.ok(!text.includes('(OUTSIDE) Tj'), '範囲外 A1 は描かれない');
  assert.ok(!text.includes('(FAROUTSIDE) Tj'), '範囲外 D9 は描かれない');
});

test('pdf-quality: /Info に Producer と Title が入る', () => {
  const wb = new Workbook();
  wb.addSheet('Meta').set('A1', 'x');
  const text = pdfText(wb);
  assert.ok(text.includes('/Producer (xlcompat)'), '/Producer');
  assert.ok(text.includes('/Title (Meta)'), '/Title');
  assert.ok(/\/CreationDate \(D:\d{14}\)/.test(text), '/CreationDate');
  assert.ok(text.includes('/Info 5 0 R'), 'trailer から Info を参照');
});

test('pdf-quality: 日本語版でも Producer が出て太字指定でも壊れない', () => {
  const wb = new Workbook();
  const s = wb.addSheet('日本語');
  s.set('A1', 'こんにちは');
  s.setFont('A1', { bold: true });
  s.setFill('A1', { color: '00FF00' });
  const buf = sheetToPdfJa(wb);
  const text = buf.toString('latin1');
  assert.ok(text.startsWith('%PDF-'));
  assert.ok(text.trimEnd().endsWith('%%EOF'));
  assert.ok(text.includes('/Producer (xlcompat)'));
  // フォントが使える環境でも、無い環境の ASCII フォールバックでも塗りつぶしは出る。
  assert.ok(text.includes('0 1 0 rg'));
});
