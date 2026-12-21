import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/workbook.ts';
import { XlError } from '../src/value.ts';
import { sheetToPdf } from '../src/pdf-export.ts';

/** 値をいくつか入れたワークブック。 */
function makeWorkbook(): Workbook {
  const wb = new Workbook();
  const s = wb.addSheet('Sheet1');
  s.set('A1', 'Name');
  s.set('B1', 'Value');
  s.set('A2', 'apple');
  s.set('B2', 42);
  s.set('A3', true);
  s.set('B3', new XlError('#DIV/0!'));
  return wb;
}

function pdfText(wb: Workbook, options?: { sheet?: string; landscape?: boolean }): string {
  return sheetToPdf(wb, options).toString('latin1');
}

test('sheetToPdf: Buffer を返す', () => {
  const buf = sheetToPdf(makeWorkbook());
  assert.ok(Buffer.isBuffer(buf));
  assert.ok(buf.length > 0);
});

test('sheetToPdf: %PDF- で始まり %%EOF で終わる', () => {
  const text = pdfText(makeWorkbook());
  assert.ok(text.startsWith('%PDF-'));
  assert.ok(text.trimEnd().endsWith('%%EOF'));
});

test('sheetToPdf: Catalog と Page オブジェクトを含む', () => {
  const text = pdfText(makeWorkbook());
  assert.ok(text.includes('/Type /Catalog'));
  assert.ok(text.includes('/Type /Page'));
  assert.ok(text.includes('/Type /Pages'));
  assert.ok(text.includes('/BaseFont /Helvetica'));
});

test('sheetToPdf: 罫線は path 演算子 (re S) で描かれる', () => {
  const text = pdfText(makeWorkbook());
  assert.ok(/\d+(\.\d+)? \d+(\.\d+)? \d+(\.\d+)? 16 re S/.test(text));
});

test('sheetToPdf: 数値はセルの書式を適用して描かれる', () => {
  const wb = new Workbook();
  const s = wb.addSheet('S');
  s.set('A1', 1234.567);
  s.setFormat('A1', '#,##0.00');
  assert.ok(pdfText(wb).includes('(1,234.57) Tj'));
});

test('sheetToPdf: 複数ページになる大きなデータで /Count が 2 以上', () => {
  const wb = new Workbook();
  const s = wb.addSheet('Big');
  for (let r = 1; r <= 200; r++) {
    s.set(`A${r}`, r);
    s.set(`B${r}`, `row ${r}`);
  }
  const text = pdfText(wb);
  const m = /\/Type \/Pages[^>]*\/Count (\d+)/.exec(text);
  assert.ok(m !== null, '/Count が見つかる');
  assert.ok(Number(m![1]) >= 2, `/Count が 2 以上 (実際: ${m![1]})`);
  // ページオブジェクトも複数ある。
  assert.ok((text.match(/\/Type \/Page[^s]/g) ?? []).length >= 2);
});

test('sheetToPdf: xref のオフセットが正しい', () => {
  const text = pdfText(makeWorkbook());

  // startxref の値を読む。
  const sx = text.lastIndexOf('startxref');
  assert.ok(sx >= 0);
  const offset = Number(text.slice(sx + 'startxref'.length).trim().split(/\s+/)[0]);
  assert.ok(Number.isInteger(offset) && offset > 0);
  assert.equal(text.slice(offset, offset + 4), 'xref');

  // xref テーブルの各行 (0 N の次から) を読む。
  const lines = text.slice(offset).split('\n');
  assert.equal(lines[0], 'xref');
  const [first, count] = (lines[1] ?? '').split(' ');
  assert.equal(first, '0');
  const total = Number(count);
  assert.ok(total >= 2);
  // 先頭エントリ (オブジェクト 0) は free。
  assert.ok((lines[2] ?? '').startsWith('0000000000 65535 f'));

  // 各 in-use エントリのオフセットが "<id> 0 obj" を指す。
  for (let id = 1; id < total; id++) {
    const entry = lines[2 + id] ?? '';
    const objOffset = Number(entry.slice(0, 10));
    assert.ok(objOffset > 0, `object ${id} のオフセット`);
    assert.ok(
      text.startsWith(`${id} 0 obj`, objOffset),
      `object ${id} のオフセット ${objOffset} が "${id} 0 obj" を指す`,
    );
  }
});

test('sheetToPdf: 日本語セルでもクラッシュしない', () => {
  const wb = new Workbook();
  const s = wb.addSheet('JP');
  s.set('A1', 'こんにちは');
  s.set('A2', '日本語テスト');
  s.set('B1', 123);
  let buf: Buffer | undefined;
  assert.doesNotThrow(() => {
    buf = sheetToPdf(wb);
  });
  assert.ok(buf !== undefined);
  const text = buf!.toString('latin1');
  assert.ok(text.startsWith('%PDF-'));
  assert.ok(text.trimEnd().endsWith('%%EOF'));
  // 非 ASCII は '?' に置換される。
  assert.ok(text.includes('(???)') || text.includes('?'));

  // 全バイトが ASCII に収まる (Helvetica で描ける範囲)。
  for (const byte of buf!) {
    assert.ok(byte >= 0 && byte <= 0x7e, `非 ASCII バイト: ${byte}`);
  }
});

test('sheetToPdf: landscape とシート指定', () => {
  const wb = new Workbook();
  wb.addSheet('First').set('A1', 'first');
  wb.addSheet('Second').set('A1', 'second');
  const portrait = pdfText(wb, { sheet: 'Second' });
  assert.ok(portrait.includes('(second) Tj'));
  assert.ok(!portrait.includes('(first) Tj'));
  // 横向きでは MediaBox の幅 > 高さ。
  const land = pdfText(wb, { landscape: true });
  const m = /\/MediaBox \[0 0 ([\d.]+) ([\d.]+)\]/.exec(land);
  assert.ok(m !== null);
  assert.ok(Number(m![1]) > Number(m![2]));
});

test('sheetToPdf: 存在しないシート指定は例外', () => {
  assert.throws(() => sheetToPdf(makeWorkbook(), { sheet: 'Nope' }), /Sheet not found/);
});
