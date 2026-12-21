import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { Workbook } from '../src/workbook.ts';
import { sheetToPdfJa } from '../src/pdf-export-ja.ts';

/** 日本語と数値を入れたワークブック。 */
function makeWorkbook(): Workbook {
  const wb = new Workbook();
  const s = wb.addSheet('Sheet1');
  s.set('A1', 'こんにちは');
  s.set('A2', '売上高');
  s.set('B1', 1234.567);
  s.setFormat('B1', '#,##0.00');
  s.set('B2', 42);
  return wb;
}

function pdfText(wb: Workbook): string {
  return sheetToPdfJa(wb).toString('latin1');
}

/** この環境で埋め込みフォントが使えるか (フォント固有の検証をスキップするため)。 */
let fontAvailableCache: boolean | undefined;
function fontAvailable(): boolean {
  if (fontAvailableCache === undefined) {
    fontAvailableCache = pdfText(makeWorkbook()).includes('/Type0');
  }
  return fontAvailableCache;
}

/** ToUnicode CMap の bfchar を gid -> コードポイントに戻す。 */
function parseToUnicode(text: string): Map<number, number> {
  const map = new Map<number, number>();
  for (const block of text.matchAll(/beginbfchar([\s\S]*?)endbfchar/g)) {
    for (const line of (block[1] ?? '').matchAll(/<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g)) {
      const gid = Number.parseInt(line[1]!, 16);
      const hex = line[2]!;
      let cp: number;
      if (hex.length <= 4) {
        cp = Number.parseInt(hex, 16);
      } else {
        const hi = Number.parseInt(hex.slice(0, 4), 16);
        const lo = Number.parseInt(hex.slice(4, 8), 16);
        cp = ((hi - 0xd800) << 10) + (lo - 0xdc00) + 0x10000;
      }
      map.set(gid, cp);
    }
  }
  return map;
}

/** content stream の <hex> Tj を ToUnicode で文字列に戻す。 */
function decodedTexts(text: string): string[] {
  const map = parseToUnicode(text);
  const out: string[] = [];
  for (const m of text.matchAll(/<([0-9A-Fa-f]+)>\s*Tj/g)) {
    const hex = m[1]!;
    let s = '';
    for (let i = 0; i + 4 <= hex.length; i += 4) {
      const gid = Number.parseInt(hex.slice(i, i + 4), 16);
      const cp = map.get(gid);
      if (cp !== undefined) s += String.fromCodePoint(cp);
    }
    out.push(s);
  }
  return out;
}

test('sheetToPdfJa: Buffer を返す', () => {
  const buf = sheetToPdfJa(makeWorkbook());
  assert.ok(Buffer.isBuffer(buf));
  assert.ok(buf.length > 0);
});

test('sheetToPdfJa: %PDF- で始まり %%EOF で終わる', () => {
  const text = pdfText(makeWorkbook());
  assert.ok(text.startsWith('%PDF-'));
  assert.ok(text.trimEnd().endsWith('%%EOF'));
});

test('sheetToPdfJa: Type0 / CIDFontType2 / FontFile2 / ToUnicode を含む', (t) => {
  if (!fontAvailable()) {
    t.skip('埋め込みフォントが見つからない環境');
    return;
  }
  const text = pdfText(makeWorkbook());
  assert.ok(text.includes('/Subtype /Type0'));
  assert.ok(text.includes('/Subtype /CIDFontType2'));
  assert.ok(text.includes('/FontFile2'));
  assert.ok(text.includes('/ToUnicode'));
  assert.ok(text.includes('/Encoding /Identity-H'));
  assert.ok(text.includes('/CIDToGIDMap /Identity'));
});

test('sheetToPdfJa: 日本語がグリフ hex で描かれ ToUnicode で元に戻る', (t) => {
  if (!fontAvailable()) {
    t.skip('埋め込みフォントが見つからない環境');
    return;
  }
  const text = pdfText(makeWorkbook());
  // content stream には <....> Tj 形式の hex 文字列がある。
  assert.ok(/<[0-9A-F]{4,}>\s*Tj/.test(text));
  const decoded = decodedTexts(text);
  assert.ok(decoded.includes('こんにちは'), `こんにちは が復元できる (実際: ${JSON.stringify(decoded)})`);
  assert.ok(decoded.includes('売上高'), `売上高 が復元できる (実際: ${JSON.stringify(decoded)})`);
});

test('sheetToPdfJa: 数値はセルの書式を適用して描かれる', (t) => {
  if (!fontAvailable()) {
    t.skip('埋め込みフォントが見つからない環境');
    return;
  }
  const text = pdfText(makeWorkbook());
  const decoded = decodedTexts(text);
  assert.ok(decoded.includes('1,234.57'), `書式適用済みの数値 (実際: ${JSON.stringify(decoded)})`);
});

test('sheetToPdfJa: フォントが無い環境では ASCII フォールバックで動く', () => {
  const emptyDir = mkdtempSync(join(tmpdir(), 'xlcompat-fontless-'));
  const saved = process.env.WINDIR;
  try {
    process.env.WINDIR = emptyDir;
    const buf = sheetToPdfJa(makeWorkbook());
    const text = buf.toString('latin1');
    assert.ok(Buffer.isBuffer(buf));
    assert.ok(text.startsWith('%PDF-'));
    assert.ok(text.trimEnd().endsWith('%%EOF'));
    assert.ok(!text.includes('/Type0'), 'フォールバックでは Type0 を使わない');
    assert.ok(text.includes('/BaseFont /Helvetica'));
    // 日本語は '?' になり、数値の書式は保たれる。
    assert.ok(text.includes('(1,234.57) Tj'));
  } finally {
    if (saved === undefined) delete process.env.WINDIR;
    else process.env.WINDIR = saved;
    rmSync(emptyDir, { recursive: true, force: true });
  }
});

test('sheetToPdfJa: xref のオフセットが正しい', () => {
  const text = pdfText(makeWorkbook());
  const sx = text.lastIndexOf('startxref');
  assert.ok(sx >= 0);
  const offset = Number(text.slice(sx + 'startxref'.length).trim().split(/\s+/)[0]);
  assert.ok(Number.isInteger(offset) && offset > 0);
  assert.equal(text.slice(offset, offset + 4), 'xref');
});

test('sheetToPdfJa: 横向きのとき MediaBox が入れ替わる', () => {
  const portrait = pdfText(makeWorkbook());
  const landscape = sheetToPdfJa(makeWorkbook(), { landscape: true }).toString('latin1');
  assert.ok(portrait.includes('/MediaBox [0 0 595.28 841.89]'));
  assert.ok(landscape.includes('/MediaBox [0 0 841.89 595.28]'));
});
