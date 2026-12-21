/**
 * .xlsb リーダーのテスト。
 *
 * oracle/sample.xlsb があればそれを読み、無ければ最小の BIFF12 レコードを
 * 組み立てて ZIP に詰め、readXlsbBuffer に渡して検証する。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { readXlsb, readXlsbBuffer } from '../src/xlsb.ts';
import { XlError } from '../src/value.ts';

// ---------------------------------------------------------------------------
// BIFF12 レコードの組み立て
// ---------------------------------------------------------------------------

/** 可変長データ長 (各バイトの MSB が継続フラグ)。 */
function varint(n: number): Buffer {
  const bytes: number[] = [];
  do {
    let b = n & 0x7f;
    n = Math.floor(n / 128);
    if (n > 0) b |= 0x80;
    bytes.push(b);
  } while (n > 0);
  return Buffer.from(bytes);
}

/** レコード ID (0x80 未満は 1 バイト、それ以上は 2 バイト)。 */
function record(id: number, data: Buffer = Buffer.alloc(0)): Buffer {
  const idBuf =
    id < 0x80
      ? Buffer.from([id])
      : Buffer.from([(id & 0x7f) | 0x80, (id >> 7) & 0x7f]);
  return Buffer.concat([idBuf, varint(data.length), data]);
}

/** XLWideString: 4 バイト文字数 + UTF-16LE。 */
function wide(text: string): Buffer {
  const len = Buffer.alloc(4);
  len.writeUInt32LE(text.length, 0);
  return Buffer.concat([len, Buffer.from(text, 'utf16le')]);
}

/** セルヘッダー: 列番号 (4) + スタイル参照 (4)。 */
function cellHeader(col: number): Buffer {
  const b = Buffer.alloc(8);
  b.writeUInt32LE(col, 0);
  return b;
}

function rkCell(col: number, rk: number): Buffer {
  const value = Buffer.alloc(4);
  value.writeInt32LE(rk, 0);
  return record(0x0002, Buffer.concat([cellHeader(col), value]));
}

function realCell(col: number, value: number): Buffer {
  const b = Buffer.alloc(8);
  b.writeDoubleLE(value, 0);
  return record(0x0005, Buffer.concat([cellHeader(col), b]));
}

function isstCell(col: number, index: number): Buffer {
  const b = Buffer.alloc(4);
  b.writeUInt32LE(index, 0);
  return record(0x0007, Buffer.concat([cellHeader(col), b]));
}

function rowHeader(row: number): Buffer {
  const b = Buffer.alloc(4);
  b.writeUInt32LE(row, 0);
  return record(0x0000, b);
}

/** double の上位 32 ビットから RkNumber を作る。 */
function rkFromDouble(value: number): number {
  const b = Buffer.alloc(8);
  b.writeDoubleLE(value, 0);
  return b.readUInt32LE(4) >>> 0;
}

function buildSharedStrings(items: string[]): Buffer {
  const parts = [record(0x009f, Buffer.alloc(8))];
  for (const text of items) {
    parts.push(record(0x0013, Buffer.concat([Buffer.from([0]), wide(text)])));
  }
  parts.push(record(0x00a0));
  return Buffer.concat(parts);
}

function buildWorkbookBin(sheetName: string, relId: string): Buffer {
  const prop = Buffer.alloc(12); // dwFlags=0 (1900 日付), theme version, 空の名前
  const bundle = Buffer.alloc(8);
  bundle.writeUInt32LE(0, 0); // hsState (表示)
  bundle.writeUInt32LE(1, 4); // iTabID
  return Buffer.concat([
    record(0x0083),
    record(0x0099, prop),
    record(0x009c, Buffer.concat([bundle, wide(relId), wide(sheetName)])),
    record(0x0084),
  ]);
}

function buildSheetBin(): Buffer {
  return Buffer.concat([
    record(0x0081),
    rowHeader(0),
    rkCell(0, ((42 << 2) | 0x02) >>> 0), // 整数 42
    rkCell(1, ((25 << 2) | 0x02 | 0x01) >>> 0), // 100 分の 1 → 0.25
    rkCell(2, rkFromDouble(3.5)), // 浮動小数点 3.5
    isstCell(3, 0), // 共有文字列 "hello"
    isstCell(4, 1), // 共有文字列 "日本語"
    record(0x0004, Buffer.concat([cellHeader(5), Buffer.from([1])])), // TRUE
    rowHeader(1),
    realCell(0, 12345.678),
    record(0x0003, Buffer.concat([cellHeader(1), Buffer.from([0x07])])), // #DIV/0!
    record(0x0006, Buffer.concat([cellHeader(2), wide('inline')])),
    record(
      0x0009,
      Buffer.concat([cellHeader(3), (() => {
        const b = Buffer.alloc(8);
        b.writeDoubleLE(45.5, 0);
        return b;
      })(), Buffer.alloc(6)]),
    ),
    record(0x0008, Buffer.concat([cellHeader(4), wide('fstr'), Buffer.alloc(6)])),
    record(0x000a, Buffer.concat([cellHeader(5), Buffer.from([1]), Buffer.alloc(6)])),
    record(0x000b, Buffer.concat([cellHeader(6), Buffer.from([0x2a]), Buffer.alloc(6)])),
    record(0x0001, cellHeader(7)), // 空セル
    record(0x0082),
  ]);
}

// ---------------------------------------------------------------------------
// 最小 ZIP (無圧縮で格納)
// ---------------------------------------------------------------------------

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(data: Buffer): number {
  let crc = 0xffffffff;
  for (const b of data) crc = CRC_TABLE[(crc ^ b) & 0xff]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function buildZip(files: { name: string; data: Buffer }[]): Buffer {
  const chunks: Buffer[] = [];
  const central: Buffer[] = [];
  let offset = 0;
  for (const file of files) {
    const name = Buffer.from(file.name, 'utf8');
    const crc = crc32(file.data);

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(0, 8); // 無圧縮
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(file.data.length, 18);
    local.writeUInt32LE(file.data.length, 22);
    local.writeUInt16LE(name.length, 26);
    chunks.push(local, name, file.data);

    const entry = Buffer.alloc(46);
    entry.writeUInt32LE(0x02014b50, 0);
    entry.writeUInt16LE(20, 4);
    entry.writeUInt16LE(20, 6);
    entry.writeUInt16LE(0x0800, 8);
    entry.writeUInt16LE(0, 10);
    entry.writeUInt32LE(crc, 16);
    entry.writeUInt32LE(file.data.length, 20);
    entry.writeUInt32LE(file.data.length, 24);
    entry.writeUInt16LE(name.length, 28);
    entry.writeUInt32LE(offset, 42);
    central.push(entry, name);

    offset += 30 + name.length + file.data.length;
  }

  const centralBuf = Buffer.concat(central);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...chunks, centralBuf, eocd]);
}

const RELS_XML = Buffer.from(
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/>' +
    '</Relationships>',
  'utf8',
);

function buildSampleXlsb(): Buffer {
  return buildZip([
    { name: 'xl/workbook.bin', data: buildWorkbookBin('Data', 'rId1') },
    { name: 'xl/_rels/workbook.bin.rels', data: RELS_XML },
    { name: 'xl/worksheets/sheet1.bin', data: buildSheetBin() },
    {
      name: 'xl/sharedStrings.bin',
      data: buildSharedStrings(['hello', '日本語']),
    },
  ]);
}

// ---------------------------------------------------------------------------
// テスト
// ---------------------------------------------------------------------------

test('RkNumber の整数・100分の1・浮動小数点を読む', () => {
  const { sheet } = readXlsbBuffer(buildSampleXlsb());
  assert.equal(sheet.get('A1'), 42);
  assert.equal(sheet.get('B1'), 0.25);
  assert.equal(sheet.get('C1'), 3.5);
});

test('共有文字列 (BrtSSTItem) を読む', () => {
  const { sheet } = readXlsbBuffer(buildSampleXlsb());
  assert.equal(sheet.get('D1'), 'hello');
  assert.equal(sheet.get('E1'), '日本語');
});

test('実数・ブール・インライン文字列・空セルを読む', () => {
  const { sheet } = readXlsbBuffer(buildSampleXlsb());
  assert.equal(sheet.get('F1'), true);
  assert.equal(sheet.get('A2'), 12345.678);
  assert.equal(sheet.get('C2'), 'inline');
  assert.equal(sheet.get('H2'), null); // 空セル
});

test('エラー値と数式レコードの値を読む (数式文字列は未対応)', () => {
  const result = readXlsbBuffer(buildSampleXlsb());
  const { sheet, formulas } = result;

  const div0 = sheet.get('B2');
  assert.ok(div0 instanceof XlError);
  assert.equal(div0.code, '#DIV/0!');

  assert.equal(sheet.get('D2'), 45.5); // BrtFmlaNum
  assert.equal(sheet.get('E2'), 'fstr'); // BrtFmlaString
  assert.equal(sheet.get('F2'), true); // BrtFmlaBool

  const na = sheet.get('G2');
  assert.ok(na instanceof XlError);
  assert.equal(na.code, '#N/A');

  // 数式文字列は復元しないので登録されない
  assert.equal(formulas.size, 0);
  assert.equal(sheet.getFormula('D2'), undefined);
});

test('Workbook にシートが登録され、最初のシートが返る', () => {
  const result = readXlsbBuffer(buildSampleXlsb());
  assert.deepEqual(result.workbook.sheetNames(), ['Data']);
  assert.equal(result.sheet.name, 'Data');
  assert.equal(result.workbook.getSheet('Data'), result.sheet);
  assert.equal(result.workbook.date1904, false);
});

test('readXlsb はファイルパスから読める', () => {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-xlsb-'));
  try {
    const path = join(dir, 'sample.xlsb');
    writeFileSync(path, buildSampleXlsb());
    const { sheet } = readXlsb(path);
    assert.equal(sheet.get('A1'), 42);
    assert.equal(sheet.get('E1'), '日本語');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

const oraclePath = fileURLToPath(new URL('../oracle/sample.xlsb', import.meta.url));

test(
  'oracle/sample.xlsb を読む',
  { skip: !existsSync(oraclePath) && 'oracle/sample.xlsb が無いため skip' },
  () => {
    const result = readXlsb(oraclePath);
    const names = result.workbook.sheetNames();
    assert.ok(names.length > 0);
    assert.equal(result.sheet.name, names[0]);
  },
);
