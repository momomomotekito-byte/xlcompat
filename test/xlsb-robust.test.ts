/**
 * .xlsb リーダーの堅牢性テスト。
 *
 * 方針: 壊れた入力でハングせず、文脈のある例外を返すこと。
 * 正常な .xlsb (writeXlsbBuffer) は従来どおり読めること。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readXlsbBuffer } from '../src/xlsb.ts';
import { writeXlsbBuffer } from '../src/xlsb-writer.ts';
import { Workbook } from '../src/workbook.ts';
import { XlError } from '../src/value.ts';

// ---------------------------------------------------------------------------
// 補助: 無圧縮 ZIP ビルダ (readZip は CRC を検証しないので 0 でよい)
// ---------------------------------------------------------------------------

interface ZipFile {
  name: string;
  data: Buffer;
}

function makeZip(files: ZipFile[]): Buffer {
  const localChunks: Buffer[] = [];
  const centralChunks: Buffer[] = [];
  let offset = 0;

  for (const file of files) {
    const name = Buffer.from(file.name, 'utf8');

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(0, 8); // 無圧縮
    local.writeUInt32LE(0, 14); // CRC (未検証)
    local.writeUInt32LE(file.data.length, 18);
    local.writeUInt32LE(file.data.length, 22);
    local.writeUInt16LE(name.length, 26);
    localChunks.push(local, name, file.data);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(0, 10); // 無圧縮
    central.writeUInt32LE(0, 16); // CRC (未検証)
    central.writeUInt32LE(file.data.length, 20);
    central.writeUInt32LE(file.data.length, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt32LE(offset, 42);
    centralChunks.push(central, name);

    offset += 30 + name.length + file.data.length;
  }

  const centralBuf = Buffer.concat(centralChunks);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...localChunks, centralBuf, eocd]);
}

/** 例外を捕まえ、メッセージと経過時間を返す。 */
function capture(fn: () => void): { error: Error; elapsedMs: number } {
  const start = performance.now();
  try {
    fn();
  } catch (error) {
    assert.ok(error instanceof Error, 'Error 型で投げられること');
    return { error, elapsedMs: performance.now() - start };
  }
  assert.fail('例外が投げられませんでした');
}

// ---------------------------------------------------------------------------
// 壊れた入力
// ---------------------------------------------------------------------------

test('ランダムバイトはハングせず ZIP として意味のある例外になる', () => {
  // 決定的な擬似ランダム (EOCD シグネチャを含まない)
  const garbage = Buffer.alloc(128);
  let x = 0x12345678;
  for (let i = 0; i < garbage.length; i++) {
    x = (x * 1103515245 + 12345) >>> 0;
    garbage[i] = (x >>> 16) & 0xff;
  }

  const { error, elapsedMs } = capture(() => readXlsbBuffer(garbage));
  assert.ok(elapsedMs < 1000, `ハングしていないこと (${elapsedMs.toFixed(1)}ms)`);
  assert.match(error.message, /ZIP|EOCD|xlsb/i);
});

test('空バッファはハングせず例外になる', () => {
  const { error, elapsedMs } = capture(() => readXlsbBuffer(Buffer.alloc(0)));
  assert.ok(elapsedMs < 1000, `ハングしていないこと (${elapsedMs.toFixed(1)}ms)`);
  assert.match(error.message, /ZIP|EOCD|xlsb/i);
});

test('レコード長がおかしい .xlsb はレコード ID 付きの例外になる', () => {
  // 先頭 BrtBeginBook (0x0083) の ID だけあり、データ長バイトが欠けている
  const brokenWorkbook = Buffer.from([0x83, 0x01]);
  const zip = makeZip([{ name: 'xl/workbook.bin', data: brokenWorkbook }]);

  const { error, elapsedMs } = capture(() => readXlsbBuffer(zip));
  assert.ok(elapsedMs < 1000, `ハングしていないこと (${elapsedMs.toFixed(1)}ms)`);
  assert.match(error.message, /xlsb/);
  assert.match(error.message, /0x83/); // 期待した先頭レコード ID
  assert.match(error.message, /offset 0/); // 失敗位置
});

test('宣言されたレコード長がバッファを超える場合は切り詰めとして報告される', () => {
  // BrtBeginSST (0x009f, 長さ 0) の後ろに、ID 0x0000 + 長さ 10 だが
  // データが 2 バイトしかない壊れたレコードを置く
  const brokenSst = Buffer.from([0x9f, 0x01, 0x00, 0x00, 0x0a, 0x01, 0x02]);
  const zip = makeZip([{ name: 'xl/sharedStrings.bin', data: brokenSst }]);

  const { error } = capture(() => readXlsbBuffer(zip));
  assert.match(error.message, /xlsb/);
  assert.match(error.message, /declared data length 10/);
});

// ---------------------------------------------------------------------------
// 正常な入力
// ---------------------------------------------------------------------------

test('writeXlsbBuffer で作った .xlsb を読み戻せる', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Data');
  sheet.set('A1', 42);
  sheet.set('B1', '日本語テキスト');
  sheet.set('C1', true);
  sheet.set('D1', new XlError('#DIV/0!'));
  sheet.set('A2', 3.5);

  const result = readXlsbBuffer(writeXlsbBuffer(wb));
  assert.deepEqual(result.workbook.sheetNames(), ['Data']);
  assert.equal(result.sheet.get('A1'), 42);
  assert.equal(result.sheet.get('B1'), '日本語テキスト');
  assert.equal(result.sheet.get('C1'), true);
  const div0 = result.sheet.get('D1');
  assert.ok(div0 instanceof XlError);
  assert.equal(div0.code, '#DIV/0!');
  assert.equal(result.sheet.get('A2'), 3.5);
});
