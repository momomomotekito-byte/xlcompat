import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Workbook } from '../src/workbook.ts';
import { writeXls, writeXlsBuffer } from '../src/xls-writer.ts';
import { readXls, readXlsBuffer } from '../src/xls-reader.ts';
import { XlError } from '../src/value.ts';

// ---------------------------------------------------------------------------
// テスト用の最小 CFB ビルダ (Workbook ストリーム 1 本、通常セクタのみ)
// ---------------------------------------------------------------------------

const SECTOR = 512;
const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;
const FATSECT = 0xfffffffd;

function writeDirEntry(
  dir: Buffer,
  index: number,
  name: string,
  type: number,
  child: number,
  start: number,
  size: number,
): void {
  const off = index * 128;
  const nameBuf = Buffer.from(name + '\0', 'utf16le');
  nameBuf.copy(dir, off);
  dir.writeUInt16LE(nameBuf.length, off + 64);
  dir.writeUInt8(type, off + 66);
  dir.writeUInt8(1, off + 67);
  dir.writeUInt32LE(FREESECT, off + 68);
  dir.writeUInt32LE(FREESECT, off + 72);
  dir.writeUInt32LE(child, off + 76);
  dir.writeUInt32LE(start, off + 116);
  dir.writeUInt32LE(size, off + 120);
}

/** 1 本のストリームを CFB コンテナに包む。 */
function buildCfb(stream: Buffer): Buffer {
  // 4096B 未満だとミニストリーム扱いになるため、通常セクタに載るよう底上げする
  const minSize = Math.max(stream.length, 4096);
  const padded = Buffer.alloc(Math.ceil(minSize / SECTOR) * SECTOR);
  stream.copy(padded);
  const dataSectors = padded.length / SECTOR;
  const dirStart = 1;
  const dataStart = 2;
  const totalSectors = dataStart + dataSectors;

  const fat = Buffer.alloc(SECTOR, 0xff);
  fat.writeUInt32LE(FATSECT, 0);
  fat.writeUInt32LE(ENDOFCHAIN, dirStart * 4);
  for (let i = 0; i < dataSectors; i++) {
    const sec = dataStart + i;
    fat.writeUInt32LE(i === dataSectors - 1 ? ENDOFCHAIN : sec + 1, sec * 4);
  }
  assert.ok(totalSectors <= SECTOR / 4, 'FAT に収まるセクタ数');

  const dir = Buffer.alloc(SECTOR);
  writeDirEntry(dir, 0, 'Root Entry', 5, 1, ENDOFCHAIN, 0);
  writeDirEntry(dir, 1, 'Workbook', 2, FREESECT, dataStart, padded.length);

  const header = Buffer.alloc(SECTOR);
  Buffer.from('d0cf11e0a1b11ae1', 'hex').copy(header, 0);
  header.writeUInt16LE(0x003e, 24);
  header.writeUInt16LE(0x0003, 26);
  header.writeUInt16LE(0xfffe, 28);
  header.writeUInt16LE(9, 30);
  header.writeUInt16LE(6, 32);
  header.writeUInt32LE(1, 44); // FAT セクタ数
  header.writeUInt32LE(dirStart, 48);
  header.writeUInt32LE(4096, 56);
  header.writeUInt32LE(ENDOFCHAIN, 60);
  header.writeUInt32LE(0, 64);
  header.writeUInt32LE(ENDOFCHAIN, 68);
  header.writeUInt32LE(0, 72);
  header.writeUInt32LE(0, 76); // DIFAT[0] = FAT セクタ 0
  for (let i = 1; i < 109; i++) header.writeUInt32LE(FREESECT, 76 + i * 4);

  return Buffer.concat([header, fat, dir, padded]);
}

// ---------------------------------------------------------------------------
// テスト用の BIFF8 ビルダ
// ---------------------------------------------------------------------------

function rec(id: number, data: Buffer): Buffer {
  const head = Buffer.alloc(4);
  head.writeUInt16LE(id, 0);
  head.writeUInt16LE(data.length, 2);
  return Buffer.concat([head, data]);
}

function bof(dt: number): Buffer {
  const b = Buffer.alloc(16);
  b.writeUInt16LE(0x0600, 0);
  b.writeUInt16LE(dt, 2);
  return b;
}

/**
 * グローバル + 1 シートの Workbook ストリームを組み立てる。
 * BOUNDSHEET の BOF 位置は実際のレイアウトから計算する。
 */
function buildWorkbookStream(
  globalExtra: Buffer[],
  sheetRecords: Buffer[],
  sheetName = 'Sheet1',
): Buffer {
  const namePayload = Buffer.concat([
    Buffer.from([sheetName.length, 0]),
    Buffer.from(sheetName, 'latin1'),
  ]);
  const bsData = Buffer.alloc(6 + namePayload.length);
  bsData.writeUInt16LE(0, 4); // 表示状態 + worksheet
  namePayload.copy(bsData, 6);

  const globalHead = rec(0x0809, bof(0x0005));
  const globalTail = Buffer.concat([...globalExtra, rec(0x000a, Buffer.alloc(0))]);
  const sheet = Buffer.concat([
    rec(0x0809, bof(0x0010)),
    ...sheetRecords,
    rec(0x000a, Buffer.alloc(0)),
  ]);
  const bsRecLen = 4 + bsData.length;
  const sheetOffset = globalHead.length + bsRecLen + globalTail.length;
  bsData.writeUInt32LE(sheetOffset, 0);
  const bsRec = rec(0x0085, bsData);
  return Buffer.concat([globalHead, bsRec, globalTail, sheet]);
}

function cellHeader(row: number, col: number, xf = 0): Buffer {
  const b = Buffer.alloc(6);
  b.writeUInt16LE(row, 0);
  b.writeUInt16LE(col, 2);
  b.writeUInt16LE(xf, 4);
  return b;
}

function rkInteger(n: number): number {
  return ((n << 2) | 0x02) >>> 0;
}

function rkFloat(n: number): number {
  const b = Buffer.alloc(8);
  b.writeDoubleLE(n, 0);
  return (b.readUInt32LE(4) & 0xfffffffc) >>> 0;
}

/** XLUnicodeString (cch 2 バイト) の本体 */
function unicodeString(s: string): Buffer {
  let latin = true;
  for (let i = 0; i < s.length; i++) if (s.charCodeAt(i) > 0xff) latin = false;
  const chars = Buffer.alloc(latin ? s.length : s.length * 2);
  for (let i = 0; i < s.length; i++) {
    if (latin) chars[i] = s.charCodeAt(i);
    else chars.writeUInt16LE(s.charCodeAt(i), i * 2);
  }
  const flags = Buffer.from([latin ? 0x00 : 0x01]);
  const len = Buffer.alloc(2);
  len.writeUInt16LE(s.length, 0);
  return Buffer.concat([len, flags, chars]);
}

function formulaRecord(row: number, col: number, result: Buffer, tokens = Buffer.alloc(0)): Buffer {
  assert.equal(result.length, 8);
  const tail = Buffer.alloc(8);
  tail.writeUInt16LE(0, 0); // grbit
  tail.writeUInt32LE(0, 2); // chn
  tail.writeUInt16LE(tokens.length, 6); // cce
  return rec(0x0006, Buffer.concat([cellHeader(row, col), result, tail, tokens]));
}

function specialResult(kind: number, value: number): Buffer {
  const b = Buffer.alloc(8);
  b.writeUInt16LE(kind, 0);
  b.writeUInt8(value, 2);
  b.writeUInt16LE(0xffff, 6);
  return b;
}

function doubleResult(n: number): Buffer {
  const b = Buffer.alloc(8);
  b.writeDoubleLE(n, 0);
  return b;
}

// ---------------------------------------------------------------------------
// テスト
// ---------------------------------------------------------------------------

test('writeXlsBuffer -> readXlsBuffer: 数値・文字列(日本語)・真偽値・エラー', () => {
  const wb = new Workbook();
  const sh = wb.addSheet('Data');
  sh.set('A1', 42);
  sh.set('B2', -3.5);
  sh.set('C3', '日本語のテキスト');
  sh.set('C4', 'ASCII text');
  sh.set('D5', true);
  sh.set('D6', false);
  sh.set('E7', new XlError('#DIV/0!'));
  sh.set('E8', new XlError('#N/A'));
  sh.set('E9', new XlError('#NAME?'));

  const { workbook, sheet } = readXlsBuffer(writeXlsBuffer(wb));

  assert.deepEqual(workbook.sheetNames(), ['Data']);
  assert.equal(sheet.name, 'Data');
  assert.equal(sheet.get('A1'), 42);
  assert.equal(sheet.get('B2'), -3.5);
  assert.equal(sheet.get('C3'), '日本語のテキスト');
  assert.equal(sheet.get('C4'), 'ASCII text');
  assert.equal(sheet.get('D5'), true);
  assert.equal(sheet.get('D6'), false);
  assert.equal(String(sheet.get('E7')), '#DIV/0!');
  assert.equal(String(sheet.get('E8')), '#N/A');
  assert.equal(String(sheet.get('E9')), '#NAME?');
  // 未設定セルは null
  assert.equal(sheet.get('Z99'), null);
});

test('複数シートを順序どおりに読み戻す', () => {
  const wb = new Workbook();
  const a = wb.addSheet('First');
  const b = wb.addSheet('Second');
  const c = wb.addSheet('Third');
  a.set('A1', 1);
  b.set('B2', '二番目');
  c.set('C3', false);

  const { workbook, sheet } = readXlsBuffer(writeXlsBuffer(wb));
  assert.deepEqual(workbook.sheetNames(), ['First', 'Second', 'Third']);
  // 返る sheet は先頭シート
  assert.equal(sheet.name, 'First');
  assert.equal(workbook.getSheet('Second')!.get('B2'), '二番目');
  assert.equal(workbook.getSheet('Third')!.get('C3'), false);
});

test('readXls: ファイルパスから読み込む', () => {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-xls-'));
  try {
    const path = join(dir, 'sample.xls');
    const wb = new Workbook();
    const sh = wb.addSheet('Saved');
    sh.set('A1', 123);
    sh.set('A2', '保存された値');
    writeXls(wb, path);

    const { workbook, sheet } = readXls(path);
    assert.deepEqual(workbook.sheetNames(), ['Saved']);
    assert.equal(sheet.get('A1'), 123);
    assert.equal(sheet.get('A2'), '保存された値');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('RK / MULRK / LABEL / BOOLERR / FORMULA (数値・真偽値・エラー・文字列)', () => {
  const sheetRecords: Buffer[] = [];

  // RK: 整数 42
  const rk1 = Buffer.alloc(10);
  cellHeader(0, 0).copy(rk1, 0);
  rk1.writeUInt32LE(rkInteger(42), 6);
  sheetRecords.push(rec(0x027e, rk1));

  // RK: 浮動小数 -1.5
  const rk2 = Buffer.alloc(10);
  cellHeader(0, 1).copy(rk2, 0);
  rk2.writeUInt32LE(rkFloat(-1.5), 6);
  sheetRecords.push(rec(0x027e, rk2));

  // RK: /100 フラグ (1234 -> 12.34)
  const rk3 = Buffer.alloc(10);
  cellHeader(0, 2).copy(rk3, 0);
  rk3.writeUInt32LE((((1234 << 2) | 0x03) >>> 0), 6);
  sheetRecords.push(rec(0x027e, rk3));

  // MULRK: 行 1, 列 0..1 に 7, 8
  const mul = Buffer.alloc(4 + 6 * 2 + 2);
  mul.writeUInt16LE(1, 0);
  mul.writeUInt16LE(0, 2);
  mul.writeUInt16LE(0, 4);
  mul.writeUInt32LE(rkInteger(7), 6);
  mul.writeUInt16LE(0, 10);
  mul.writeUInt32LE(rkInteger(8), 12);
  mul.writeUInt16LE(1, 16);
  sheetRecords.push(rec(0x00bd, mul));

  // LABEL: 日本語 (直接文字列)
  sheetRecords.push(rec(0x0204, Buffer.concat([cellHeader(2, 0), unicodeString('ラベル値')])));

  // BOOLERR: 真偽値 true と エラー #NUM!
  const boolRec = Buffer.alloc(8);
  cellHeader(3, 0).copy(boolRec, 0);
  boolRec.writeUInt8(1, 6);
  boolRec.writeUInt8(0, 7);
  sheetRecords.push(rec(0x0205, boolRec));

  const errRec = Buffer.alloc(8);
  cellHeader(3, 1).copy(errRec, 0);
  errRec.writeUInt8(0x24, 6);
  errRec.writeUInt8(1, 7);
  sheetRecords.push(rec(0x0205, errRec));

  // FORMULA: 数値
  sheetRecords.push(formulaRecord(4, 0, doubleResult(3.25)));
  // FORMULA: 真偽値 true
  sheetRecords.push(formulaRecord(4, 1, specialResult(1, 1)));
  // FORMULA: エラー #DIV/0!
  sheetRecords.push(formulaRecord(4, 2, specialResult(2, 0x07)));
  // FORMULA: 文字列 + STRING レコード
  sheetRecords.push(formulaRecord(4, 3, specialResult(0, 0), Buffer.from([0x1e, 0x01, 0x00])));
  sheetRecords.push(rec(0x0207, unicodeString('数式の結果')));

  const stream = buildWorkbookStream([], sheetRecords);
  const { sheet, formulas } = readXlsBuffer(buildCfb(stream));

  assert.equal(sheet.get('A1'), 42);
  assert.equal(sheet.get('B1'), -1.5);
  assert.ok(Math.abs((sheet.get('C1') as number) - 12.34) < 1e-9);
  assert.equal(sheet.get('A2'), 7);
  assert.equal(sheet.get('B2'), 8);
  assert.equal(sheet.get('A3'), 'ラベル値');
  assert.equal(sheet.get('A4'), true);
  assert.equal(String(sheet.get('B4')), '#NUM!');
  assert.equal(sheet.get('A5'), 3.25);
  assert.equal(sheet.get('B5'), true);
  assert.equal(String(sheet.get('C5')), '#DIV/0!');
  assert.equal(sheet.get('D5'), '数式の結果');

  // formulas マップ: 4 つの FORMULA セルが登録される
  assert.deepEqual([...formulas.keys()].sort(), ['A5', 'B5', 'C5', 'D5']);
  assert.equal(formulas.get('D5'), '1E0100');
});

test('SST が CONTINUE で文字列の途中分割されても読み取れる', () => {
  // 1 個の共有文字列 "ABあい" (cch=4): 前半 2 文字は 1 バイト、後半 2 文字は 2 バイト
  const first = Buffer.alloc(8 + 2 + 1 + 2);
  first.writeUInt32LE(1, 0); // 参照数
  first.writeUInt32LE(1, 4); // ユニーク数
  first.writeUInt16LE(4, 8); // cch
  first.writeUInt8(0x00, 10); // 1 バイト文字
  first.write('AB', 11, 'latin1');

  const cont = Buffer.alloc(1 + 2 * 2);
  cont.writeUInt8(0x01, 0); // CONTINUE 先頭のオプションフラグ: 2 バイト文字
  cont.writeUInt16LE('あ'.charCodeAt(0), 1);
  cont.writeUInt16LE('い'.charCodeAt(0), 3);

  const globalExtra = [rec(0x00fc, first), rec(0x003c, cont)];

  // LABELSST: 行 0, 列 0, XF 0, SST index 0
  const labelSst = Buffer.alloc(10);
  cellHeader(0, 0).copy(labelSst, 0);
  labelSst.writeUInt32LE(0, 6);

  const stream = buildWorkbookStream(globalExtra, [rec(0x00fd, labelSst)]);
  const { sheet } = readXlsBuffer(buildCfb(stream));
  assert.equal(sheet.get('A1'), 'ABあい');
});

const oracleXls = fileURLToPath(new URL('../oracle/sample.xls', import.meta.url));

test(
  'oracle/sample.xls があれば readXls で読み込む',
  { skip: !existsSync(oracleXls) ? 'oracle/sample.xls が無いため skip' : false },
  () => {
    const { workbook, sheet } = readXls(oracleXls);
    assert.ok(workbook.sheetNames().length > 0);
    assert.equal(sheet.name, workbook.sheetNames()[0]);
  },
);
