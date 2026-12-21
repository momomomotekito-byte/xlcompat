import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { Workbook } from '../src/workbook.ts';
import { readXlsxBuffer } from '../src/xlsx.ts';
import { writeXlsxBuffer } from '../src/xlsx-writer.ts';
import { decryptXlsx, encryptXlsx, isEncrypted } from '../src/encryption.ts';

const PASSWORD = 'p@ssw0rd-日本語';

function buildSampleBook(): Workbook {
  const wb = new Workbook();
  const sheet = wb.addSheet('Sheet1');
  sheet.set('A1', 42);
  sheet.set('A2', 3.5);
  sheet.set('B1', 'こんにちは');
  sheet.set('B2', true);
  sheet.set('C1', -0.25);
  const second = wb.addSheet('Second Sheet');
  second.set('A1', 'two');
  second.set('A2', 2);
  return wb;
}

test('ラウンドトリップ: 暗号化 → 復号 → セル値が一致', () => {
  const plain = writeXlsxBuffer(buildSampleBook());
  assert.equal(isEncrypted(plain), false);

  const encrypted = encryptXlsx(plain, PASSWORD);
  assert.equal(isEncrypted(encrypted), true);
  // CFB シグネチャの先頭 8 バイト
  assert.equal(encrypted.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');

  const decrypted = decryptXlsx(encrypted, PASSWORD);
  assert.deepEqual(decrypted, plain);

  const result = readXlsxBuffer(decrypted);
  assert.deepEqual(result.workbook.sheetNames(), ['Sheet1', 'Second Sheet']);
  const sheet = result.workbook.getSheet('Sheet1');
  assert.equal(sheet?.get('A1'), 42);
  assert.equal(sheet?.get('A2'), 3.5);
  assert.equal(sheet?.get('B1'), 'こんにちは');
  assert.equal(sheet?.get('B2'), true);
  assert.equal(sheet?.get('C1'), -0.25);
  const second = result.workbook.getSheet('Second Sheet');
  assert.equal(second?.get('A1'), 'two');
  assert.equal(second?.get('A2'), 2);
});

test('誤ったパスワードは例外', () => {
  const plain = writeXlsxBuffer(buildSampleBook());
  const encrypted = encryptXlsx(plain, PASSWORD);
  assert.throws(() => decryptXlsx(encrypted, 'wrong-password'), /password/i);
  // 正しいパスワードなら通る
  assert.deepEqual(decryptXlsx(encrypted, PASSWORD), plain);
});

test('空のブック (シート 1 枚・セルなし)', () => {
  const wb = new Workbook();
  wb.addSheet('Empty');
  const plain = writeXlsxBuffer(wb);

  const encrypted = encryptXlsx(plain, PASSWORD);
  assert.equal(isEncrypted(encrypted), true);

  const decrypted = decryptXlsx(encrypted, PASSWORD);
  assert.deepEqual(decrypted, plain);

  const result = readXlsxBuffer(decrypted);
  assert.deepEqual(result.workbook.sheetNames(), ['Empty']);
  assert.equal(result.workbook.getSheet('Empty')?.get('A1'), null);
});

test('空パスワードと大きなパッケージ (複数セグメント)', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Big');
  // 4096 バイトを超えるセル列を作り、複数セグメントの経路を通す
  for (let row = 1; row <= 2000; row++) {
    sheet.set(`A${row}`, `row-${row}-${'x'.repeat(20)}`);
  }
  const plain = writeXlsxBuffer(wb);
  assert.ok(plain.length > 4096);

  const encrypted = encryptXlsx(plain, '');
  const decrypted = decryptXlsx(encrypted, '');
  assert.deepEqual(decrypted, plain);
  const result = readXlsxBuffer(decrypted);
  assert.equal(result.workbook.getSheet('Big')?.get('A2000'), `row-2000-${'x'.repeat(20)}`);
});

test('Excel が作成した Agile Encryption ファイルを復号できる (oracle)', () => {
  const oraclePath = fileURLToPath(new URL('../oracle/excel-encrypted.xlsx', import.meta.url));
  const encrypted = readFileSync(oraclePath);
  assert.equal(isEncrypted(encrypted), true);

  const decrypted = decryptXlsx(encrypted, 'secret');
  const result = readXlsxBuffer(decrypted);
  assert.deepEqual(result.workbook.sheetNames(), ['Data', 'Sheet1']);

  // oracle/sample.xlsx (Excel が暗号化する前の元ファイル) と同じセル値になる
  const data = result.workbook.getSheet('Data');
  assert.equal(data?.get('A1'), 123);
  assert.equal(data?.get('A2'), 77);
  const sheet1 = result.workbook.getSheet('Sheet1');
  assert.equal(sheet1?.get('A1'), 10);
  assert.equal(sheet1?.get('A2'), 20);
  assert.equal(sheet1?.get('A3'), 30);

  // 誤ったパスワードは verifier で弾かれる
  assert.throws(() => decryptXlsx(encrypted, 'wrong-password'), /password/i);
});
