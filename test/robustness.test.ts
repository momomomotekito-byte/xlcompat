/**
 * 異常入力に対する計算エンジンの堅牢性テスト。
 *
 * 方針: 「クラッシュしない・ハングしない・意味のあるエラーを返す」ことを検証する。
 * 既存の実装は変更せず、公開 API (readXlsxBuffer / parseFormula / recalc) だけを使う。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync } from 'node:zlib';
import {
  readXlsxBuffer,
  parseFormula,
  recalc,
  XlError,
} from '../src/index.ts';

// ---------------------------------------------------------------------------
// 補助: 結果を例外にせず取り出す (ハングしていないことを時間で確認するため)
// ---------------------------------------------------------------------------

type Outcome<T> = { ok: true; value: T } | { ok: false; error: unknown };

function capture<T>(fn: () => T): Outcome<T> {
  try {
    return { ok: true, value: fn() };
  } catch (error) {
    return { ok: false, error };
  }
}

function elapsedMs(fn: () => void): number {
  const start = performance.now();
  fn();
  return performance.now() - start;
}

// ---------------------------------------------------------------------------
// 補助: テスト用の最小 ZIP ビルダ (CRC は検証されないので 0 でよい)
// ---------------------------------------------------------------------------

interface ZipFile {
  name: string;
  data: Buffer;
  /** 0 = 無圧縮, 8 = deflate */
  method?: number;
}

function makeZip(files: ZipFile[]): Buffer {
  const parts: Buffer[] = [];
  const centralParts: Buffer[] = [];
  let offset = 0;

  for (const f of files) {
    const name = Buffer.from(f.name, 'utf8');
    const method = f.method ?? 0;
    const payload = method === 8 ? deflateRawSync(f.data) : f.data;

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt32LE(0, 10);
    local.writeUInt32LE(0, 14);
    local.writeUInt32LE(payload.length, 18);
    local.writeUInt32LE(f.data.length, 22);
    local.writeUInt16LE(name.length, 26);
    local.writeUInt16LE(0, 28);
    parts.push(local, name, payload);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt32LE(0, 12);
    central.writeUInt32LE(0, 16);
    central.writeUInt32LE(payload.length, 20);
    central.writeUInt32LE(f.data.length, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt16LE(0, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(0, 38);
    central.writeUInt32LE(offset, 42);
    centralParts.push(central, name);

    offset += local.length + name.length + payload.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return Buffer.concat([...parts, centralBuf, eocd]);
}

const WORKBOOK_XML = Buffer.from(
  '<?xml version="1.0" encoding="UTF-8"?>' +
    '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>' +
    '</workbook>',
  'utf8',
);

// ---------------------------------------------------------------------------
// 1. 壊れた ZIP (ランダムバイト)
// ---------------------------------------------------------------------------
test('1. ランダムバイトは ZIP として拒否される', { timeout: 10_000 }, () => {
  const bytes = Buffer.alloc(1024);
  let x = 12345;
  for (let i = 0; i < bytes.length; i++) {
    x = (x * 1103515245 + 12345) >>> 0;
    bytes[i] = (x >>> 16) & 0xff;
  }
  assert.throws(() => readXlsxBuffer(bytes), /ZIP/);
});

// ---------------------------------------------------------------------------
// 2. 空の Buffer
// ---------------------------------------------------------------------------
test('2. 空の Buffer は ZIP として拒否される', { timeout: 10_000 }, () => {
  assert.throws(() => readXlsxBuffer(Buffer.alloc(0)), /ZIP/);
});

// ---------------------------------------------------------------------------
// 3. ZIP だが必須パーツ (xl/workbook.xml) がない
// ---------------------------------------------------------------------------
test('3. 必須パーツのない ZIP は意味のあるエラーになる', { timeout: 10_000 }, () => {
  const zip = makeZip([{ name: 'hello.txt', data: Buffer.from('not an xlsx') }]);
  assert.throws(() => readXlsxBuffer(zip), /workbook\.xml/);
});

// ---------------------------------------------------------------------------
// 4. XML が壊れた sheet
// ---------------------------------------------------------------------------
test('4. 壊れた sheet XML は XML エラーになる', { timeout: 10_000 }, () => {
  const zip = makeZip([
    { name: 'xl/workbook.xml', data: WORKBOOK_XML },
    {
      name: 'xl/worksheets/sheet1.xml',
      // </worksheet> と </sheetData> が無い (EOF で壊れている)
      data: Buffer.from('<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row>', 'utf8'),
    },
  ]);
  assert.throws(() => readXlsxBuffer(zip), /XML/);
});

// ---------------------------------------------------------------------------
// 5. 空の数式
// ---------------------------------------------------------------------------
test('5. 空の数式は parseFormula と recalc で一貫して例外になる', { timeout: 10_000 }, () => {
  const parsed = capture(() => parseFormula(''));
  const evaluated = capture(() => recalc(''));

  assert.equal(parsed.ok, false);
  assert.equal(evaluated.ok, false);
  if (!parsed.ok && !evaluated.ok) {
    assert.ok(parsed.error instanceof Error);
    assert.ok(evaluated.error instanceof Error);
    // 同じ種類のエラーであること (片方だけ別物、という不整合を許さない)
    assert.equal((parsed.error as Error).name, (evaluated.error as Error).name);
  }
});

// ---------------------------------------------------------------------------
// 6. 深くネストした括弧 (100 段)
// ---------------------------------------------------------------------------
test('6. 100 段のネストした括弧は評価できる', { timeout: 10_000 }, () => {
  const formula = '=' + '('.repeat(100) + '1' + ')'.repeat(100);
  assert.equal(recalc(formula), 1);
});

// ---------------------------------------------------------------------------
// 7. 非常に長い数式 (10 万文字)
// ---------------------------------------------------------------------------
test('7. 10 万文字の数式はハングせず、結果か例外を返す', { timeout: 20_000 }, () => {
  // '1+1+...+1' でちょうど 100000 文字
  const formula = '=1' + '+1'.repeat(49_999);
  assert.equal(formula.length, 100_000);

  const outcome = capture(() => recalc(formula));
  if (outcome.ok) {
    assert.equal(outcome.value, 50_000);
    return;
  }
  // 既知の制限: 評価器は左結合の木を再帰で辿るため、この規模では
  // スタックオーバーフロー (RangeError) になることがある。
  // ただし「ハング」や「別種のクラッシュ (TypeError 等)」ではないことを確認する。
  assert.ok(outcome.error instanceof RangeError, `予期しない例外: ${String(outcome.error)}`);
});

// ---------------------------------------------------------------------------
// 8. パーセントの連続
// ---------------------------------------------------------------------------
test('8. パーセントの連続は 100 の累乗で割られる', { timeout: 10_000 }, () => {
  const v = recalc('=1%%%%%%%%%%');
  assert.equal(typeof v, 'number');
  assert.ok(Math.abs((v as number) - 1e-20) < 1e-30);
});

// ---------------------------------------------------------------------------
// 9. 不正な文字
// ---------------------------------------------------------------------------
test('9. 不正な文字 @ はパースエラーになる', { timeout: 10_000 }, () => {
  assert.throws(() => recalc('=1+@'), /Unexpected|Expected/);
});

// ---------------------------------------------------------------------------
// 10. 行・列の範囲外参照
// ---------------------------------------------------------------------------
test('10. 範囲外の参照はクラッシュせず値かエラーを返す', { timeout: 10_000 }, () => {
  for (const formula of ['=XFE1', '=A1048577']) {
    const outcome = capture(() => recalc(formula));
    assert.ok(outcome.ok, `${formula} が例外: ${outcome.ok ? '' : String(outcome.error)}`);
    if (outcome.ok) {
      // 現状は null (空セル扱い)。#REF! などのエラーでも許容する。
      assert.ok(
        outcome.value === null || outcome.value instanceof XlError,
        `${formula} の結果が想定外: ${String(outcome.value)}`,
      );
    }
  }
});

// ---------------------------------------------------------------------------
// 11. 数値の極端値
// ---------------------------------------------------------------------------
test('11. 1E308*10 はクラッシュせず数値かエラーを返す', { timeout: 10_000 }, () => {
  const outcome = capture(() => recalc('=1E308*10'));
  assert.ok(outcome.ok, `例外: ${outcome.ok ? '' : String(outcome.error)}`);
  if (outcome.ok) {
    assert.ok(
      typeof outcome.value === 'number' || outcome.value instanceof XlError,
      `想定外の型: ${String(outcome.value)}`,
    );
  }
});

// ---------------------------------------------------------------------------
// 12. 0/0
// ---------------------------------------------------------------------------
test('12. 0/0 は #DIV/0! になる', { timeout: 10_000 }, () => {
  const v = recalc('=0/0');
  assert.ok(v instanceof XlError);
  assert.equal((v as XlError).code, '#DIV/0!');
});

// ---------------------------------------------------------------------------
// 13. 文字列の未終端
// ---------------------------------------------------------------------------
test('13. 未終端の文字列はパースエラーになる', { timeout: 10_000 }, () => {
  assert.throws(() => recalc('=("abc'), /Expected|Unexpected|Unterminated/);
});

// ---------------------------------------------------------------------------
// 14. ZIP 爆弾 (高い圧縮率) -- ハングしないことだけを確認する
// ---------------------------------------------------------------------------
test('14. 高圧縮 ZIP でもハングせず有限時間で終わる', { timeout: 20_000 }, () => {
  // 4 MiB の 'A' を deflate すると数 KiB になる。巨大すぎないサイズに抑える。
  const bomb = makeZip([
    { name: 'xl/workbook.xml', data: Buffer.alloc(4 * 1024 * 1024, 0x41), method: 8 },
  ]);

  let outcome: Outcome<unknown> | undefined;
  const ms = elapsedMs(() => {
    outcome = capture(() => readXlsxBuffer(bomb));
  });

  assert.ok(outcome !== undefined);
  assert.ok(ms < 10_000, `ハングの疑い: ${ms.toFixed(0)}ms`);
  // XML でないので例外が期待値。少なくとも意味のある Error であること。
  if (!outcome.ok) {
    assert.ok(outcome.error instanceof Error);
    assert.match((outcome.error as Error).message, /XML|ZIP|xlsx/);
  }
});

// ---------------------------------------------------------------------------
// 15. 巨大な配列を要求する関数 (現実的なサイズに縮小)
// ---------------------------------------------------------------------------
test('15. SEQUENCE(1000,100) はメモリを暴走させず評価できる', { timeout: 20_000 }, () => {
  // 100000 セル。10 万 × 1000 のような暴走サイズはテストでは作らない。
  const v = recalc('=SEQUENCE(1000,100)');
  assert.equal(v, 1); // recalc は左上の要素を返す
});
