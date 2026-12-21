/**
 * .xls (BIFF8) の FORMULA レコードと Ptg トークン列のラウンドトリップテスト。
 *
 * 書き出した .xls を自前の CFB/BIFF リーダで読み戻し、
 *   - キャッシュされた計算結果 (8 バイト)
 *   - rgce (Ptg 列) をデコードした AST
 * を検証する。AST は serializeFormula -> recalc で再評価し、元の値と比較する。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../src/workbook.ts';
import { Sheet, formatRef } from '../src/sheet.ts';
import { recalc } from '../src/index.ts';
import { parseFormula } from '../src/parser.ts';
import type { Node } from '../src/parser.ts';
import { serializeFormula } from '../src/serialize.ts';
import { writeXlsBuffer } from '../src/xls-writer.ts';
import { ERROR_CODES, FUNCTION_IDS, PTG, encodePtgs } from '../src/xls-ptg.ts';
import { XlError } from '../src/value.ts';
import type { ExcelErrorCode, ExcelValue } from '../src/value.ts';

// ---------------------------------------------------------------------------
// テスト用 CFB リーダ (xls-writer.test.ts と同じ最小実装)
// ---------------------------------------------------------------------------

const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;

function readCfbStreams(buf: Buffer): Map<string, Buffer> {
  assert.equal(buf.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1', 'CFB シグネチャ');
  const sectorSize = 1 << buf.readUInt16LE(30);
  const miniSectorSize = 1 << buf.readUInt16LE(32);
  const numFatSectors = buf.readUInt32LE(44);
  const dirStart = buf.readUInt32LE(48);
  const miniCutoff = buf.readUInt32LE(56);
  const miniFatStart = buf.readUInt32LE(60);
  const numMiniFatSectors = buf.readUInt32LE(64);

  const sector = (n: number): Buffer =>
    buf.subarray(512 + n * sectorSize, 512 + (n + 1) * sectorSize);

  const fatSectorIds: number[] = [];
  for (let i = 0; i < 109; i++) {
    const id = buf.readUInt32LE(76 + i * 4);
    if (id !== FREESECT && id !== ENDOFCHAIN) fatSectorIds.push(id);
  }
  assert.equal(fatSectorIds.length, numFatSectors, 'FAT セクタ数');

  const fat: number[] = [];
  for (const id of fatSectorIds) {
    const sec = sector(id);
    for (let i = 0; i < sectorSize / 4; i++) fat.push(sec.readUInt32LE(i * 4));
  }

  const readChain = (start: number): Buffer => {
    const parts: Buffer[] = [];
    let cur = start;
    const seen = new Set<number>();
    while (cur !== ENDOFCHAIN && cur !== FREESECT) {
      assert.ok(!seen.has(cur), 'FAT チェーンが循環している');
      seen.add(cur);
      parts.push(sector(cur));
      cur = fat[cur] ?? ENDOFCHAIN;
    }
    return Buffer.concat(parts);
  };

  const dirData = readChain(dirStart);
  interface DirEntry {
    name: string;
    type: number;
    start: number;
    size: number;
  }
  const entries: DirEntry[] = [];
  for (let off = 0; off + 128 <= dirData.length; off += 128) {
    const nameLen = dirData.readUInt16LE(off + 64);
    const type = dirData.readUInt8(off + 66);
    if (type === 0) continue;
    entries.push({
      name: dirData.subarray(off, off + Math.max(0, nameLen - 2)).toString('utf16le'),
      type,
      start: dirData.readUInt32LE(off + 116),
      size: dirData.readUInt32LE(off + 120),
    });
  }

  const root = entries.find((e) => e.type === 5);
  assert.ok(root, 'ルートエントリ');
  const miniStream = root.size > 0 ? readChain(root.start).subarray(0, root.size) : Buffer.alloc(0);

  const miniFat: number[] = [];
  if (numMiniFatSectors > 0) {
    const data = readChain(miniFatStart);
    for (let i = 0; i < data.length / 4; i++) miniFat.push(data.readUInt32LE(i * 4));
  }

  const readMiniChain = (start: number, size: number): Buffer => {
    const parts: Buffer[] = [];
    let cur = start;
    const seen = new Set<number>();
    while (cur !== ENDOFCHAIN && cur !== FREESECT && parts.length * miniSectorSize < size) {
      assert.ok(!seen.has(cur), 'ミニ FAT チェーンが循環している');
      seen.add(cur);
      parts.push(miniStream.subarray(cur * miniSectorSize, (cur + 1) * miniSectorSize));
      cur = miniFat[cur] ?? ENDOFCHAIN;
    }
    return Buffer.concat(parts).subarray(0, size);
  };

  const out = new Map<string, Buffer>();
  for (const e of entries) {
    if (e.type !== 2) continue;
    const data =
      e.size < miniCutoff ? readMiniChain(e.start, e.size) : readChain(e.start).subarray(0, e.size);
    out.set(e.name, Buffer.from(data));
  }
  return out;
}

// ---------------------------------------------------------------------------
// テスト用 BIFF8 リーダ (FORMULA / STRING に焦点)
// ---------------------------------------------------------------------------

interface BiffRecord {
  id: number;
  data: Buffer;
}

function splitRecords(stream: Buffer): BiffRecord[] {
  const records: BiffRecord[] = [];
  let p = 0;
  while (p + 4 <= stream.length) {
    const id = stream.readUInt16LE(p);
    const size = stream.readUInt16LE(p + 2);
    records.push({ id, data: stream.subarray(p + 4, p + 4 + size) });
    p += 4 + size;
  }
  return records;
}

/** XLUnicodeString (cch 2 バイト版)。STRING レコードの中身。 */
function readUnicodeString(data: Buffer): string {
  const cch = data.readUInt16LE(0);
  const flags = data.readUInt8(2);
  const chars = data.subarray(3);
  return flags & 0x01 ? chars.subarray(0, cch * 2).toString('utf16le') : chars.subarray(0, cch).toString('latin1');
}

const ERROR_NAMES: Record<number, string> = Object.fromEntries(
  Object.entries(ERROR_CODES).map(([name, code]) => [code, name]),
);

interface FormulaCell {
  ref: string;
  row: number;
  col: number;
  xf: number;
  grbit: number;
  chn: number;
  cce: number;
  rgce: Buffer;
  /** キャッシュ結果 (STRING レコードがあればその文字列) */
  result: ExcelValue;
  /** STRING レコードが続いていたか */
  hasStringRecord: boolean;
}

function readFormulaCells(stream: Buffer): Map<string, FormulaCell> {
  const records = splitRecords(stream);
  const cells = new Map<string, FormulaCell>();

  // 先頭の BOUNDSHEET から最初のシート位置を得る。
  let sheetPos = -1;
  for (const r of records) {
    if (r.id === 0x0085) {
      sheetPos = r.data.readUInt32LE(0);
      break;
    }
  }
  assert.ok(sheetPos >= 0, 'BOUNDSHEET がある');

  let p = sheetPos;
  while (p + 4 <= stream.length) {
    const id = stream.readUInt16LE(p);
    const size = stream.readUInt16LE(p + 2);
    const data = stream.subarray(p + 4, p + 4 + size);
    p += 4 + size;
    if (id === 0x000a) break; // EOF

    if (id !== 0x0006) continue; // FORMULA のみ

    const row = data.readUInt16LE(0);
    const col = data.readUInt16LE(2);
    const xf = data.readUInt16LE(4);
    const raw = data.subarray(6, 14);
    const grbit = data.readUInt16LE(14);
    const chn = data.readUInt32LE(16);
    const cce = data.readUInt16LE(20);
    const rgce = data.subarray(22, 22 + cce);

    // 直後の STRING レコード (0x0207) を確認する。
    let result: ExcelValue;
    let hasStringRecord = false;
    if (p + 4 <= stream.length && stream.readUInt16LE(p) === 0x0207) {
      const strSize = stream.readUInt16LE(p + 2);
      const strData = stream.subarray(p + 4, p + 4 + strSize);
      p += 4 + strSize;
      hasStringRecord = true;
      result = readUnicodeString(strData);
    } else {
      // BIFF8 の特殊結果: result[6..7] = 0xFFFF、result[0..1] = kind、result[2] = 値
      const isSpecial = raw.readUInt16LE(6) === 0xffff;
      if (!isSpecial) {
        result = raw.readDoubleLE(0);
      } else {
        const kind = raw.readUInt16LE(0);
        if (kind === 1) result = raw.readUInt8(2) !== 0;
        else if (kind === 2) result = new XlError((ERROR_NAMES[raw.readUInt8(2)] ?? '#VALUE!') as ExcelErrorCode);
        else if (kind === 3) result = null;
        else result = '';
      }
    }

    cells.set(formatRef(col, row), { ref: formatRef(col, row), row, col, xf, grbit, chn, cce, rgce, result, hasStringRecord });
  }
  return cells;
}

function readXlsFormulas(buf: Buffer): Map<string, FormulaCell> {
  const streams = readCfbStreams(buf);
  const workbook = streams.get('Workbook');
  assert.ok(workbook, 'Workbook ストリームが存在する');
  return readFormulaCells(workbook);
}

/** Workbook ストリーム全体であるレコード ID が何回現れるか数える。 */
function countRecords(buf: Buffer, id: number): number {
  const workbook = readCfbStreams(buf).get('Workbook');
  assert.ok(workbook, 'Workbook ストリームが存在する');
  return splitRecords(workbook).filter((r) => r.id === id).length;
}

// ---------------------------------------------------------------------------
// テスト用 Ptg デコーダ (AST に戻す)
// ---------------------------------------------------------------------------

const BINARY_BY_PTG: Record<number, string> = {
  [PTG.tAdd]: '+',
  [PTG.tSub]: '-',
  [PTG.tMul]: '*',
  [PTG.tDiv]: '/',
  [PTG.tPower]: '^',
  [PTG.tConcat]: '&',
  [PTG.tLT]: '<',
  [PTG.tLE]: '<=',
  [PTG.tEQ]: '=',
  [PTG.tGE]: '>=',
  [PTG.tGT]: '>',
  [PTG.tNE]: '<>',
};

const FUNC_BY_ID: Record<number, string> = Object.fromEntries(
  Object.entries(FUNCTION_IDS).map(([name, id]) => [id, name]),
);

interface Cursor {
  buf: Buffer;
  pos: number;
}

function decodePtg(c: Cursor): Node {
  const id = c.buf.readUInt8(c.pos);
  c.pos += 1;
  const u16 = (): number => {
    const v = c.buf.readUInt16LE(c.pos);
    c.pos += 2;
    return v;
  };

  switch (id) {
    case PTG.tNum: {
      const value = c.buf.readDoubleLE(c.pos);
      c.pos += 8;
      return { kind: 'number', value };
    }
    case PTG.tStr: {
      const cch = c.buf.readUInt8(c.pos);
      const flags = c.buf.readUInt8(c.pos + 1);
      c.pos += 2;
      let value: string;
      if (flags & 0x01) {
        value = c.buf.subarray(c.pos, c.pos + cch * 2).toString('utf16le');
        c.pos += cch * 2;
      } else {
        value = c.buf.subarray(c.pos, c.pos + cch).toString('latin1');
        c.pos += cch;
      }
      return { kind: 'string', value };
    }
    case PTG.tBool: {
      const value = c.buf.readUInt8(c.pos) !== 0;
      c.pos += 1;
      return { kind: 'boolean', value };
    }
    case PTG.tErr: {
      const code = c.buf.readUInt8(c.pos);
      c.pos += 1;
      return { kind: 'error', code: ERROR_NAMES[code] ?? '#VALUE!' };
    }
    case PTG.tRef:
    case PTG.tRefV: {
      const row = u16() - 1;
      const col = u16() - 1;
      return { kind: 'ref', ref: formatRef(col, row) };
    }
    case PTG.tArea:
    case PTG.tAreaV: {
      const row1 = u16() - 1;
      const row2 = u16() - 1;
      const col1 = u16() - 1;
      const col2 = u16() - 1;
      return { kind: 'range', from: formatRef(col1, row1), to: formatRef(col2, row2) };
    }
    case PTG.tFuncVar:
    case PTG.tFuncVarV: {
      const fnId = u16();
      const argc = c.buf.readUInt8(c.pos);
      c.pos += 1;
      const args: Node[] = [];
      for (let i = 0; i < argc; i++) args.push(decodePtg(c));
      return { kind: 'func', name: FUNC_BY_ID[fnId] ?? `FN_${fnId}`, args };
    }
    case PTG.tParen:
      return decodePtg(c);
    case PTG.tPercent:
      return { kind: 'percent', expr: decodePtg(c) };
    case PTG.tUplus:
      return { kind: 'unary', op: '+', expr: decodePtg(c) };
    case PTG.tUminus:
      return { kind: 'unary', op: '-', expr: decodePtg(c) };
    default: {
      const op = BINARY_BY_PTG[id];
      if (op === undefined) throw new Error(`未知の Ptg: 0x${id.toString(16)}`);
      return { kind: 'binary', op, left: decodePtg(c), right: decodePtg(c) };
    }
  }
}

function decodePtgs(rgce: Buffer): Node {
  const c: Cursor = { buf: rgce, pos: 0 };
  const node = decodePtg(c);
  assert.equal(c.pos, rgce.length, 'Ptg 列を最後まで読む');
  return node;
}

// ---------------------------------------------------------------------------
// テスト
// ---------------------------------------------------------------------------

/** エラーはインスタンスではなくコードで比較する。 */
function assertSameValue(actual: ExcelValue, expected: ExcelValue, msg?: string): void {
  if (expected instanceof XlError) {
    assert.ok(actual instanceof XlError, msg);
    assert.equal(actual.code, expected.code, msg);
  } else {
    assert.deepEqual(actual, expected, msg);
  }
}

function baseSheet(): Sheet {
  const sheet = new Sheet('Sheet1');
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  sheet.set('A3', 3);
  sheet.set('B1', 10);
  return sheet;
}

test('FORMULA レコード: 数式ごとに値と AST をラウンドトリップ', () => {
  const formulas = ['=A1+B1', '=SUM(A1:A3)', '=IF(A1>0,1,2)', '=ROUND(1.5,0)', '=A1*2+1'];
  const sheet = baseSheet();
  const wb = new Workbook();
  wb.addExistingSheet(sheet);
  formulas.forEach((f, i) => {
    const ref = `D${i + 1}`;
    sheet.set(ref, recalc(f, sheet) as ExcelValue);
    sheet.setFormula(ref, f);
  });

  const buf = writeXlsBuffer(wb);
  const cells = readXlsFormulas(buf);
  formulas.forEach((f, i) => {
    const cell = cells.get(`D${i + 1}`);
    assert.ok(cell, `${f} の FORMULA レコードがある`);
    assert.equal(cell.cce, cell.rgce.length, 'cce = rgce の長さ');
    assert.equal(cell.grbit, 0, 'grbit = 0');
    assert.equal(cell.chn, 0, 'chn = 0');
    assert.ok(cell.xf >= 0, 'xf が入っている');

    const expected = recalc(f, sheet);
    assertSameValue(cell.result, expected, `${f} のキャッシュ結果`);

    const decoded = decodePtgs(cell.rgce);
    const roundtrip = serializeFormula(decoded);
    assertSameValue(recalc('=' + roundtrip, sheet), expected, `${f} -> ${roundtrip} の再評価`);
  });

  // 数式セルは FORMULA だけを書き、NUMBER などを二重に書かない。
  assert.equal(countRecords(buf, 0x0006), formulas.length, 'FORMULA レコード数');
  assert.equal(countRecords(buf, 0x0203), 4, 'NUMBER は値セル A1..A3, B1 のみ');
  assert.equal(countRecords(buf, 0x00fd), 0, '文字列の値セルはない');
});

test('値を持たない数式セルも FORMULA レコードを書く', () => {
  const sheet = baseSheet();
  const wb = new Workbook();
  wb.addExistingSheet(sheet);
  sheet.setFormula('D1', '=1+1');

  const cell = readXlsFormulas(writeXlsBuffer(wb)).get('D1');
  assert.ok(cell, 'FORMULA レコードがある');
  assert.equal(cell.result, null, '空のキャッシュ結果');
  assert.equal(recalc('=' + serializeFormula(decodePtgs(cell.rgce)), sheet), 2);
});

test('文字列結果は STRING レコードで読める', () => {
  const sheet = baseSheet();
  const wb = new Workbook();
  wb.addExistingSheet(sheet);
  sheet.set('D1', 'yes');
  sheet.setFormula('D1', '=IF(A1>0,"yes","no")');

  const cells = readXlsFormulas(writeXlsBuffer(wb));
  const cell = cells.get('D1');
  assert.ok(cell);
  assert.equal(cell.hasStringRecord, true, 'STRING レコードが続く');
  assert.equal(cell.result, 'yes');
  assert.equal(recalc('=' + serializeFormula(decodePtgs(cell.rgce)), sheet), 'yes');
});

test('真偽値結果の専用エンコード', () => {
  const sheet = baseSheet();
  const wb = new Workbook();
  wb.addExistingSheet(sheet);
  sheet.set('D1', true);
  sheet.setFormula('D1', '=A1>0');

  const cell = readXlsFormulas(writeXlsBuffer(wb)).get('D1');
  assert.ok(cell);
  assert.equal(cell.result, true);
  assert.equal(cell.hasStringRecord, false);
  assert.equal(recalc('=' + serializeFormula(decodePtgs(cell.rgce)), sheet), true);
});

test('未対応の関数は数式を書かず値だけ書く', () => {
  const sheet = baseSheet();
  const wb = new Workbook();
  wb.addExistingSheet(sheet);
  sheet.set('D1', 42);
  sheet.setFormula('D1', '=UNKNOWN_FN(A1)');

  const cells = readXlsFormulas(writeXlsBuffer(wb));
  assert.equal(cells.has('D1'), false, 'FORMULA レコードを書かない');
});

test('Ptg の各トークン (V クラス含む) のラウンドトリップ', () => {
  const formulas = [
    '=1',
    '=3.25',
    '="abc"',
    '="日本語"',
    '=TRUE',
    '=#DIV/0!',
    '=A1',
    '=A1:A3',
    '=50%',
    '=-A1',
    '=+A1',
    '=A1&B1',
    '=A1<=B1',
    '=A1<>B1',
    '=SUM(A1:A3,10)',
    '=MAX(A1:A3)*2+1',
  ];
  const sheet = baseSheet();
  for (const f of formulas) {
    const ast = parseFormula(f);
    const rgce = encodePtgs(ast, true); // V クラス (tRefV/tAreaV/tFuncVarV) を出させる
    assert.ok(rgce, `${f} はエンコードできる`);
    const decoded = decodePtgs(rgce);
    assertSameValue(recalc('=' + serializeFormula(decoded), sheet), recalc(f, sheet), `${f} のラウンドトリップ`);
  }
});

test('参照の Ptg は 1 始まり座標で、V クラスは 0x20 ビットが立つ', () => {
  const ref = encodePtgs(parseFormula('=A1'))!;
  assert.equal(ref.readUInt8(0), PTG.tRef);
  assert.equal(ref.readUInt16LE(1), 1, '行 1 (1 始まり)');
  assert.equal(ref.readUInt16LE(3), 1, '列 A = 1 (1 始まり)');

  const refV = encodePtgs(parseFormula('=A1'), true)!;
  assert.equal(refV.readUInt8(0), PTG.tRefV);

  const area = encodePtgs(parseFormula('=A1:B2'))!;
  assert.equal(area.readUInt8(0), PTG.tArea);
  assert.deepEqual(
    [area.readUInt16LE(1), area.readUInt16LE(3), area.readUInt16LE(5), area.readUInt16LE(7)],
    [1, 2, 1, 2],
  );

  const sum = encodePtgs(parseFormula('=SUM(A1)'))!;
  assert.equal(sum.readUInt8(0), PTG.tFuncVar);
  assert.equal(sum.readUInt16LE(1), FUNCTION_IDS.SUM);
  assert.equal(sum.readUInt8(3), 1, '引数数 1');
});
