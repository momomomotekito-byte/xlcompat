import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Workbook } from '../src/workbook.ts';
import { formatRef } from '../src/sheet.ts';
import { writeXls, writeXlsBuffer } from '../src/xls-writer.ts';
import { XlError } from '../src/value.ts';
import type { ExcelErrorCode, ExcelValue } from '../src/value.ts';

// ---------------------------------------------------------------------------
// テスト用 CFB リーダ
// ---------------------------------------------------------------------------

const ENDOFCHAIN = 0xfffffffe;
const FREESECT = 0xffffffff;

function readCfbStreams(buf: Buffer): Map<string, Buffer> {
  assert.equal(buf.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1', 'CFB シグネチャ');
  const sectorSize = 1 << buf.readUInt16LE(30);
  const miniSectorSize = 1 << buf.readUInt16LE(32);
  const numDirSectors = buf.readUInt32LE(40);
  const numFatSectors = buf.readUInt32LE(44);
  const dirStart = buf.readUInt32LE(48);
  const miniCutoff = buf.readUInt32LE(56);
  const miniFatStart = buf.readUInt32LE(60);
  const numMiniFatSectors = buf.readUInt32LE(64);
  const difatStart = buf.readUInt32LE(68);
  const numDifatSectors = buf.readUInt32LE(72);

  const sector = (n: number): Buffer =>
    buf.subarray(512 + n * sectorSize, 512 + (n + 1) * sectorSize);

  // FAT セクタの一覧 (ヘッダ DIFAT + DIFAT セクタ)
  const fatSectorIds: number[] = [];
  for (let i = 0; i < 109; i++) {
    const id = buf.readUInt32LE(76 + i * 4);
    if (id !== FREESECT && id !== ENDOFCHAIN) fatSectorIds.push(id);
  }
  let difat = difatStart;
  for (let i = 0; i < numDifatSectors && difat !== ENDOFCHAIN; i++) {
    const sec = sector(difat);
    const per = sectorSize / 4 - 1;
    for (let j = 0; j < per; j++) {
      const id = sec.readUInt32LE(j * 4);
      if (id !== FREESECT && id !== ENDOFCHAIN) fatSectorIds.push(id);
    }
    difat = sec.readUInt32LE(per * 4);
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

  let dirData = readChain(dirStart);
  if (numDirSectors > 0) dirData = dirData.subarray(0, numDirSectors * sectorSize);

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
    const name = dirData.subarray(off, off + Math.max(0, nameLen - 2)).toString('utf16le');
    const size = dirData.readUInt32LE(off + 120);
    entries.push({ name, type, start: dirData.readUInt32LE(off + 116), size });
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
// テスト用 BIFF8 リーダ
// ---------------------------------------------------------------------------

interface BiffRecord {
  id: number;
  data: Buffer;
}

interface ReadSheet {
  name: string;
  cells: Map<string, ExcelValue>;
}

interface ReadWorkbook {
  date1904: boolean;
  sheets: ReadSheet[];
}

const ERROR_NAMES: Record<number, string> = {
  0x00: '#NULL!',
  0x07: '#DIV/0!',
  0x0f: '#VALUE!',
  0x17: '#REF!',
  0x1d: '#NAME?',
  0x24: '#NUM!',
  0x2a: '#N/A',
};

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

function parseSst(data: Buffer): string[] {
  const unique = data.readUInt32LE(4);
  const out: string[] = [];
  let p = 8;
  for (let n = 0; n < unique; n++) {
    const cch = data.readUInt16LE(p);
    p += 2;
    const flags = data.readUInt8(p);
    p += 1;
    if (flags & 0x08) p += 2; // リッチテキストの書式 run 数
    if (flags & 0x04) p += 4; // 拡張データ長
    if (flags & 0x01) {
      out.push(data.subarray(p, p + cch * 2).toString('utf16le'));
      p += cch * 2;
    } else {
      out.push(data.subarray(p, p + cch).toString('latin1'));
      p += cch;
    }
  }
  return out;
}

function readBiff(stream: Buffer): ReadWorkbook {
  const records = splitRecords(stream);

  let date1904 = false;
  const boundsheets: { pos: number; name: string }[] = [];
  let sst: string[] = [];

  for (let i = 0; i < records.length; i++) {
    const r = records[i]!;
    if (r.id === 0x0022) {
      date1904 = r.data.readUInt16LE(0) === 1;
    } else if (r.id === 0x0085) {
      const pos = r.data.readUInt32LE(0);
      const cch = r.data.readUInt8(6);
      const flags = r.data.readUInt8(7);
      const name =
        flags & 0x01
          ? r.data.subarray(8, 8 + cch * 2).toString('utf16le')
          : r.data.subarray(8, 8 + cch).toString('latin1');
      boundsheets.push({ pos, name });
    } else if (r.id === 0x00fc) {
      const chunks = [r.data];
      let j = i + 1;
      while (j < records.length && records[j]!.id === 0x003c) {
        chunks.push(records[j]!.data);
        j++;
      }
      sst = parseSst(Buffer.concat(chunks));
      i = j - 1;
    }
  }

  const sheets: ReadSheet[] = boundsheets.map((bs) => {
    const cells = new Map<string, ExcelValue>();
    let p = bs.pos;
    while (p + 4 <= stream.length) {
      const id = stream.readUInt16LE(p);
      const size = stream.readUInt16LE(p + 2);
      const data = stream.subarray(p + 4, p + 4 + size);
      p += 4 + size;
      if (id === 0x000a) break; // EOF
      if (id === 0x0203) {
        // NUMBER
        const row = data.readUInt16LE(0);
        const col = data.readUInt16LE(2);
        cells.set(formatRef(col, row), data.readDoubleLE(6));
      } else if (id === 0x00fd) {
        // LABELSST
        const row = data.readUInt16LE(0);
        const col = data.readUInt16LE(2);
        const idx = data.readUInt32LE(6);
        cells.set(formatRef(col, row), sst[idx] ?? '');
      } else if (id === 0x0205) {
        // BOOLERR
        const row = data.readUInt16LE(0);
        const col = data.readUInt16LE(2);
        const value = data.readUInt8(6);
        const isError = data.readUInt8(7) === 1;
        cells.set(
          formatRef(col, row),
          isError
            ? new XlError((ERROR_NAMES[value] ?? '#VALUE!') as ExcelErrorCode)
            : value !== 0,
        );
      }
    }
    return { name: bs.name, cells };
  });

  return { date1904, sheets };
}

function readXls(buf: Buffer): ReadWorkbook {
  const streams = readCfbStreams(buf);
  const workbook = streams.get('Workbook');
  assert.ok(workbook, 'Workbook ストリームが存在する');
  return readBiff(workbook);
}

// ---------------------------------------------------------------------------
// テスト
// ---------------------------------------------------------------------------

test('CFB コンテナ: シグネチャ・セクタサイズ・Workbook ストリーム', () => {
  const wb = new Workbook();
  wb.addSheet('Sheet1').set('A1', 1);
  const buf = writeXlsBuffer(wb);

  assert.equal(buf.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1');
  assert.equal(buf.readUInt16LE(26), 3, 'メジャーバージョン 3');
  assert.equal(buf.readUInt16LE(28), 0xfffe, 'バイトオーダー');
  assert.equal(1 << buf.readUInt16LE(30), 512, 'セクタサイズ 512');
  assert.equal(1 << buf.readUInt16LE(32), 64, 'ミニセクタサイズ 64');
  assert.equal(buf.length % 512, 0, '全体がセクタ境界');

  const streams = readCfbStreams(buf);
  assert.ok(streams.has('Workbook'));
});

test('値のラウンドトリップ (数値・文字列・真偽値・エラー・空文字)', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Sheet1');
  sheet.set('A1', 42);
  sheet.set('A2', 3.5);
  sheet.set('A3', -0.25);
  sheet.set('A4', 1e-300);
  sheet.set('B1', 'hello');
  sheet.set('B2', 'こんにちは');
  sheet.set('B3', 'A & B < C > D "quote" \'apos\'');
  sheet.set('B4', '');
  sheet.set('C1', true);
  sheet.set('C2', false);
  sheet.set('D1', new XlError('#DIV/0!'));
  sheet.set('D2', new XlError('#N/A'));
  sheet.set('A5', null);

  const result = readXls(writeXlsBuffer(wb));
  const cells = result.sheets[0]!.cells;

  assert.equal(cells.get('A1'), 42);
  assert.equal(cells.get('A2'), 3.5);
  assert.equal(cells.get('A3'), -0.25);
  assert.equal(cells.get('A4'), 1e-300);
  assert.equal(cells.get('B1'), 'hello');
  assert.equal(cells.get('B2'), 'こんにちは');
  assert.equal(cells.get('B3'), 'A & B < C > D "quote" \'apos\'');
  assert.equal(cells.get('B4'), '');
  assert.equal(cells.get('C1'), true);
  assert.equal(cells.get('C2'), false);

  const e1 = cells.get('D1');
  assert.ok(e1 instanceof XlError);
  assert.equal(e1.code, '#DIV/0!');
  const e2 = cells.get('D2');
  assert.ok(e2 instanceof XlError);
  assert.equal(e2.code, '#N/A');

  // null は書き出さない
  assert.equal(cells.has('A5'), false);
});

test('複数シートのラウンドトリップ', () => {
  const wb = new Workbook();
  const first = wb.addSheet('First');
  first.set('A1', 1);
  first.set('A2', 'one');
  first.set('C3', true);
  const second = wb.addSheet('Second Sheet');
  second.set('B1', 2);
  second.set('B2', false);
  second.set('B3', 'こんにちは');
  wb.addSheet('Empty');

  const result = readXls(writeXlsBuffer(wb));
  assert.deepEqual(
    result.sheets.map((s) => s.name),
    ['First', 'Second Sheet', 'Empty'],
  );
  assert.equal(result.sheets[0]!.cells.get('A1'), 1);
  assert.equal(result.sheets[0]!.cells.get('A2'), 'one');
  assert.equal(result.sheets[0]!.cells.get('C3'), true);
  assert.equal(result.sheets[1]!.cells.get('B1'), 2);
  assert.equal(result.sheets[1]!.cells.get('B2'), false);
  assert.equal(result.sheets[1]!.cells.get('B3'), 'こんにちは');
  assert.equal(result.sheets[2]!.cells.size, 0);
});

test('date1904 のラウンドトリップ (DATEMODE)', () => {
  const win = new Workbook();
  win.addSheet('S').set('A1', 1);
  assert.equal(readXls(writeXlsBuffer(win)).date1904, false);

  const mac = new Workbook();
  mac.date1904 = true;
  mac.addSheet('S').set('A1', 1);
  assert.equal(readXls(writeXlsBuffer(mac)).date1904, true);
});

test('大きいワークブック (通常 FAT) と SST の CONTINUE 分割', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Big');
  // Workbook ストリームを 4096 バイト超にし、SST も 8224 バイト超にする
  for (let r = 0; r < 120; r++) {
    const text = `文字列-${r}-` + 'x'.repeat(60) + 'あ';
    sheet.set(`A${r + 1}`, text);
    sheet.set(`B${r + 1}`, r * 1.5);
  }

  const buf = writeXlsBuffer(wb);
  const streams = readCfbStreams(buf);
  const workbookStream = streams.get('Workbook');
  assert.ok(workbookStream);
  assert.ok(workbookStream.length >= 4096, '通常 FAT の経路を通る');

  const result = readXls(buf);
  const cells = result.sheets[0]!.cells;
  for (let r = 0; r < 120; r++) {
    assert.equal(cells.get(`A${r + 1}`), `文字列-${r}-` + 'x'.repeat(60) + 'あ');
    assert.equal(cells.get(`B${r + 1}`), r * 1.5);
  }
});

test('writeXls はファイルに書き出し、読み戻せる', () => {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-xls-'));
  try {
    const wb = new Workbook();
    wb.addSheet('File').set('A1', 'from file');
    const path = join(dir, 'out.xls');
    writeXls(wb, path);
    assert.ok(existsSync(path));

    const result = readXls(readFileSync(path));
    assert.equal(result.sheets[0]!.name, 'File');
    assert.equal(result.sheets[0]!.cells.get('A1'), 'from file');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

const sampleXls = fileURLToPath(new URL('../oracle/sample.xls', import.meta.url));
test(
  'oracle/sample.xls の読み取り',
  { skip: !existsSync(sampleXls) && 'oracle/sample.xls が存在しない' },
  () => {
    const result = readXls(readFileSync(sampleXls));
    assert.ok(result.sheets.length > 0);
  },
);
