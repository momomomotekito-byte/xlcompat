import { test } from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync } from 'node:zlib';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readOds, readOdsBuffer, odfFormulaToExcel, dateValueToSerial } from '../src/ods.ts';

// ---------------------------------------------------------------------------
// テスト用の最小 ZIP (.ods) 構築。xlsx-writer の実装を参考にテスト内で完結させる。
// ---------------------------------------------------------------------------

const CRC_TABLE: Uint32Array = (() => {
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
  for (let i = 0; i < data.length; i++) {
    crc = CRC_TABLE[(crc ^ data[i]!) & 0xff]! ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function buildZip(files: { name: string; data: Buffer }[]): Buffer {
  const localChunks: Buffer[] = [];
  const centralChunks: Buffer[] = [];
  let offset = 0;

  for (const file of files) {
    const name = Buffer.from(file.name, 'utf8');
    const compressed = deflateRawSync(file.data);
    const crc = crc32(file.data);

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0x21, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(compressed.length, 18);
    local.writeUInt32LE(file.data.length, 22);
    local.writeUInt16LE(name.length, 26);
    local.writeUInt16LE(0, 28);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(8, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0x21, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(compressed.length, 20);
    central.writeUInt32LE(file.data.length, 24);
    central.writeUInt16LE(name.length, 28);
    central.writeUInt16LE(0, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(0, 38);
    central.writeUInt32LE(offset, 42);

    localChunks.push(local, name, compressed);
    centralChunks.push(central, name);
    offset += 30 + name.length + compressed.length;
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

// ---------------------------------------------------------------------------
// テスト用の content.xml
// ---------------------------------------------------------------------------

const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ' +
  'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"';

function contentXml(tables: string): string {
  return (
    '<?xml version="1.0" encoding="UTF-8"?>' +
    `<office:document-content ${NS}>` +
    `<office:body><office:spreadsheet>${tables}</office:spreadsheet></office:body>` +
    '</office:document-content>'
  );
}

function table(name: string, rows: string): string {
  return `<table:table table:name="${name}">${rows}</table:table>`;
}

function row(cells: string, attrs = ''): string {
  return `<table:table-row${attrs ? ' ' + attrs : ''}>${cells}</table:table-row>`;
}

function numCell(value: number | string): string {
  return `<table:table-cell office:value-type="float" office:value="${value}"/>`;
}

function strCell(text: string): string {
  return `<table:table-cell office:value-type="string"><text:p>${text}</text:p></table:table-cell>`;
}

function odsBuffer(tables: string, extra: { name: string; data: Buffer }[] = []): Buffer {
  return buildZip([
    { name: 'content.xml', data: Buffer.from(contentXml(tables), 'utf8') },
    ...extra,
  ]);
}

// ---------------------------------------------------------------------------
// テスト
// ---------------------------------------------------------------------------

test('基本のセル値 (float / string / boolean / percentage / currency / date)', () => {
  const buf = odsBuffer(
    table(
      'Data',
      row(
        numCell(42) +
          strCell('hello') +
          '<table:table-cell office:value-type="boolean" office:boolean-value="true"/>' +
          '<table:table-cell office:value-type="percentage" office:value="0.5"/>' +
          '<table:table-cell office:value-type="currency" office:currency="JPY" office:value="1200"/>' +
          '<table:table-cell office:value-type="date" office:date-value="2024-01-15"/>',
      ),
    ),
  );

  const { sheet } = readOdsBuffer(buf);
  assert.equal(sheet.get('A1'), 42);
  assert.equal(sheet.get('B1'), 'hello');
  assert.equal(sheet.get('C1'), true);
  assert.equal(sheet.get('D1'), 0.5);
  assert.equal(sheet.get('E1'), 1200);
  assert.equal(sheet.get('F1'), 45306); // 2024-01-15 の Excel シリアル
});

test('列・行の繰り返しと、繰り返し空セルの位置合わせ', () => {
  const buf = odsBuffer(
    table(
      'Repeat',
      row(
        '<table:table-cell office:value-type="float" office:value="1" table:number-columns-repeated="3"/>' +
          strCell('x'),
        'table:number-rows-repeated="2"',
      ) +
        row(
          '<table:table-cell table:number-columns-repeated="2"/>' +
            numCell(9),
        ),
    ),
  );

  const { sheet } = readOdsBuffer(buf);
  // 1 行目が 2 行分に展開される
  assert.equal(sheet.get('A1'), 1);
  assert.equal(sheet.get('B1'), 1);
  assert.equal(sheet.get('C1'), 1);
  assert.equal(sheet.get('D1'), 'x');
  assert.equal(sheet.get('A2'), 1);
  assert.equal(sheet.get('D2'), 'x');
  // 3 行目: 空セル 2 個の後ろに 9 -> C3
  assert.equal(sheet.get('C3'), 9);
  assert.equal(sheet.get('B3'), null);
});

test('複数シートと formulas マップ (最初のシート)', () => {
  const buf = odsBuffer(
    table(
      'Data',
      row(numCell(1) + numCell(2) + numCell(3)) +
        row(
          '<table:table-cell/>'.repeat(3) +
            `<table:table-cell office:value-type="float" office:value="6" table:formula="of:=SUM([.A1:.A3])"/>`,
        ),
    ) + table('Second', row(strCell('hi'))),
  );

  const { workbook, sheet, formulas } = readOdsBuffer(buf);
  assert.deepEqual(workbook.sheetNames(), ['Data', 'Second']);
  assert.equal(sheet.name, 'Data');
  assert.equal(sheet.getFormula('D2'), '=SUM(A1:A3)');
  assert.equal(sheet.get('D2'), 6);
  assert.equal(formulas.get('D2'), '=SUM(A1:A3)');
  assert.equal(workbook.getSheet('Second')?.get('A1'), 'hi');
});

test('ODF 数式 -> Excel 数式の変換', () => {
  assert.equal(odfFormulaToExcel('of:=SUM([.A1:.A3])'), '=SUM(A1:A3)');
  assert.equal(odfFormulaToExcel('of:=[.A1]+[.B2]'), '=A1+B2');
  assert.equal(odfFormulaToExcel('of:=[.$A$1]'), '=$A$1');
  assert.equal(odfFormulaToExcel('of:=[Sheet2.A1]'), '=Sheet2!A1');
  assert.equal(odfFormulaToExcel('of:=SUM([.A1:.A3];[.B1])'), '=SUM(A1:A3,B1)');
  assert.equal(odfFormulaToExcel('of:=IF([.A1]>0;TRUE();FALSE())'), '=IF(A1>0,TRUE,FALSE)');
  assert.equal(odfFormulaToExcel(''), undefined);
});

test('値のないセルは set しない', () => {
  const buf = odsBuffer(table('Empty', row('<table:table-cell/><table:table-cell/>')));
  const { sheet } = readOdsBuffer(buf);
  assert.equal(sheet.cellEntries().length, 0);
  assert.equal(sheet.get('A1'), null);
});

test('文字列セル: 複数段落と text:s', () => {
  const buf = odsBuffer(
    table(
      'Text',
      row(
        '<table:table-cell office:value-type="string">' +
          '<text:p>line1</text:p><text:p>line2<text:s text:c="2"/>end</text:p>' +
          '</table:table-cell>',
      ),
    ),
  );
  assert.equal(readOdsBuffer(buf).sheet.get('A1'), 'line1\nline2  end');
});

test('covered-table-cell も列を進める', () => {
  const buf = odsBuffer(
    table('Covered', row(numCell(1) + '<table:covered-table-cell/>' + numCell(3))),
  );
  const { sheet } = readOdsBuffer(buf);
  assert.equal(sheet.get('A1'), 1);
  assert.equal(sheet.get('B1'), null);
  assert.equal(sheet.get('C1'), 3);
});

test('日付: 時刻付きと 1900 年の補正', () => {
  assert.equal(dateValueToSerial('2024-01-15'), 45306);
  assert.equal(dateValueToSerial('2024-01-15T12:00:00'), 45306.5);
  assert.equal(dateValueToSerial('1900-01-01'), 1);
  assert.equal(dateValueToSerial('1900-02-28'), 59);
  assert.equal(dateValueToSerial('1900-03-01'), 61);
  assert.equal(dateValueToSerial('not-a-date'), undefined);
});

test('table:table-header-rows の中の行も読む', () => {
  const buf = odsBuffer(
    table(
      'Header',
      `<table:table-header-rows>${row(strCell('title'))}</table:table-header-rows>` +
        row(numCell(5)),
    ),
  );
  const { sheet } = readOdsBuffer(buf);
  assert.equal(sheet.get('A1'), 'title');
  assert.equal(sheet.get('A2'), 5);
});

test('readOds: ファイルパスから読む', () => {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-ods-'));
  try {
    const path = join(dir, 'sample.ods');
    writeFileSync(
      path,
      buildZip([
        { name: 'mimetype', data: Buffer.from('application/vnd.oasis.opendocument.spreadsheet') },
        { name: 'content.xml', data: Buffer.from(contentXml(table('FromFile', row(numCell(7))))) },
      ]),
    );
    const { sheet, workbook } = readOds(path);
    assert.equal(sheet.get('A1'), 7);
    assert.deepEqual(workbook.sheetNames(), ['FromFile']);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('settings.xml の IsDate1904 を反映する', () => {
  const settings =
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ' +
    'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0">' +
    '<office:settings><config:config-item-set config:name="ooo:configuration-settings">' +
    '<config:config-item config:name="IsDate1904" config:type="boolean">true</config:config-item>' +
    '</config:config-item-set></office:settings></office:document-settings>';

  const buf = odsBuffer(
    table(
      'Dates',
      row('<table:table-cell office:value-type="date" office:date-value="1904-01-01"/>'),
    ),
    [{ name: 'settings.xml', data: Buffer.from(settings, 'utf8') }],
  );

  const { workbook, sheet } = readOdsBuffer(buf);
  assert.equal(workbook.date1904, true);
  assert.equal(sheet.get('A1'), 0);
});

test('content.xml が無ければエラー', () => {
  const buf = buildZip([{ name: 'mimetype', data: Buffer.from('x') }]);
  assert.throws(() => readOdsBuffer(buf), /content\.xml/);
});
