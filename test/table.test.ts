import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { Workbook } from '../src/workbook.ts';
import { readXlsx, readXlsxBuffer, readZip } from '../src/xlsx.ts';
import { writeXlsx, writeXlsxBuffer } from '../src/xlsx-writer.ts';
import { FUNCTIONS, recalc } from '../src/index.ts';
import type { TableDefinition } from '../src/table.ts';

/** 一時ディレクトリに .xlsx を吐き、readXlsx で読み戻す。 */
function roundTrip(build: (wb: Workbook) => void): ReturnType<typeof readXlsx> {
  const dir = mkdtempSync(join(tmpdir(), 'xlcompat-table-'));
  try {
    const wb = new Workbook();
    build(wb);
    const path = join(dir, 'table.xlsx');
    writeXlsx(wb, path);
    return readXlsx(path);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

const SALES: TableDefinition = {
  name: 'Table1',
  displayName: 'Table1',
  ref: 'A1:C4',
  headerRowCount: 1,
  totalsRowCount: 0,
  columns: ['Item', 'Qty', 'Amount'],
  sheet: 'Data',
};

test('テーブル定義のラウンドトリップ (Workbook -> xlsx -> Workbook)', () => {
  const result = roundTrip((wb) => {
    const sheet = wb.addSheet('Data');
    sheet.set('A1', 'Item');
    sheet.set('B1', 'Qty');
    sheet.set('C1', 'Amount');
    sheet.set('A2', 'りんご');
    sheet.set('B2', 2);
    sheet.set('C2', 200);
    wb.addTable(SALES);
  });

  assert.equal(result.workbook.tables.length, 1);
  assert.deepEqual(result.workbook.tables[0], SALES);
});

test('複数テーブル (同じシート・別シート) と関連パーツの生成', () => {
  const wb = new Workbook();
  const data = wb.addSheet('Data');
  data.set('A1', 'Item');
  data.set('B1', 'Amount');
  const other = wb.addSheet('Other');
  other.set('D1', 'Name');
  other.set('E1', 'Score');

  const first: TableDefinition = {
    name: 'Table1',
    displayName: 'Table1',
    ref: 'A1:B3',
    headerRowCount: 1,
    totalsRowCount: 0,
    columns: ['Item', 'Amount'],
    sheet: 'Data',
  };
  const second: TableDefinition = {
    name: 'Table2',
    displayName: 'Table2',
    ref: 'D1:E4',
    headerRowCount: 1,
    totalsRowCount: 0,
    columns: ['Name', 'Score'],
    sheet: 'Other',
  };
  const third: TableDefinition = {
    name: 'Table3',
    displayName: 'Table3',
    ref: 'D6:E8',
    headerRowCount: 1,
    totalsRowCount: 0,
    columns: ['Extra', 'Value'],
    sheet: 'Other',
  };
  wb.addTable(first);
  wb.addTable(second);
  wb.addTable(third);

  const zip = readZip(writeXlsxBuffer(wb));
  assert.ok(zip.has('xl/tables/table1.xml'));
  assert.ok(zip.has('xl/tables/table2.xml'));
  assert.ok(zip.has('xl/tables/table3.xml'));

  const contentTypes = zip.get('[Content_Types].xml')?.toString('utf8') ?? '';
  assert.match(contentTypes, /xl\/tables\/table1\.xml/);
  assert.match(contentTypes, /xl\/tables\/table3\.xml/);

  const sheet1 = zip.get('xl/worksheets/sheet1.xml')?.toString('utf8') ?? '';
  assert.match(sheet1, /<tableParts count="1"><tablePart r:id="rId1"\/><\/tableParts>/);
  const sheet2 = zip.get('xl/worksheets/sheet2.xml')?.toString('utf8') ?? '';
  assert.match(sheet2, /<tableParts count="2">/);
  assert.match(sheet2, /<tablePart r:id="rId1"\/>/);
  assert.match(sheet2, /<tablePart r:id="rId2"\/>/);

  const rels2 = zip.get('xl/worksheets/_rels/sheet2.xml.rels')?.toString('utf8') ?? '';
  assert.match(rels2, /Target="\.\.\/tables\/table2\.xml"/);
  assert.match(rels2, /Target="\.\.\/tables\/table3\.xml"/);

  const read = readXlsxBuffer(writeXlsxBuffer(wb)).workbook;
  assert.deepEqual(
    read.tables.map((t) => [t.name, t.sheet, t.ref, t.columns]),
    [
      ['Table1', 'Data', 'A1:B3', ['Item', 'Amount']],
      ['Table2', 'Other', 'D1:E4', ['Name', 'Score']],
      ['Table3', 'Other', 'D6:E8', ['Extra', 'Value']],
    ],
  );
});

test('集計行を除いた構造化参照 =SUM(Table1[Amount])', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Data');
  sheet.set('A1', 'Amount');
  sheet.set('A2', 10);
  sheet.set('A3', 20);
  sheet.set('A4', 30); // 集計行 (合計)
  wb.addTable({
    name: 'Table1',
    displayName: 'Table1',
    ref: 'A1:A4',
    headerRowCount: 1,
    totalsRowCount: 1,
    columns: ['Amount'],
    sheet: 'Data',
  });

  assert.equal(recalc('=SUM(Table1[Amount])', sheet, FUNCTIONS, wb), 30);
  assert.equal(recalc('=SUM(Table1[#Data])', sheet, FUNCTIONS, wb), 30);
  assert.equal(recalc('=SUM(Table1[#All])', sheet, FUNCTIONS, wb), 60);
  assert.equal(recalc('=SUM(Table1[#Totals])', sheet, FUNCTIONS, wb), 30);
});

test('構造化参照のヘッダーと列範囲', () => {
  const wb = new Workbook();
  const sheet = wb.addSheet('Data');
  sheet.set('A1', 'First');
  sheet.set('B1', 'Second');
  sheet.set('A2', 1);
  sheet.set('B2', 2);
  wb.addTable({
    name: 'Table1',
    displayName: 'Table1',
    ref: 'A1:B2',
    headerRowCount: 1,
    totalsRowCount: 0,
    columns: ['First', 'Second'],
    sheet: 'Data',
  });

  assert.equal(recalc('=COUNTA(Table1[#Headers])', sheet, FUNCTIONS, wb), 2);
  assert.equal(recalc('=SUM(Table1[[First]:[Second]])', sheet, FUNCTIONS, wb), 3);
});

test('不正なテーブル名は拒否する', () => {
  const wb = new Workbook();
  assert.throws(
    () =>
      wb.addTable({
        name: '1 bad name',
        displayName: '1 bad name',
        ref: 'A1:A1',
        headerRowCount: 1,
        totalsRowCount: 0,
        columns: ['X'],
        sheet: 'Sheet1',
      }),
    /Invalid table name/,
  );
});
