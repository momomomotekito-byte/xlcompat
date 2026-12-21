/**
 * 公開 API スモークテスト。
 *
 * src/index.ts が公開する 79 個の export をすべて実際に呼び出し、
 * 例外が出ないこと・結果が undefined でないことを確認する。
 * ファイル入出力は os.tmpdir() の一時ディレクトリで write -> read の往復を検証する。
 *
 * 実行: node scripts/api-smoke.ts
 */

import { mkdtempSync, existsSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { generateKeyPairSync } from 'node:crypto';

import * as xl from '../src/index.ts';

// ---------------------------------------------------------------------------
// ハーネス
// ---------------------------------------------------------------------------

const workDir = mkdtempSync(join(tmpdir(), 'xlcompat-api-smoke-'));
let okCount = 0;
let failCount = 0;

function must(condition: boolean, message: string): void {
  if (!condition) throw new Error(message);
}

function mustEqual(actual: unknown, expected: unknown, label: string): void {
  if (actual !== expected) {
    throw new Error(`${label}: expected ${String(expected)}, got ${String(actual)}`);
  }
}

async function check(name: string, fn: () => unknown | Promise<unknown>): Promise<void> {
  try {
    const value = await fn();
    if (value === undefined) throw new Error('結果が undefined');
    okCount += 1;
    console.log(`OK ${name}`);
  } catch (err) {
    failCount += 1;
    const reason = err instanceof Error ? err.message : String(err);
    console.log(`FAIL ${name}: ${reason}`);
    process.exitCode = 1;
  }
}

/** 基本データ入りのワークブック。 */
function sampleWorkbook(): xl.Workbook {
  const wb = new xl.Workbook();
  const sheet = wb.addSheet('Sheet1');
  sheet.set('A1', 42);
  sheet.set('B1', 'hello');
  sheet.set('C1', 3.5);
  return wb;
}

function tmp(name: string): string {
  return join(workDir, name);
}

// ---------------------------------------------------------------------------
// テスト本体
// ---------------------------------------------------------------------------

// 1. FUNCTIONS
await check('FUNCTIONS', () => {
  must(xl.FUNCTIONS instanceof Map, 'Map ではない');
  must(xl.FUNCTIONS.size > 0, 'size が 0');
  return xl.FUNCTIONS.size;
});

// 2. Sheet
await check('Sheet', () => {
  const sheet = new xl.Sheet('S');
  sheet.set('A1', 7);
  mustEqual(sheet.get('A1'), 7, 'A1');
  mustEqual(sheet.get('Z9'), null, '未設定セル');
  return sheet.name;
});

// 3. Workbook
await check('Workbook', () => {
  const wb = new xl.Workbook();
  const sheet = wb.addSheet('Data');
  must(wb.hasSheet('Data'), 'hasSheet');
  mustEqual(wb.getSheet('data'), sheet, '大文字小文字を無視した取得');
  return wb.sheetNames().length;
});

// 4. WorkbookEvaluator
await check('WorkbookEvaluator', () => {
  const wb = new xl.Workbook();
  const sheet = wb.addSheet('Sheet1');
  sheet.set('A1', 20);
  sheet.setFormula('B1', '=A1*2');
  const evaluator = new xl.WorkbookEvaluator(wb, xl.FUNCTIONS);
  mustEqual(evaluator.getValue('Sheet1', 'B1'), 40, 'B1');
  return evaluator;
});

// 5. XlError
await check('XlError', () => {
  const err = new xl.XlError('#VALUE!');
  mustEqual(err.code, '#VALUE!', 'code');
  mustEqual(err.toString(), '#VALUE!', 'toString');
  return err;
});

// 6. XlsxStreamWriter
await check('XlsxStreamWriter', () => {
  const file = tmp('stream-writer.xlsx');
  const writer = new xl.XlsxStreamWriter(file, 'Sheet1');
  writer.writeRow(0, [
    { col: 0, value: 42 },
    { col: 1, value: 'stream' },
  ]);
  writer.writeRow(1, [{ col: 0, value: 1 + 1 }]);
  writer.close();
  must(existsSync(file), 'ファイルが無い');

  const cells: xl.StreamCell[] = [];
  xl.readXlsxStream(file, (cell) => cells.push(cell));
  const a1 = cells.find((c) => c.ref === 'A1');
  must(a1 !== undefined, 'A1 が読めない');
  mustEqual(a1!.value, 42, 'A1 の値');
  return cells.length;
});

// 7. buildDependencyGraph
await check('buildDependencyGraph', () => {
  const graph = xl.buildDependencyGraph([
    { sheet: 'Sheet1', ref: 'A1', formula: '=B1+1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=1' },
  ]);
  must(graph.precedents instanceof Map, 'precedents が Map でない');
  must(graph.precedents.size > 0, 'precedents が空');
  return graph;
});

// 8. cellStyleId
await check('cellStyleId', () => {
  mustEqual(xl.cellStyleId({ s: '2' }), 2, 's=2');
  mustEqual(xl.cellStyleId({}), 0, 's 無し');
  mustEqual(xl.cellStyleId({ s: 'abc' }), 0, '不正値');
  return 2;
});

// 9. computePivot
await check('computePivot', () => {
  const data: xl.ExcelValue[][] = [
    ['Region', 'Product', 'Sales'],
    ['East', 'A', 10],
    ['East', 'B', 20],
    ['West', 'A', 5],
  ];
  const result = xl.computePivot(data, {
    fields: [
      { sourceIndex: 0, name: 'Region', area: 'row' },
      { sourceIndex: 2, name: 'Sales', area: 'data', function: 'sum' },
    ],
  });
  mustEqual(result.rows.length, 2, '行数');
  mustEqual(result.rows[0]![1], 30, 'East の合計');
  return result;
});

// 10. decryptXlsx
await check('decryptXlsx', () => {
  const plain = xl.writeXlsxBuffer(sampleWorkbook());
  const encrypted = xl.encryptXlsx(plain, 'secret');
  must(xl.isEncrypted(encrypted), '暗号化されていない');
  const decrypted = xl.decryptXlsx(encrypted, 'secret');
  must(decrypted.length === plain.length, '長さが一致しない');
  must(decrypted.equals(plain), '復号結果が一致しない');
  return decrypted;
});

// 11. dirtyCells
await check('dirtyCells', () => {
  const plan = xl.planRecalc([
    { sheet: 'Sheet1', ref: 'A1', formula: '=1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=A1+1' },
  ]);
  const dirty = xl.dirtyCells(plan, ['Sheet1!A1']);
  must(dirty.includes('Sheet1!B1'), `B1 が含まれない: ${dirty.join(',')}`);
  return dirty;
});

// 12. encodePtgs
await check('encodePtgs', () => {
  const encoded = xl.encodePtgs(xl.parseFormula('=1+2'));
  must(encoded !== null, 'null が返った');
  must(encoded!.length > 0, '空バッファ');
  return encoded;
});

// 13. encryptXlsx
await check('encryptXlsx', () => {
  const plain = xl.writeXlsxBuffer(sampleWorkbook());
  const encrypted = xl.encryptXlsx(plain, 'pw');
  must(encrypted.length > 0, '空バッファ');
  must(xl.isEncrypted(encrypted), 'isEncrypted が false');
  return encrypted;
});

// 14. escapeHtml
await check('escapeHtml', () => {
  const out = xl.escapeHtml('<a href="x">&</a>');
  must(out.includes('&lt;') && out.includes('&amp;'), `エスケープされていない: ${out}`);
  return out;
});

// 15. evaluate
await check('evaluate', () => {
  const ctx = { sheet: new xl.Sheet(), functions: xl.FUNCTIONS };
  const value = xl.evaluate(xl.parseFormula('=1+2'), ctx);
  mustEqual(value, 3, '1+2');
  return value;
});

// 16. excelFormulaToOdf
await check('excelFormulaToOdf', () => {
  const out = xl.excelFormulaToOdf('=SUM(A1:A2)');
  must(typeof out === 'string' && out.length > 0, '空文字列');
  return out;
});

// 17. extractRefs
await check('extractRefs', () => {
  const refs = xl.extractRefs(xl.parseFormula('=A1+B2'), 'Sheet1');
  mustEqual(refs.length, 2, '参照数');
  return refs;
});

// 18. findCircularReferences
await check('findCircularReferences', () => {
  const graph = xl.buildDependencyGraph([
    { sheet: 'Sheet1', ref: 'A1', formula: '=B1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=A1' },
  ]);
  const circular = xl.findCircularReferences(graph);
  must(circular.length > 0, '循環が検出されない');
  return circular;
});

// 19. formatValue
await check('formatValue', () => {
  const out = xl.formatValue(1234.5, '#,##0.00');
  must(out.includes('1,234.50'), `想定外の書式結果: ${out}`);
  return out;
});

// 20. getLocale
await check('getLocale', () => {
  const locale = xl.getLocale();
  must(locale === 'en-US' || locale === 'ja-JP', `不正なロケール: ${String(locale)}`);
  return locale;
});

// 21. isEncrypted
await check('isEncrypted', () => {
  const plain = xl.writeXlsxBuffer(sampleWorkbook());
  mustEqual(xl.isEncrypted(plain), false, '平文');
  mustEqual(xl.isEncrypted(xl.encryptXlsx(plain, 'pw')), true, '暗号文');
  return true;
});

// 22. isValidTableName
await check('isValidTableName', () => {
  mustEqual(xl.isValidTableName('Table1'), true, 'Table1');
  mustEqual(xl.isValidTableName('1Bad'), false, '1Bad');
  mustEqual(xl.isValidTableName('has space'), false, 'has space');
  return true;
});

// 23. parseChart
await check('parseChart', () => {
  const xml =
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
    + '<c:chart>'
    + '<c:title><c:tx><c:rich><a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    + '<a:r><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx></c:title>'
    + '<c:barChart><c:barDir val="col"/>'
    + '<c:ser><c:idx val="0"/>'
    + '<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f></c:strRef></c:tx>'
    + '<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f></c:strRef></c:cat>'
    + '<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f></c:numRef></c:val>'
    + '</c:ser></c:barChart></c:chart></c:chartSpace>';
  const def = xl.parseChart(xml);
  mustEqual(def.type, 'column', 'type');
  mustEqual(def.title, 'Sales', 'title');
  mustEqual(def.series.length, 1, '系列数');
  mustEqual(def.series[0]!.valueRef, 'Sheet1!$B$2:$B$4', 'valueRef');
  return def;
});

// 24. parseConditionalFormats
await check('parseConditionalFormats', () => {
  const xml =
    '<worksheet><conditionalFormatting sqref="A1">'
    + '<cfRule type="cellIs" operator="greaterThan" priority="1"><formula>5</formula></cfRule>'
    + '</conditionalFormatting></worksheet>';
  const rules = xl.parseConditionalFormats(xml);
  mustEqual(rules.length, 1, '規則数');
  mustEqual(rules[0]!.sqref, 'A1', 'sqref');
  return rules;
});

// 25. parseCsv
await check('parseCsv', () => {
  const rows = xl.parseCsv('a,b\r\n1,2\r\n');
  mustEqual(rows.length, 2, '行数');
  mustEqual(rows[0]![0], 'a', 'A1');
  mustEqual(rows[1]![1], 2, 'B2');
  return rows;
});

// 26. parseDataValidations
await check('parseDataValidations', () => {
  const xml =
    '<worksheet><dataValidations><dataValidation sqref="A1" type="list" allowBlank="1">'
    + '<formula1>"x,y"</formula1></dataValidation></dataValidations></worksheet>';
  const defs = xl.parseDataValidations(xml);
  mustEqual(defs.length, 1, '定義数');
  mustEqual(defs[0]!.allowBlank, true, 'allowBlank');
  return defs;
});

// 27. parseFormula
await check('parseFormula', () => {
  const node = xl.parseFormula('=1+2');
  mustEqual(node.kind, 'binary', 'kind');
  return node;
});

// 28. parsePivotTable
await check('parsePivotTable', () => {
  const xml =
    '<pivotTableDefinition name="Pivot1">'
    + '<pivotFields count="3">'
    + '<pivotField axis="axisRow" name="Region"/>'
    + '<pivotField axis="axisCol" name="Product"/>'
    + '<pivotField dataField="1"/>'
    + '</pivotFields>'
    + '<rowFields count="1"><field x="0"/></rowFields>'
    + '<colFields count="1"><field x="1"/></colFields>'
    + '<dataFields count="1"><dataField name="Sum of Sales" subtotal="sum" fld="2"/></dataFields>'
    + '</pivotTableDefinition>';
  const def = xl.parsePivotTable(xml);
  must(def !== undefined, 'undefined が返った');
  must(def!.fields.length >= 3, `フィールド数が少ない: ${def!.fields.length}`);
  return def;
});

// 29. parseSheetProtection
await check('parseSheetProtection', () => {
  const prot = xl.parseSheetProtection('<worksheet><sheetProtection sheet="1" password="ABCD"/></worksheet>');
  mustEqual(prot.protected, true, 'protected');
  mustEqual(prot.passwordHash, 'ABCD', 'passwordHash');
  return prot;
});

// 30. parseStyles
await check('parseStyles', () => {
  const xml =
    '<styleSheet><fonts><font><b/><sz val="12"/><name val="Arial"/></font></fonts>'
    + '<fills><fill><patternFill><fgColor rgb="FF0000"/></patternFill></fill></fills>'
    + '<cellXfs><xf numFmtId="2" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>';
  const parsed = xl.parseStyles(xml);
  mustEqual(parsed.styles.length, 1, 'スタイル数');
  mustEqual(parsed.styles[0]!.formatCode, '0.00', 'formatCode');
  mustEqual(parsed.styles[0]!.bold, true, 'bold');
  must(parsed.byId(0) !== undefined, 'byId(0) が undefined');
  return parsed;
});

// 31. planRecalc
await check('planRecalc', () => {
  const plan = xl.planRecalc([
    { sheet: 'Sheet1', ref: 'A1', formula: '=1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=A1+1' },
  ]);
  mustEqual(plan.order.length, 2, 'order 長');
  mustEqual(plan.order[0], 'Sheet1!A1', '先頭は A1');
  return plan;
});

// 32. readOds
await check('readOds', () => {
  const file = tmp('roundtrip.ods');
  xl.writeOds(sampleWorkbook(), file);
  const parsed = xl.readOds(file);
  must(parsed.workbook.getSheet('Sheet1') !== undefined, 'シートが無い');
  mustEqual(parsed.workbook.getSheet('Sheet1')!.get('A1'), 42, 'A1');
  return parsed;
});

// 33. readOdsBuffer
await check('readOdsBuffer', () => {
  const buf = xl.writeOdsBuffer(sampleWorkbook());
  const parsed = xl.readOdsBuffer(buf);
  mustEqual(parsed.workbook.getSheet('Sheet1')!.get('B1'), 'hello', 'B1');
  return parsed;
});

// 34. readStyledXlsx
await check('readStyledXlsx', () => {
  const wb = new xl.Workbook();
  const sheet = wb.addSheet('Sheet1');
  sheet.set('A1', 1234.5);
  sheet.setFormat('A1', '#,##0.00');
  sheet.setFont('A1', { bold: true });
  const file = tmp('styled.xlsx');
  xl.writeXlsx(wb, file);
  const styled = xl.readStyledXlsx(file);
  const style = styled.styleOf('Sheet1', 'A1');
  must(style !== undefined, 'styleOf が undefined');
  mustEqual(style!.bold, true, 'bold');
  return styled;
});

// 35. readXls
await check('readXls', () => {
  const file = tmp('roundtrip.xls');
  xl.writeXls(sampleWorkbook(), file);
  const parsed = xl.readXls(file);
  mustEqual(parsed.sheet.get('A1'), 42, 'A1');
  return parsed;
});

// 36. readXlsBuffer
await check('readXlsBuffer', () => {
  const buf = xl.writeXlsBuffer(sampleWorkbook());
  const parsed = xl.readXlsBuffer(buf);
  mustEqual(parsed.sheet.get('B1'), 'hello', 'B1');
  return parsed;
});

// 37. readXlsb
await check('readXlsb', () => {
  const file = tmp('roundtrip.xlsb');
  xl.writeXlsb(sampleWorkbook(), file);
  const parsed = xl.readXlsb(file);
  mustEqual(parsed.sheet.get('A1'), 42, 'A1');
  return parsed;
});

// 38. readXlsbBuffer
await check('readXlsbBuffer', () => {
  const buf = xl.writeXlsbBuffer(sampleWorkbook());
  const parsed = xl.readXlsbBuffer(buf);
  mustEqual(parsed.sheet.get('B1'), 'hello', 'B1');
  return parsed;
});

// 39. readXlsx
await check('readXlsx', () => {
  const file = tmp('roundtrip.xlsx');
  xl.writeXlsx(sampleWorkbook(), file);
  const parsed = xl.readXlsx(file);
  mustEqual(parsed.sheet.get('A1'), 42, 'A1');
  mustEqual(parsed.sheet.get('B1'), 'hello', 'B1');
  return parsed;
});

// 40. readXlsxBuffer
await check('readXlsxBuffer', () => {
  const buf = xl.writeXlsxBuffer(sampleWorkbook());
  const parsed = xl.readXlsxBuffer(buf);
  mustEqual(parsed.sheet.get('C1'), 3.5, 'C1');
  return parsed;
});

// 41. readXlsxStream
await check('readXlsxStream', () => {
  const file = tmp('stream-read.xlsx');
  xl.writeXlsx(sampleWorkbook(), file);
  const cells: xl.StreamCell[] = [];
  xl.readXlsxStream(file, (cell) => cells.push(cell));
  must(cells.length > 0, 'セルが読めない');
  const a1 = cells.find((c) => c.ref === 'A1');
  must(a1 !== undefined && a1.value === 42, 'A1 が 42 でない');
  return cells.length;
});

// 42. recalc
await check('recalc', () => {
  const sheet = new xl.Sheet();
  sheet.set('A1', 1);
  sheet.set('A2', 2);
  const value = xl.recalc('=SUM(A1:A2)', sheet);
  mustEqual(value, 3, 'SUM');
  return value;
});

// 43. recalcWorkbook
await check('recalcWorkbook', () => {
  const wb = new xl.Workbook();
  const sheet = wb.addSheet('Sheet1');
  sheet.set('A1', 21);
  sheet.setFormula('B1', '=A1*2');
  const result = xl.recalcWorkbook(wb);
  mustEqual(result.errors, 0, 'errors');
  mustEqual(sheet.get('B1'), 42, 'B1');
  return result;
});

// 44. renderChart
await check('renderChart', () => {
  const def: xl.ChartDefinition = {
    type: 'column',
    title: 'Sales',
    series: [xl.seriesFromRange('Sheet1', 'B1', 'A2:A4', 'B2:B4')],
  };
  const xml = xl.renderChart(def);
  must(xml.includes('chartSpace'), 'chartSpace が無い');
  must(xml.includes('Sheet1!B2:B4'), '値参照が無い');
  return xml;
});

// 45. renderCommentsXml
await check('renderCommentsXml', () => {
  const xml = xl.renderCommentsXml([{ ref: 'A1', author: 'me', text: 'hello' }]);
  must(xml.includes('comments'), 'comments 要素が無い');
  must(xml.includes('hello'), '本文が無い');
  return xml;
});

// 46. renderConditionalFormattingXml
await check('renderConditionalFormattingXml', () => {
  const xml = xl.renderConditionalFormattingXml([
    { sqref: 'A1', type: 'cellIs', operator: 'greaterThan', formulas: ['5'], priority: 1 },
  ]);
  must(xml.includes('conditionalFormatting'), '要素が無い');
  return xml;
});

// 47. renderDataValidationsXml
await check('renderDataValidationsXml', () => {
  const xml = xl.renderDataValidationsXml([
    { sqref: 'A1', type: 'list', formula1: '"x,y"', allowBlank: true },
  ]);
  must(xml.includes('dataValidation'), '要素が無い');
  return xml;
});

// 48. renderHyperlinksRels
await check('renderHyperlinksRels', () => {
  const xml = xl.renderHyperlinksRels([{ ref: 'A1', target: 'https://example.com' }]);
  must(xml.includes('Relationship'), 'Relationship が無い');
  must(xml.includes('https://example.com'), 'URL が無い');
  return xml;
});

// 49. renderHyperlinksXml
await check('renderHyperlinksXml', () => {
  const xml = xl.renderHyperlinksXml([
    { ref: 'A1', target: 'https://example.com' },
    { ref: 'A2', target: '#Sheet1!B2', display: 'jump' },
  ]);
  must(xml.includes('hyperlink'), 'hyperlink が無い');
  return xml;
});

// 50. renderSheetProtectionXml
await check('renderSheetProtectionXml', () => {
  const xml = xl.renderSheetProtectionXml({ sheet: true, passwordHash: 'ABCD' });
  must(xml.includes('sheetProtection'), '要素が無い');
  must(xml.includes('ABCD'), 'ハッシュが無い');
  return xml;
});

// 51. resolveTableSelection
await check('resolveTableSelection', () => {
  const def: xl.TableDefinition = {
    name: 'Sales',
    displayName: 'Sales',
    ref: 'A1:C5',
    headerRowCount: 1,
    totalsRowCount: 0,
    columns: ['Name', 'Qty', 'Price'],
    sheet: 'Sheet1',
  };
  const range = xl.resolveTableSelection(def, '#Data,Qty:Price');
  must(range !== undefined, 'undefined が返った');
  mustEqual(range!.from, 'B2', 'from');
  mustEqual(range!.to, 'C5', 'to');
  return range;
});

// 52. serializeFormula
await check('serializeFormula', () => {
  const text = xl.serializeFormula(xl.parseFormula('=1+2*3'));
  mustEqual(text, '1+2*3', '直列化');
  return text;
});

// 53. seriesFromRange
await check('seriesFromRange', () => {
  const series = xl.seriesFromRange('Sheet1', 'B1', 'A2:A4', 'B2:B4');
  mustEqual(series.nameRef, 'Sheet1!B1', 'nameRef');
  mustEqual(series.categoryRef, 'Sheet1!A2:A4', 'categoryRef');
  return series;
});

// 54. setLocale
await check('setLocale', () => {
  const before = xl.getLocale();
  xl.setLocale('ja-JP');
  mustEqual(xl.getLocale(), 'ja-JP', '設定後');
  xl.setLocale(before);
  return true;
});

// 55. sheetFromCsv
await check('sheetFromCsv', () => {
  const sheet = xl.sheetFromCsv('a,b\n1,2', 'Csv');
  mustEqual(sheet.name, 'Csv', 'name');
  mustEqual(sheet.get('A1'), 'a', 'A1');
  mustEqual(sheet.get('B2'), 2, 'B2');
  return sheet;
});

// 56. sheetToCsv
await check('sheetToCsv', () => {
  const sheet = new xl.Sheet();
  sheet.set('A1', 'a');
  sheet.set('B1', 'b');
  sheet.set('A2', 1);
  sheet.set('B2', 2);
  const text = xl.sheetToCsv(sheet, { from: 'A1', to: 'B2' });
  mustEqual(text.replace(/\r\n/g, '\n'), 'a,b\n1,2', 'CSV');
  return text;
});

// 57. sheetToPdf
await check('sheetToPdf', () => {
  const pdf = xl.sheetToPdf(sampleWorkbook());
  must(pdf.length > 0, '空バッファ');
  must(pdf.subarray(0, 4).toString('latin1') === '%PDF', 'PDF シグネチャが無い');
  return pdf;
});

// 58. sheetToPdfJa
await check('sheetToPdfJa', () => {
  const pdf = xl.sheetToPdfJa(sampleWorkbook());
  must(pdf.length > 0, '空バッファ');
  must(pdf.subarray(0, 4).toString('latin1') === '%PDF', 'PDF シグネチャが無い');
  return pdf;
});

// 59. sheetToXps
await check('sheetToXps', () => {
  const xps = xl.sheetToXps(sampleWorkbook());
  must(xps.length > 0, '空バッファ');
  mustEqual(xps.subarray(0, 2).toString('latin1'), 'PK', 'ZIP シグネチャが無い');
  return xps;
});

// 60. signXlsx
await check('signXlsx', () => {
  const { privateKey, publicKey } = generateKeyPairSync('rsa', {
    modulusLength: 2048,
    publicKeyEncoding: { type: 'spki', format: 'pem' },
    privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
  });
  const cert = '-----BEGIN CERTIFICATE-----\nMIIBfakecert\n-----END CERTIFICATE-----';
  const signed = xl.signXlsx(xl.writeXlsxBuffer(sampleWorkbook()), privateKey, cert);
  must(signed.length > 0, '空バッファ');
  mustEqual(xl.verifyXlsxSignature(signed, publicKey), true, '署名検証');
  return signed;
});

// 61. toCsv
await check('toCsv', () => {
  const text = xl.toCsv([[1, 'a'], [2, 'b']]);
  must(text.includes('1,a'), `想定外: ${text}`);
  return text;
});

// 62. toHtml
await check('toHtml', () => {
  const html = xl.toHtml(sampleWorkbook());
  must(html.includes('<table'), 'table が無い');
  return html;
});

// 63. toJson
await check('toJson', () => {
  const text = xl.toJson(sampleWorkbook());
  const parsed = JSON.parse(text);
  must(parsed !== null && typeof parsed === 'object', 'JSON オブジェクトでない');
  return text;
});

// 64. toMarkdown
await check('toMarkdown', () => {
  const md = xl.toMarkdown(sampleWorkbook());
  must(md.includes('|'), 'テーブル記法が無い');
  return md;
});

// 65. toMhtml
await check('toMhtml', () => {
  const mhtml = xl.toMhtml(sampleWorkbook());
  must(mhtml.length > 0, '空文字列');
  must(mhtml.includes('MIME') || mhtml.includes('multipart'), 'MHTML 構造が無い');
  return mhtml;
});

// 66. toSpreadsheetML
await check('toSpreadsheetML', () => {
  const xml = xl.toSpreadsheetML(sampleWorkbook());
  must(xml.includes('Workbook'), 'Workbook 要素が無い');
  return xml;
});

// 67. toTsv
await check('toTsv', () => {
  const tsv = xl.toTsv(sampleWorkbook());
  must(tsv.includes('\t'), 'タブが無い');
  return tsv;
});

// 68. tokenize
await check('tokenize', () => {
  const tokens = xl.tokenize('=SUM(A1:A2)');
  must(tokens.length > 0, 'トークンが空');
  must(tokens.some((t) => t.value.toUpperCase() === 'SUM'), 'SUM が無い');
  return tokens;
});

// 69. verifyXlsxSignature
await check('verifyXlsxSignature', () => {
  const { privateKey, publicKey } = generateKeyPairSync('rsa', {
    modulusLength: 2048,
    publicKeyEncoding: { type: 'spki', format: 'pem' },
    privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
  });
  const cert = '-----BEGIN CERTIFICATE-----\nMIIBfakecert\n-----END CERTIFICATE-----';
  const plain = xl.writeXlsxBuffer(sampleWorkbook());
  const signed = xl.signXlsx(plain, privateKey, cert);
  mustEqual(xl.verifyXlsxSignature(signed, publicKey), true, '署名済み');
  mustEqual(xl.verifyXlsxSignature(plain, publicKey), false, '未署名');
  return true;
});

// 70. whatIf
await check('whatIf', () => {
  const wb = new xl.Workbook();
  const sheet = wb.addSheet('Sheet1');
  sheet.set('A1', 1);
  sheet.setFormula('B1', '=A1*2');
  const out = xl.whatIf(
    wb,
    { sheet: 'Sheet1', ref: 'B1' },
    { sheet: 'Sheet1', ref: 'A1' },
    [1, 2, 3],
    xl.FUNCTIONS,
  );
  mustEqual(JSON.stringify(out), JSON.stringify([2, 4, 6]), '結果');
  return out;
});

// 71. whatIf2D
await check('whatIf2D', () => {
  const wb = new xl.Workbook();
  const sheet = wb.addSheet('Sheet1');
  sheet.set('A1', 1);
  sheet.set('A2', 10);
  sheet.setFormula('B1', '=A1+A2');
  const out = xl.whatIf2D(
    wb,
    { sheet: 'Sheet1', ref: 'B1' },
    { sheet: 'Sheet1', ref: 'A1' },
    [1, 2],
    { sheet: 'Sheet1', ref: 'A2' },
    [10, 20],
    xl.FUNCTIONS,
  );
  mustEqual(out.length, 2, '行数');
  mustEqual(out[0]![0], 11, '[0][0]');
  mustEqual(out[1]![1], 22, '[1][1]');
  return out;
});

// 72. writeOds
await check('writeOds', () => {
  const file = tmp('write.ods');
  xl.writeOds(sampleWorkbook(), file);
  must(existsSync(file), 'ファイルが無い');
  return true;
});

// 73. writeOdsBuffer
await check('writeOdsBuffer', () => {
  const buf = xl.writeOdsBuffer(sampleWorkbook());
  must(buf.length > 0, '空バッファ');
  return buf;
});

// 74. writeXls
await check('writeXls', () => {
  const file = tmp('write.xls');
  xl.writeXls(sampleWorkbook(), file);
  must(existsSync(file), 'ファイルが無い');
  return true;
});

// 75. writeXlsBuffer
await check('writeXlsBuffer', () => {
  const buf = xl.writeXlsBuffer(sampleWorkbook());
  must(buf.length > 0, '空バッファ');
  return buf;
});

// 76. writeXlsb
await check('writeXlsb', () => {
  const file = tmp('write.xlsb');
  xl.writeXlsb(sampleWorkbook(), file);
  must(existsSync(file), 'ファイルが無い');
  return true;
});

// 77. writeXlsbBuffer
await check('writeXlsbBuffer', () => {
  const buf = xl.writeXlsbBuffer(sampleWorkbook());
  must(buf.length > 0, '空バッファ');
  return buf;
});

// 78. writeXlsx
await check('writeXlsx', () => {
  const file = tmp('write.xlsx');
  xl.writeXlsx(sampleWorkbook(), file);
  must(existsSync(file), 'ファイルが無い');
  return true;
});

// 79. writeXlsxBuffer
await check('writeXlsxBuffer', () => {
  const buf = xl.writeXlsxBuffer(sampleWorkbook());
  must(buf.length > 0, '空バッファ');
  mustEqual(buf.subarray(0, 2).toString('latin1'), 'PK', 'ZIP シグネチャが無い');
  return buf;
});

// ---------------------------------------------------------------------------
// 後始末とサマリ
// ---------------------------------------------------------------------------

rmSync(workDir, { recursive: true, force: true });

const total = okCount + failCount;
console.log(`${okCount}/${79} OK`);
if (total !== 79) {
  console.log(`WARN: 実行したテスト数が 79 ではありません: ${total}`);
  process.exitCode = 1;
}
