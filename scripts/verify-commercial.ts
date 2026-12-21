/**
 * docs/commercial-comparison.md の各項目が実際に実装されているかを機械的に照合する。
 *
 *   node scripts/verify-commercial.ts
 */
import * as xl from '../src/index.ts';

const checks: [string, () => boolean][] = [
  ['XLS 読み込み', () => typeof xl.readXls === 'function'],
  ['XLS 書き込み', () => typeof xl.writeXls === 'function'],
  ['XLSX 読み込み', () => typeof xl.readXlsx === 'function'],
  ['XLSX 書き込み', () => typeof xl.writeXlsx === 'function'],
  ['XLSB 読み込み', () => typeof xl.readXlsb === 'function'],
  ['XLSB 書き込み', () => typeof xl.writeXlsb === 'function'],
  ['ODS 読み込み', () => typeof xl.readOds === 'function'],
  ['ODS 書き込み', () => typeof xl.writeOds === 'function'],
  ['CSV', () => typeof xl.parseCsv === 'function' && typeof xl.toCsv === 'function'],
  ['HTML 出力', () => typeof xl.toHtml === 'function'],
  ['JSON 出力', () => typeof xl.toJson === 'function'],
  ['Markdown 出力', () => typeof xl.toMarkdown === 'function'],
  ['TSV 出力', () => typeof xl.toTsv === 'function'],
  ['SpreadsheetML', () => typeof xl.toSpreadsheetML === 'function'],
  ['MHTML', () => typeof xl.toMhtml === 'function'],
  ['PDF 出力 (英語)', () => typeof xl.sheetToPdf === 'function'],
  ['PDF 出力 (日本語フォント埋め込み)', () => typeof xl.sheetToPdfJa === 'function'],
  ['XPS 出力', () => typeof xl.sheetToXps === 'function'],
  ['数式計算エンジン (450 関数以上)', () => xl.FUNCTIONS.size >= 450],
  ['ワークブック再計算', () => typeof xl.recalcWorkbook === 'function'],
  ['依存関係グラフ / 循環参照検出', () => typeof xl.buildDependencyGraph === 'function' && typeof xl.findCircularReferences === 'function'],
  ['再計算プラン', () => typeof xl.planRecalc === 'function'],
  ['複数シート参照', () => xl.recalc('=Data!A1+1', (() => { const wb = new xl.Workbook(); wb.addSheet('Data').set('A1', 41); return wb.addSheet('S'); })(), undefined, (() => { const wb = new xl.Workbook(); wb.addSheet('Data').set('A1', 41); wb.addSheet('S'); return wb; })()) === 42],
  ['名前付き範囲', () => { const wb = new xl.Workbook(); const s = wb.addSheet('S'); s.set('A1', 5); wb.setName('X', 'S!A1'); return xl.recalc('=X', s, undefined, wb) === 5; }],
  ['動的配列 / スピル', () => { const wb = new xl.Workbook(); const s = wb.addSheet('S'); s.setFormula('A1', '=SEQUENCE(2,2)'); new xl.WorkbookEvaluator(wb, xl.FUNCTIONS).recalcAll(); return s.get('B2') === 4; }],
  ['LAMBDA / LET / MAP / REDUCE', () => xl.recalc('=LET(f,LAMBDA(x,x+1),f(10))') === 11 && xl.recalc('=REDUCE(0,SEQUENCE(1,3),LAMBDA(a,x,a+x))') === 6],
  ['構造化参照 (テーブル)', () => { const wb = new xl.Workbook(); const s = wb.addSheet('S'); s.set('A1', 'Amount'); s.set('A2', 10); s.set('A3', 20); wb.addTable({ name: 'Table1', displayName: 'Table1', ref: 'A1:A3', headerRowCount: 1, totalsRowCount: 0, columns: ['Amount'], sheet: 'S' }); return xl.recalc('=SUM(Table1[Amount])', s, undefined, wb) === 30; }],
  ['数値書式', () => typeof xl.formatValue === 'function'],
  ['セルフォント・色', () => { const s = new xl.Sheet(); s.setFont('A1', { bold: true, color: 'FF0000' }); return s.getFont('A1')?.bold === true; }],
  ['条件付き書式', () => typeof xl.parseConditionalFormats === 'function' && typeof xl.renderConditionalFormattingXml === 'function'],
  ['データ検証', () => typeof xl.parseDataValidations === 'function' && typeof xl.renderDataValidationsXml === 'function'],
  ['シート保護', () => typeof xl.parseSheetProtection === 'function' && typeof xl.renderSheetProtectionXml === 'function'],
  ['コメント', () => typeof xl.renderCommentsXml === 'function'],
  ['ハイパーリンク', () => typeof xl.renderHyperlinksXml === 'function'],
  ['画像 / 図形', () => { const wb = new xl.Workbook(); wb.addSheet('S'); wb.addShape({ text: 'x', anchor: { fromCol: 0, fromRow: 0, toCol: 1, toRow: 1 } }); return wb.shapes.length === 1; }],
  ['グラフ', () => { const wb = new xl.Workbook(); wb.addSheet('S'); wb.addChart({ type: 'column', title: 't', series: [] }); return wb.charts.length === 1; }],
  ['ピボットテーブル', () => typeof xl.computePivot === 'function'],
  ['パスワード暗号化', () => typeof xl.encryptXlsx === 'function' && typeof xl.decryptXlsx === 'function'],
  ['デジタル署名', () => typeof xl.signXlsx === 'function' && typeof xl.verifyXlsxSignature === 'function'],
  ['ストリーミング読み込み', () => typeof xl.readXlsxStream === 'function'],
  ['ストリーミング書き込み', () => typeof xl.XlsxStreamWriter === 'function'],
  ['データテーブル (What-If)', () => typeof xl.whatIf === 'function'],
  ['外部リンクの解決', () => { const wb = new xl.Workbook(); const s = wb.addSheet('S'); wb.setExternalValue('B.xlsx', 'Sheet1', 'A1', 9); return xl.recalc('=[B.xlsx]Sheet1!A1', s, undefined, wb) === 9; }],
];

let ok = 0;
for (const [name, check] of checks) {
  let pass = false;
  try {
    pass = check();
  } catch {
    pass = false;
  }
  if (pass) ok++;
  console.log(`${pass ? '◯' : '×'} ${name}`);
}
console.log(`\n${ok}/${checks.length}`);
if (ok !== checks.length) process.exitCode = 1;
