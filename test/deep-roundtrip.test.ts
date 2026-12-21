/**
 * 深いラウンドトリップ検証: Workbook -> writeXlsxBuffer -> readXlsxBuffer -> Workbook
 *
 * 方針:
 *  - 「考えられるすべての機能」を 1 つの Workbook に設定し、1 回だけ write/read する。
 *  - 読み戻した Workbook (および styles.xml) に同じ情報があるかを 1 項目ずつ assert する。
 *  - 失われた項目は assert を失敗させて検出する (テストを緩めない)。
 *  - 読み戻し口が無い項目は、ZIP パーツの内容で書き出し自体を検証する。
 *  - 数式の評価結果のように readXlsxBuffer の設計上できないものだけ skip する。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';

import {
  Workbook,
  Sheet,
  writeXlsxBuffer,
  readXlsxBuffer,
  parseStyles,
  parseConditionalFormats,
  parseDataValidations,
  parseSheetProtection,
  XlError,
} from '../src/index.ts';
import type { ExcelValue, CellStyle, ChartDefinition, PivotDefinition, TableDefinition } from '../src/index.ts';
import { readZip } from '../src/xlsx.ts';
import type { RichTextRun } from '../src/sheet.ts';

// ---------------------------------------------------------------------------
// 共有フィクスチャ (1 回だけ write -> read)
// ---------------------------------------------------------------------------

const THEME_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="DeepTest">' +
  '<a:themeElements><a:clrScheme name="DeepTest">' +
  '<a:dk1><a:sysClr val="windowText"/></a:dk1><a:lt1><a:sysClr val="window"/></a:lt1>' +
  '</a:clrScheme></a:themeElements></a:theme>';

const LONG_TEXT = '長い文字列と日本語とASCIIが混ざるテキスト'.repeat(200);
const MULTILINE = '1行目\n2行目\r\n3行目\ttab 終端 ';
const EMOJI = '😀👍🏽🎌🧑‍💻';
const RICH_RUNS: RichTextRun[] = [
  { text: '太字 ', bold: true, size: 14, color: 'FF0000' },
  { text: '斜体', italic: true, underline: true, font: 'Arial' },
  { text: '\n改行と日本語' },
];

const TABLE: TableDefinition = {
  name: 'SalesTable',
  displayName: 'SalesTable',
  ref: 'A1:C4',
  headerRowCount: 1,
  totalsRowCount: 0,
  columns: ['地域', '金額', '数量'],
  sheet: 'Data',
};

const CHART: ChartDefinition = {
  type: 'column',
  title: '売上グラフ',
  series: [
    {
      nameRef: 'Main!$B$1',
      categoryRef: 'Main!$A$1:$A$3',
      valueRef: 'Main!$B$1:$B$3',
    },
  ],
  legend: 'right',
  dataLabels: true,
  style: 10,
};

const PIVOT: PivotDefinition = {
  fields: [
    { sourceIndex: 0, name: '地域', area: 'row' },
    { sourceIndex: 1, name: '金額', area: 'data', function: 'sum' },
  ],
};

const PNG_BYTES = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4, 5]);
const SHAPE_TEXT = '図形テキスト <&>';
const VBA_BYTES = Buffer.from('fake-vba-project-bytes');
const CREATED = new Date('2020-01-02T03:04:05.000Z');
const MODIFIED = new Date('2021-06-07T08:09:10.000Z');

function buildEverything(): Workbook {
  const wb = new Workbook();
  const main = wb.addSheet('Main');
  const data = wb.addSheet('Data');
  const hidden = wb.addSheet('Hidden');
  hidden.set('A1', 'hidden sheet');
  hidden.setHidden(true);

  // --- 値 ---------------------------------------------------------------
  main.set('A1', 42);
  main.set('A2', 3.5);
  main.set('A3', -0.25);
  main.set('A4', 1e300);
  main.set('A5', true);
  main.set('A6', false);
  main.set('A7', new XlError('#N/A'));
  main.set('A8', '');
  main.set('A9', null);
  main.set('B1', LONG_TEXT);
  main.set('B2', '日本語の文字列');
  main.set('B3', EMOJI);
  main.set('B4', MULTILINE);
  main.set('B5', 'A & B < C > D "quote" \'apos\'');

  // --- 数式 -------------------------------------------------------------
  main.set('C1', 45.25);
  main.setFormula('C1', '=SUM(A1:A3)');
  main.setFormula('C2', '=IF(A1>0,"yes","no")');
  main.setFormula('C3', '=VLOOKUP(2,A1:B5,2,FALSE)');
  main.setFormula('C4', '=LET(x,1,x+2)');
  main.setFormula('C5', '=Data!A1+Main!A1');
  main.setFormula('C6', '=IF(A2>0,"日本語 ""quoted""","no")');

  // --- セル書式 ---------------------------------------------------------
  main.set('D1', 1234.5);
  main.setFormat('D1', '#,##0.00');
  main.set('D2', 45000);
  main.setFormat('D2', 'yyyy-mm-dd');
  main.set('D3', 'text');
  main.setFormat('D3', '@');
  main.set('D4', 'font');
  main.setFont('D4', {
    bold: true,
    italic: true,
    underline: true,
    size: 14,
    name: 'Arial',
    color: 'FF0000',
  });
  main.set('D5', 'fill');
  main.setFill('D5', { color: 'FFCC00' });
  main.set('D6', 'align');
  main.setAlignment('D6', { horizontal: 'center', vertical: 'middle', wrapText: true });
  main.set('D7', 'border');
  main.setBorder('D7', {
    top: 'thin:FF0000',
    bottom: 'double:00FF00',
    left: 'dashed:0000FF',
    right: 'thin',
  });
  main.set('E1', RICH_RUNS.map((run) => run.text).join(''));
  main.setRichText('E1', RICH_RUNS);

  // --- シートレイアウト ---------------------------------------------------
  main.setColumnWidth(0, 20);
  main.setColumnWidth(3, 8.5);
  main.setColumnHidden(5, true);
  main.setRowHeight(0, 30);
  main.setRowHeight(4, 12.75);
  main.setRowHidden(6, true);
  main.setRowOutlineLevel(7, 2);
  main.addMergedRange('A10', 'B11');
  main.setAutoFilter('A1:D7');
  main.setTabColor('#00FF00');
  main.setFreezePanes('B2');
  main.setPageSetup({
    orientation: 'landscape',
    paperSize: 9,
    fitToWidth: 1,
    printArea: 'A1:D10',
  });

  // --- 付加情報 ---------------------------------------------------------
  main.addComment({ ref: 'A1', author: 'tester', text: '複数行\nコメント <&>' });
  main.addHyperlink({ ref: 'A2', target: 'https://example.com/path?q=1', display: '例' });
  main.addHyperlink({ ref: 'A3', target: '#Data!A1' });
  main.addConditionalFormat({
    sqref: 'A1:A5',
    type: 'cellIs',
    operator: 'greaterThan',
    formulas: ['3'],
    priority: 1,
  });
  main.addDataValidation({
    sqref: 'A1:A5',
    type: 'list',
    formula1: '"a,b,c"',
    allowBlank: true,
    prompt: '選択してください',
    error: '無効な値',
  });
  main.setProtection({ sheet: true, passwordHash: 'ABCD' });

  // --- ブック構成 -------------------------------------------------------
  wb.setActiveSheet('Data');
  wb.setName('MyRange', 'Main!$A$1:$B$2');
  wb.date1904 = true;
  wb.setTheme(THEME_XML);
  wb.setProperties({
    title: '深いラウンドトリップ',
    subject: '件名',
    creator: '作成者',
    keywords: 'キーワード',
    description: '説明文',
    lastModifiedBy: '更新者',
    created: CREATED,
    modified: MODIFIED,
    category: 'カテゴリ',
    company: '会社名',
    manager: '管理者',
  });
  wb.addTable(TABLE);

  // --- 埋め込みオブジェクト -----------------------------------------------
  wb.addImage({
    data: PNG_BYTES,
    extension: 'png',
    anchor: { fromCol: 0, fromRow: 0, toCol: 2, toRow: 3 },
    sheet: 'Main',
  });
  wb.addShape({
    text: SHAPE_TEXT,
    anchor: { fromCol: 3, fromRow: 5, toCol: 5, toRow: 8 },
    sheet: 'Main',
    fillColor: '#112233',
    lineColor: '445566',
  });
  wb.addChart(CHART);
  wb.addPivot(PIVOT);
  wb.setVbaProject(VBA_BYTES);

  return wb;
}

const SOURCE = buildEverything();
const BUF = writeXlsxBuffer(SOURCE);
const PARSED = readXlsxBuffer(BUF);
const ZIP = readZip(BUF);
const STYLES_XML = ZIP.get('xl/styles.xml')!.toString('utf8');
const STYLE_TABLE = parseStyles(STYLES_XML);
const MAIN = PARSED.workbook.getSheet('Main')!;
const SHEET1_XML = ZIP.get('xl/worksheets/sheet1.xml')!.toString('utf8');

/** cellXfs のスタイル ID からセルスタイルを引く。 */
function styleOf(sheetName: string, ref: string): CellStyle | undefined {
  const key = `${sheetName}!${ref.replace(/\$/g, '').toUpperCase()}`;
  const sid = PARSED.styleIds.get(key) ?? 0;
  return STYLE_TABLE.byId(sid);
}

/** "FFRRGGBB" / "RRGGBB" を RRGGBB に正規化する。 */
function rgb6(color: string | null | undefined): string | null {
  if (color === null || color === undefined) return null;
  const raw = color.replace(/^#/, '').toUpperCase();
  return raw.length === 8 ? raw.slice(2) : raw;
}

/** ExcelValue を XlError のコードまで含めて比較する。 */
function assertExcelValue(actual: ExcelValue, expected: ExcelValue): void {
  if (expected instanceof XlError) {
    assert.ok(actual instanceof XlError, `エラー値が必要だが ${String(actual)} だった`);
    assert.equal(actual.code, expected.code);
  } else {
    assert.deepEqual(actual, expected);
  }
}

// ---------------------------------------------------------------------------
// 1. 値
// ---------------------------------------------------------------------------

test('値のラウンドトリップ', async (t) => {
  const cases: [string, ExcelValue][] = [
    ['A1 数値', 42],
    ['A2 小数', 3.5],
    ['A3 負の小数', -0.25],
    ['A4 巨大数値', 1e300],
    ['A5 true', true],
    ['A6 false', false],
    ['A7 エラー #N/A', new XlError('#N/A')],
    ['A8 空文字列', ''],
    ['A9 空セル', null],
    ['B1 長い文字列', LONG_TEXT],
    ['B2 日本語', '日本語の文字列'],
    ['B3 絵文字', EMOJI],
    ['B4 改行を含む文字列', MULTILINE],
    ['B5 XML 特殊文字', 'A & B < C > D "quote" \'apos\''],
  ];
  for (const [label, expected] of cases) {
    await t.test(label, () => {
      const ref = label.slice(0, 2);
      assertExcelValue(MAIN.get(ref), expected);
    });
  }
});

// ---------------------------------------------------------------------------
// 2. 数式
// ---------------------------------------------------------------------------

test('数式のラウンドトリップ', async (t) => {
  const cases: [string, string][] = [
    ['C1', '=SUM(A1:A3)'],
    ['C2', '=IF(A1>0,"yes","no")'],
    ['C3', '=VLOOKUP(2,A1:B5,2,FALSE)'],
    ['C4', '=LET(x,1,x+2)'],
    ['C5', '=Data!A1+Main!A1'],
    ['C6', '=IF(A2>0,"日本語 ""quoted""","no")'],
  ];
  for (const [ref, formula] of cases) {
    await t.test(`${ref} ${formula}`, () => {
      assert.equal(MAIN.getFormula(ref), formula);
    });
  }
  await t.test(
    '数式の評価結果',
    { skip: 'readXlsxBuffer は数式を評価せずキャッシュ値のみ読む (評価は recalc の責務)' },
    () => {},
  );
});

// ---------------------------------------------------------------------------
// 3. セル書式 (styles.xml + styleIds 経由)
// ---------------------------------------------------------------------------

test('セル書式のラウンドトリップ', async (t) => {
  await t.test('数値書式 #,##0.00', () => {
    assert.equal(styleOf('Main', 'D1')?.formatCode, '#,##0.00');
  });
  await t.test('日付書式 yyyy-mm-dd', () => {
    assert.equal(styleOf('Main', 'D2')?.formatCode, 'yyyy-mm-dd');
  });
  await t.test('テキスト書式 @', () => {
    assert.equal(styleOf('Main', 'D3')?.formatCode, '@');
  });
  await t.test('フォント太字', () => {
    assert.equal(styleOf('Main', 'D4')?.bold, true);
  });
  await t.test('フォント斜体', () => {
    assert.equal(styleOf('Main', 'D4')?.italic, true);
  });
  await t.test('フォントサイズ', () => {
    assert.equal(styleOf('Main', 'D4')?.fontSize, 14);
  });
  await t.test('フォント名', () => {
    assert.equal(styleOf('Main', 'D4')?.fontName, 'Arial');
  });
  await t.test('フォント色', () => {
    assert.equal(rgb6(styleOf('Main', 'D4')?.fontColor), 'FF0000');
  });
  await t.test('塗りつぶし色', () => {
    assert.equal(rgb6(styleOf('Main', 'D5')?.fillColor), 'FFCC00');
  });
  await t.test('罫線 (borderId が既定以外)', () => {
    assert.notEqual(styleOf('Main', 'D7')?.borderId, 0);
  });

  // ここから下は「読み戻し API では失われる」項目。
  // 情報自体は styles.xml に書かれている (直後の raw チェックで確認) が、
  // CellStyle 型に該当フィールドが無いため Workbook 経由では取り出せない。
  type StyleProbe = CellStyle & {
    underline?: boolean;
    horizontal?: string;
    vertical?: string;
    wrapText?: boolean;
    border?: unknown;
  };
  const probe = (ref: string): StyleProbe => styleOf('Main', ref) as StyleProbe;

  await t.test('styles.xml に下線 <u/> が書かれている', () => {
    assert.ok(STYLES_XML.includes('<u/>'));
  });
  await t.test('フォント下線 (CellStyle.underline が無く失われる)', () => {
    assert.equal(probe('D4').underline, true);
  });

  await t.test('styles.xml に配置 horizontal/vertical/wrapText が書かれている', () => {
    assert.ok(STYLES_XML.includes('horizontal="center"'));
    assert.ok(STYLES_XML.includes('vertical="center"'));
    assert.ok(STYLES_XML.includes('wrapText="1"'));
  });
  await t.test('配置 horizontal (CellStyle に alignment が無く失われる)', () => {
    assert.equal(probe('D6').horizontal, 'center');
  });
  await t.test('配置 vertical (CellStyle に alignment が無く失われる)', () => {
    assert.equal(probe('D6').vertical, 'center');
  });
  await t.test('配置 wrapText (CellStyle に alignment が無く失われる)', () => {
    assert.equal(probe('D6').wrapText, true);
  });
  await t.test('罫線の各辺', () => {
    const st = probe('D7');
    assert.equal(st.borderTop, 'thin:FF0000');
    assert.equal(st.borderBottom, 'double:00FF00');
    assert.equal(st.borderLeft, 'dashed:0000FF');
    assert.equal(st.borderRight, 'thin');
  });
});

// ---------------------------------------------------------------------------
// 4. シートレイアウト
// ---------------------------------------------------------------------------

test('シートレイアウトのラウンドトリップ', async (t) => {
  await t.test('列幅 0', () => assert.equal(MAIN.getColumnWidth(0), 20));
  await t.test('列幅 3 (小数)', () => assert.equal(MAIN.getColumnWidth(3), 8.5));
  await t.test('非表示列 5', () => assert.equal(MAIN.isColumnHidden(5), true));
  await t.test('行高 0', () => assert.equal(MAIN.getRowHeight(0), 30));
  await t.test('行高 4 (小数)', () => assert.equal(MAIN.getRowHeight(4), 12.75));
  await t.test('非表示行 6', () => assert.equal(MAIN.isRowHidden(6), true));
  await t.test('アウトラインレベル 7', () => assert.equal(MAIN.getRowOutlineLevel(7), 2));
  await t.test('セル結合', () => assert.deepEqual(MAIN.mergedRanges, ['A10:B11']));
  await t.test('オートフィルタ', () => assert.equal(MAIN.getAutoFilter(), 'A1:D7'));
  await t.test('タブ色', () => assert.equal(MAIN.getTabColor(), '00FF00'));
  await t.test('フリーズペイン', () => assert.equal(MAIN.getFreezePanes(), 'B2'));
  await t.test('ページ設定', () => {
    assert.deepEqual(MAIN.getPageSetup(), {
      orientation: 'landscape',
      paperSize: 9,
      fitToWidth: 1,
      printArea: 'A1:D10',
    });
  });
});

// ---------------------------------------------------------------------------
// 5. 付加情報 (コメント・ハイパーリンク・条件付き書式・データ検証・保護)
// ---------------------------------------------------------------------------

test('付加情報のラウンドトリップ', async (t) => {
  // 書き出し側: ZIP / worksheet XML に情報があるか
  await t.test('ZIP: コメントパーツ', () => {
    const xml = ZIP.get('xl/comments1.xml')?.toString('utf8') ?? '';
    assert.ok(xml.includes('tester'));
    assert.ok(xml.includes('複数行'));
  });
  await t.test('ZIP: ハイパーリンクとリレーション', () => {
    assert.ok(SHEET1_XML.includes('<hyperlink'));
    const rels = ZIP.get('xl/worksheets/_rels/sheet1.xml.rels')?.toString('utf8') ?? '';
    assert.ok(rels.includes('https://example.com/path?q=1'));
  });
  await t.test('ZIP: 条件付き書式', () => {
    const rules = parseConditionalFormats(SHEET1_XML);
    assert.equal(rules.length, 1);
    assert.equal(rules[0]!.sqref, 'A1:A5');
    assert.equal(rules[0]!.type, 'cellIs');
    assert.deepEqual(rules[0]!.formulas, ['3']);
  });
  await t.test('ZIP: データ検証', () => {
    const validations = parseDataValidations(SHEET1_XML);
    assert.equal(validations.length, 1);
    assert.equal(validations[0]!.sqref, 'A1:A5');
    assert.equal(validations[0]!.type, 'list');
    assert.equal(validations[0]!.formula1, '"a,b,c"');
  });
  await t.test('ZIP: シート保護', () => {
    const protection = parseSheetProtection(SHEET1_XML);
    assert.equal(protection.protected, true);
    assert.equal(protection.passwordHash, 'ABCD');
  });

  // 読み戻し側: Workbook API ではどうなるか
  await t.test('コメントが Workbook に読み戻る (readXlsxBuffer はコメントを読まない)', () => {
    assert.deepEqual(MAIN.comments, [
      { ref: 'A1', author: 'tester', text: '複数行\nコメント <&>' },
    ]);
  });
  await t.test('ハイパーリンクが Workbook に読み戻る (readXlsxBuffer は hyperlinks を読まない)', () => {
    assert.deepEqual(MAIN.hyperlinks, [
      { ref: 'A2', target: 'https://example.com/path?q=1', display: '例' },
      { ref: 'A3', target: '#Data!A1' },
    ]);
  });
  await t.test('条件付き書式が Workbook に読み戻る (readXlsxBuffer は未接続)', () => {
    assert.equal(MAIN.conditionalFormats.length, 1);
  });
  await t.test('データ検証が Workbook に読み戻る (readXlsxBuffer は未接続)', () => {
    assert.equal(MAIN.dataValidations.length, 1);
  });
  await t.test('シート保護が Workbook に読み戻る (readXlsxBuffer は未接続)', () => {
    assert.deepEqual(MAIN.protection, { sheet: true, passwordHash: 'ABCD' });
  });
});

// ---------------------------------------------------------------------------
// 6. ブック構成 (シート・テーマ・名前・メタデータ・テーブル)
// ---------------------------------------------------------------------------

test('ブック構成のラウンドトリップ', async (t) => {
  await t.test('シート名と順序', () => {
    assert.deepEqual(PARSED.workbook.sheetNames(), ['Main', 'Data', 'Hidden']);
  });
  await t.test('アクティブシート', () => {
    assert.equal(PARSED.workbook.activeSheetName, 'Data');
  });
  await t.test('非表示シート', () => {
    assert.equal(PARSED.workbook.getSheet('Hidden')?.isHidden(), true);
  });
  await t.test('名前付き範囲', () => {
    assert.equal(PARSED.workbook.getName('MyRange'), 'Main!$A$1:$B$2');
  });
  await t.test('date1904', () => {
    assert.equal(PARSED.workbook.date1904, true);
  });
  await t.test('テーマ XML', () => {
    assert.equal(PARSED.workbook.getTheme(), THEME_XML);
  });
  await t.test('テーブル定義', () => {
    assert.deepEqual(PARSED.workbook.tables, [TABLE]);
  });
  await t.test('文書プロパティ (文字列)', () => {
    const props = PARSED.workbook.getProperties();
    assert.equal(props.title, '深いラウンドトリップ');
    assert.equal(props.subject, '件名');
    assert.equal(props.creator, '作成者');
    assert.equal(props.keywords, 'キーワード');
    assert.equal(props.description, '説明文');
    assert.equal(props.lastModifiedBy, '更新者');
    assert.equal(props.category, 'カテゴリ');
    assert.equal(props.company, '会社名');
    assert.equal(props.manager, '管理者');
  });
  await t.test('文書プロパティ (日時)', () => {
    const props = PARSED.workbook.getProperties();
    assert.equal(props.created?.getTime(), CREATED.getTime());
    assert.equal(props.modified?.getTime(), MODIFIED.getTime());
  });
});

// ---------------------------------------------------------------------------
// 7. 埋め込みオブジェクト (画像・図形・グラフ・ピボット・VBA)
// ---------------------------------------------------------------------------

test('埋め込みオブジェクトのラウンドトリップ', async (t) => {
  // 書き出し側: ZIP パーツの内容
  await t.test('ZIP: 画像バイト列', () => {
    const media = ZIP.get('xl/media/image1.png');
    assert.ok(media !== undefined);
    assert.equal(Buffer.compare(media, PNG_BYTES), 0);
  });
  await t.test('ZIP: 図形テキスト', () => {
    const drawings = [...ZIP.entries()]
      .filter(([name]) => /^xl\/drawings\/drawing\d+\.xml$/.test(name))
      .map(([, buf]) => buf.toString('utf8'))
      .join('');
    assert.ok(drawings.includes('図形テキスト'));
    assert.ok(drawings.includes('112233'));
  });
  await t.test('ZIP: グラフ', () => {
    const chart = ZIP.get('xl/charts/chart1.xml')?.toString('utf8') ?? '';
    assert.ok(chart.includes('売上グラフ'));
  });
  await t.test('ZIP: ピボットテーブル', () => {
    const pivot = ZIP.get('xl/pivotTables/pivotTable1.xml')?.toString('utf8') ?? '';
    assert.ok(pivot.includes('地域'));
  });
  await t.test('ZIP: VBA プロジェクト', () => {
    const vba = ZIP.get('xl/vbaProject.bin');
    assert.ok(vba !== undefined);
    assert.equal(Buffer.compare(vba, VBA_BYTES), 0);
  });

  // 読み戻し側
  await t.test('VBA プロジェクトが Workbook に読み戻る', () => {
    assert.equal(Buffer.compare(PARSED.workbook.vbaProject!, VBA_BYTES), 0);
  });
  // 以下は Workbook に getter はあるが readXlsxBuffer が復元しない項目。
  await t.test('画像が Workbook に読み戻る (readXlsxBuffer は image を復元しない)', () => {
    assert.equal(PARSED.workbook.images.length, 1);
  });
  await t.test('図形が Workbook に読み戻る (readXlsxBuffer は shape を復元しない)', () => {
    assert.equal(PARSED.workbook.shapes.length, 1);
  });
  await t.test('グラフが Workbook に読み戻る (readXlsxBuffer は chart を復元しない)', () => {
    assert.equal(PARSED.workbook.charts.length, 1);
  });
  await t.test('ピボットが Workbook に読み戻る (readXlsxBuffer は pivot を復元しない)', () => {
    assert.equal(PARSED.workbook.pivots.length, 1);
  });
});

// ---------------------------------------------------------------------------
// 8. 往復の安定性 (write -> read -> write -> read)
// ---------------------------------------------------------------------------

/** Workbook の観測可能な状態を決定的な形にまとめる。 */
function snapshot(wb: Workbook): unknown {
  const sorted = <T,>(items: T[]): unknown[] =>
    [...items]
      .map((item) => JSON.stringify(item))
      .sort()
      .map((item) => JSON.parse(item));
  return {
    date1904: wb.date1904,
    active: wb.activeSheetName,
    names: wb.nameEntries().sort(),
    theme: wb.getTheme(),
    properties: wb.getProperties(),
    tables: wb.tables,
    sheets: wb.sheetNames().map((name) => {
      const sheet: Sheet = wb.getSheet(name)!;
      return {
        name,
        hidden: sheet.isHidden(),
        cells: sorted(sheet.cellEntries()),
        formulas: sorted(sheet.formulaEntries()),
        formats: sorted(sheet.formatEntries()),
        fonts: sorted(sheet.fontEntries()),
        fills: sorted(sheet.fillEntries()),
        alignments: sorted(sheet.alignmentEntries()),
        borders: sorted(sheet.borderEntries()),
        richTexts: sorted(sheet.richTextEntries()),
        merged: sheet.mergedRanges,
        columnWidths: sorted(sheet.columnWidthEntries()),
        rowHeights: sorted(sheet.rowHeightEntries()),
        hiddenColumns: sheet.hiddenColumnEntries(),
        hiddenRows: sheet.hiddenRowEntries(),
        outline: sorted(sheet.rowOutlineEntries()),
        tabColor: sheet.getTabColor(),
        freezePanes: sheet.getFreezePanes(),
        pageSetup: sheet.getPageSetup(),
        autoFilter: sheet.getAutoFilter(),
        comments: sorted(sheet.comments),
        hyperlinks: sorted(sheet.hyperlinks),
        conditionalFormats: sorted(sheet.conditionalFormats),
        dataValidations: sorted(sheet.dataValidations),
        protection: sheet.protection ?? null,
      };
    }),
  };
}

test('往復の安定性 (write -> read -> write -> read)', async (t) => {
  const first = PARSED.workbook;
  const secondBuf = writeXlsxBuffer(first);
  const second = readXlsxBuffer(secondBuf).workbook;

  await t.test('2 回目の往復で Workbook の状態が変わらない', () => {
    assert.deepEqual(snapshot(second), snapshot(first));
  });
  await t.test('2 回目もシート構成が同じ', () => {
    assert.deepEqual(second.sheetNames(), first.sheetNames());
  });
  await t.test('2 回目も値が同じ', () => {
    for (const [ref, value] of MAIN.cellEntries()) {
      assertExcelValue(second.getSheet('Main')!.get(ref), value);
    }
  });
});
