/**
 * build コマンドの監査スクリプト。
 *
 *   node scripts/build-audit.ts
 *
 * bin/xlcompat.ts の commandBuild を対象に、
 *   - BuildSpec / BuildSheet / BuildCell の各フィールドの往復 (build -> readXlsx / readStyledXlsx)
 *   - 異常系 (終了コード 1 と "error: ..."、スタックトレース無し)
 *   - 出力形式 (.xlsx .ods .xls .xlsb .csv .json .html .md .tsv .xml .pdf .xps)
 * を検証し、"PASS <case>" / "FAIL <case>: <reason>" と最後に "checked: N, fails: M" を出力する。
 * FAIL が 1 件以上あれば終了コード 1。
 *
 * 一時ファイルは os.tmpdir() に作り、最後に削除する。
 */

import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { Workbook, readStyledXlsx, readXlsx } from '../src/index.ts';
import type { CellStyle, StyledWorkbook, XlsxWorkbook } from '../src/index.ts';

// ---------------------------------------------------------------------------
// セットアップ
// ---------------------------------------------------------------------------

const here = dirname(fileURLToPath(import.meta.url));
const cli = resolve(here, '..', 'bin', 'xlcompat.ts');
const workDir = mkdtempSync(join(tmpdir(), 'xlcompat-build-audit-'));
let serial = 0;

interface BuildRun {
  status: number | null;
  stdout: string;
  stderr: string;
  output: string;
  specPath: string;
}

interface AuditResult {
  name: string;
  ok: boolean;
  reason?: string;
}

const results: AuditResult[] = [];

/** 1 ケースを実行し、例外を FAIL として記録する。 */
function check(name: string, fn: () => void): void {
  try {
    fn();
    results.push({ name, ok: true });
  } catch (error) {
    results.push({ name, ok: false, reason: error instanceof Error ? error.message : String(error) });
  }
}

// ---------------------------------------------------------------------------
// アサーション
// ---------------------------------------------------------------------------

/** キー順に依存しない JSON 表現。undefined のプロパティは落ちる。 */
function stable(value: unknown): string {
  return JSON.stringify(value, (_key, v: unknown) => {
    if (v !== null && typeof v === 'object' && !Array.isArray(v) && !Buffer.isBuffer(v) && !(v instanceof Date)) {
      const sorted: Record<string, unknown> = {};
      for (const k of Object.keys(v as Record<string, unknown>).sort()) {
        sorted[k] = (v as Record<string, unknown>)[k];
      }
      return sorted;
    }
    return v;
  });
}

function eq(actual: unknown, expected: unknown, label: string): void {
  const a = stable(actual);
  const e = stable(expected);
  if (a !== e) throw new Error(`${label}: expected ${e}, got ${a}`);
}

function isTrue(cond: boolean, label: string): void {
  if (!cond) throw new Error(`${label}: expected true`);
}

function isFalse(cond: boolean, label: string): void {
  if (cond) throw new Error(`${label}: expected false`);
}

function approx(actual: number | undefined, expected: number, label: string, tolerance = 0.01): void {
  if (actual === undefined) throw new Error(`${label}: expected ~${expected}, got undefined`);
  if (Math.abs(actual - expected) > tolerance) throw new Error(`${label}: expected ~${expected}, got ${actual}`);
}

// ---------------------------------------------------------------------------
// 正規化ヘルパ (書き出し形式と読み戻し形式の差を吸収する)
// ---------------------------------------------------------------------------

/** "FF00FF00" / "00FF00" -> "00FF00" (8 桁は先頭のアルファを落とす)。 */
function normColor(value: string | null | undefined): string | null {
  if (value === undefined || value === null) return null;
  const hex = value.replace(/^#/, '').toUpperCase();
  return hex.length === 8 ? hex.slice(2) : hex;
}

/** "thin:FF0000" -> "thin:FF0000"、"medium" -> "medium"。 */
function normBorder(value: string | null | undefined): string | null {
  if (value === undefined || value === null) return null;
  const index = value.indexOf(':');
  if (index < 0) return value.toLowerCase();
  const style = value.slice(0, index).toLowerCase();
  const color = normColor(value.slice(index + 1));
  return color === null ? style : `${style}:${color}`;
}

/** "$A$1:$C$10" -> "A1:C10"。 */
function normRef(value: string): string {
  return value.replace(/\$/g, '').toUpperCase();
}

/** セル配置の vertical は OOXML では center、API では middle。 */
function normVertical(value: string | null | undefined): string | null {
  if (value === undefined || value === null) return null;
  return value === 'center' ? 'middle' : value;
}

// ---------------------------------------------------------------------------
// build 実行
// ---------------------------------------------------------------------------

function runCli(args: string[]): BuildRun {
  const result = spawnSync(process.execPath, [cli, ...args], { encoding: 'utf8' });
  return {
    status: result.status,
    stdout: result.stdout ?? '',
    stderr: result.stderr ?? '',
    output: '',
    specPath: '',
  };
}

function runRawSpec(specText: string, ext = '.xlsx'): BuildRun {
  serial++;
  const specPath = join(workDir, `spec-${serial}.json`);
  const output = join(workDir, `out-${serial}${ext}`);
  writeFileSync(specPath, specText, 'utf8');
  const run = runCli(['build', specPath, output]);
  return { ...run, output, specPath };
}

function runBuild(spec: unknown, ext = '.xlsx'): BuildRun {
  return runRawSpec(JSON.stringify(spec, null, 2), ext);
}

/** build が成功した前提で、xlsx 出力を readXlsx / readStyledXlsx で読み戻す。 */
function buildAndRead(spec: unknown): { xlsx: XlsxWorkbook; styled: StyledWorkbook; run: BuildRun } {
  const run = runBuild(spec);
  if (run.status !== 0) {
    throw new Error(`build failed (exit ${run.status}): ${run.stderr.trim()}`);
  }
  if (!existsSync(run.output)) throw new Error('出力ファイルが存在しない');
  const xlsx = readXlsx(run.output);
  const styled = readStyledXlsx(run.output);
  return { xlsx, styled, run };
}

function getSheet(xlsx: XlsxWorkbook, name: string) {
  const sheet = xlsx.workbook.getSheet(name);
  if (sheet === undefined) throw new Error(`シートが見つからない: ${name}`);
  return sheet;
}

function buildSheet(extra: Record<string, unknown>): XlsxWorkbook {
  const { xlsx } = buildAndRead({ sheets: [{ name: 'S1', ...extra }] });
  return xlsx;
}

function buildStyled(extra: Record<string, unknown>): { xlsx: XlsxWorkbook; styled: StyledWorkbook } {
  const { xlsx, styled } = buildAndRead({ sheets: [{ name: 'S1', ...extra }] });
  return { xlsx, styled };
}

function styleOf(styled: StyledWorkbook, ref: string): CellStyle {
  const style = styled.styleOf('S1', ref);
  if (style === undefined) throw new Error(`スタイルが見つからない: ${ref}`);
  return style;
}

/** 終了コード 1 + "error: ..." + スタックトレース無しを検証する。 */
function expectBuildError(name: string, run: BuildRun): void {
  check(name, () => {
    if (run.status === 0) throw new Error('終了コード 0 (エラーになるはず)');
    if (run.status !== 1) throw new Error(`終了コード ${String(run.status)} (期待値 1)`);
    const stderr = run.stderr.trim();
    if (!stderr.startsWith('error: ')) {
      throw new Error(`stderr が "error: " で始まらない: ${JSON.stringify(run.stderr)}`);
    }
    if (/\n\s+at\s/.test(run.stderr)) throw new Error('スタックトレースを含む');
    if (run.stdout.trim() !== '') throw new Error(`エラー時に stdout へ出力: ${JSON.stringify(run.stdout)}`);
  });
}

// ---------------------------------------------------------------------------
// ケース
// ---------------------------------------------------------------------------

try {
  // --- ブック全体 -----------------------------------------------------------

  check('properties', () => {
    const expected: Record<string, string> = {
      title: '監査タイトル',
      subject: 'Sub',
      creator: 'Auditor',
      keywords: 'k1,k2',
      description: 'Desc',
      lastModifiedBy: 'LM',
      category: 'Cat',
      company: 'ACME',
      manager: 'Mgr',
    };
    const { xlsx } = buildAndRead({
      properties: expected,
      sheets: [{ name: 'S1', cells: { A1: { value: 'x' } } }],
    });
    const got = xlsx.workbook.getProperties() as Record<string, unknown>;
    for (const [key, value] of Object.entries(expected)) eq(got[key], value, `properties.${key}`);
  });

  check('theme', () => {
    const theme =
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AuditTheme">' +
      '<a:themeElements/></a:theme>';
    const { xlsx } = buildAndRead({ theme, sheets: [{ name: 'S1', cells: { A1: { value: 1 } } }] });
    eq(xlsx.workbook.getTheme(), theme, 'theme');
  });

  check('date1904', () => {
    const { xlsx } = buildAndRead({ date1904: true, sheets: [{ name: 'S1', cells: { A1: { value: 1 } } }] });
    eq(xlsx.workbook.date1904, true, 'date1904');
  });

  check('activeSheet', () => {
    const { xlsx } = buildAndRead({
      activeSheet: 'S2',
      sheets: [{ name: 'S1' }, { name: 'S2' }, { name: 'S3' }],
    });
    eq(xlsx.workbook.activeSheetName, 'S2', 'activeSheet');
  });

  check('names', () => {
    const ref = 'Sheet1!$A$1:$B$2';
    const { xlsx } = buildAndRead({ names: { MyRange: ref }, sheets: [{ name: 'Sheet1' }] });
    eq(xlsx.workbook.getName('MyRange'), ref, 'definedName');
    eq(xlsx.workbook.nameEntries().length, 1, 'definedName count');
  });

  check('externalValues', () => {
    // 外部値は評価時のメモリ上にだけ存在し、ファイルには保存されない (writer 非対応)。
    // よって API レベルで解決を確認し、build 側は仕様を受け付けて壊れないことを確認する。
    const wb = new Workbook();
    wb.setExternalValue('Ext', 'Sheet1', 'A1', 42);
    eq(wb.getExternalValue('Ext', 'Sheet1', 'A1'), 42, 'external value (API)');
    const { xlsx } = buildAndRead({
      externalValues: [{ book: 'Ext', sheet: 'Sheet1', ref: 'A1', value: 42 }],
      sheets: [{ name: 'S1', cells: { A1: { value: 'ok' } } }],
    });
    eq(getSheet(xlsx, 'S1').get('A1'), 'ok', 'build accepts externalValues');
  });

  // --- シート設定 -----------------------------------------------------------

  check('hidden', () => {
    const xlsx = buildSheet({ hidden: true });
    isTrue(getSheet(xlsx, 'S1').isHidden(), 'hidden');
  });

  check('tabColor', () => {
    const xlsx = buildSheet({ tabColor: 'FF8800' });
    eq(normColor(getSheet(xlsx, 'S1').getTabColor()), 'FF8800', 'tabColor');
  });

  check('freezePanes', () => {
    const xlsx = buildSheet({ freezePanes: 'B2' });
    eq(getSheet(xlsx, 'S1').getFreezePanes(), 'B2', 'freezePanes');
  });

  check('autoFilter', () => {
    const xlsx = buildSheet({ autoFilter: 'A1:C10' });
    eq(getSheet(xlsx, 'S1').getAutoFilter(), 'A1:C10', 'autoFilter');
  });

  check('pageSetup', () => {
    const xlsx = buildSheet({
      pageSetup: { orientation: 'landscape', paperSize: 9, fitToWidth: 1, printArea: 'A1:C10' },
    });
    const setup = getSheet(xlsx, 'S1').getPageSetup();
    eq(setup.orientation, 'landscape', 'pageSetup.orientation');
    eq(setup.paperSize, 9, 'pageSetup.paperSize');
    eq(setup.fitToWidth, 1, 'pageSetup.fitToWidth');
    eq(normRef(setup.printArea ?? ''), 'A1:C10', 'pageSetup.printArea');
  });

  check('protection', () => {
    const xlsx = buildSheet({ protection: { sheet: true, passwordHash: 'ABCD' } });
    const protection = getSheet(xlsx, 'S1').protection;
    eq(protection?.sheet, true, 'protection.sheet');
    eq(protection?.passwordHash, 'ABCD', 'protection.passwordHash');
  });

  check('columnWidths', () => {
    const xlsx = buildSheet({ columnWidths: { '0': 12.5, '2': 20 } });
    const sheet = getSheet(xlsx, 'S1');
    approx(sheet.getColumnWidth(0), 12.5, 'columnWidths[0]');
    approx(sheet.getColumnWidth(2), 20, 'columnWidths[2]');
  });

  check('rowHeights', () => {
    const xlsx = buildSheet({ rowHeights: { '1': 30, '4': 15 } });
    const sheet = getSheet(xlsx, 'S1');
    approx(sheet.getRowHeight(1), 30, 'rowHeights[1]');
    approx(sheet.getRowHeight(4), 15, 'rowHeights[4]');
  });

  check('columnHidden', () => {
    const xlsx = buildSheet({ columnHidden: [1, 3] });
    const sheet = getSheet(xlsx, 'S1');
    isTrue(sheet.isColumnHidden(1), 'columnHidden[1]');
    isTrue(sheet.isColumnHidden(3), 'columnHidden[3]');
    isFalse(sheet.isColumnHidden(0), 'columnHidden[0]');
  });

  check('rowHidden', () => {
    const xlsx = buildSheet({ rowHidden: [0, 4] });
    const sheet = getSheet(xlsx, 'S1');
    isTrue(sheet.isRowHidden(0), 'rowHidden[0]');
    isTrue(sheet.isRowHidden(4), 'rowHidden[4]');
    isFalse(sheet.isRowHidden(1), 'rowHidden[1]');
  });

  check('rowOutline', () => {
    const xlsx = buildSheet({ rowOutline: { '1': 2, '3': 1 } });
    const sheet = getSheet(xlsx, 'S1');
    eq(sheet.getRowOutlineLevel(1), 2, 'rowOutline[1]');
    eq(sheet.getRowOutlineLevel(3), 1, 'rowOutline[3]');
    eq(sheet.getRowOutlineLevel(0), 0, 'rowOutline[0]');
  });

  check('merged', () => {
    const xlsx = buildSheet({ merged: ['A1:B2', 'C3:D4'] });
    eq(getSheet(xlsx, 'S1').mergedRanges, ['A1:B2', 'C3:D4'], 'merged');
  });

  check('autofit', () => {
    const xlsx = buildSheet({
      cells: { A1: { value: 'Hello' }, B1: { value: 'A much longer piece of text' } },
      autofit: true,
    });
    const sheet = getSheet(xlsx, 'S1');
    approx(sheet.getColumnWidth(0), 8, 'autofit A (min 8)');
    approx(sheet.getColumnWidth(1), 29, 'autofit B (27 + 2)');
  });

  // --- セル ----------------------------------------------------------------

  check('cell.value', () => {
    const xlsx = buildSheet({
      cells: { A1: { value: 42 }, B1: { value: 'hello' }, C1: { value: true }, D1: { value: 3.5 } },
    });
    const sheet = getSheet(xlsx, 'S1');
    eq(sheet.get('A1'), 42, 'number');
    eq(sheet.get('B1'), 'hello', 'string');
    eq(sheet.get('C1'), true, 'boolean');
    eq(sheet.get('D1'), 3.5, 'float');
  });

  check('cell.formula', () => {
    const xlsx = buildSheet({ cells: { A1: { formula: '=SUM(1,2)*3' } } });
    eq(getSheet(xlsx, 'S1').getFormula('A1'), '=SUM(1,2)*3', 'formula');
  });

  check('cell.format', () => {
    const { styled } = buildStyled({ cells: { A1: { value: 1234.5, format: '#,##0.00' } } });
    eq(styleOf(styled, 'A1').formatCode, '#,##0.00', 'formatCode');
  });

  check('cell.font', () => {
    const { styled } = buildStyled({
      cells: {
        A1: {
          value: 'x',
          font: { bold: true, italic: true, underline: true, size: 14, name: 'Arial', color: 'FF0000' },
        },
      },
    });
    const style = styleOf(styled, 'A1');
    eq(style.bold, true, 'font.bold');
    eq(style.italic, true, 'font.italic');
    eq(style.underline, true, 'font.underline');
    eq(style.fontSize, 14, 'font.size');
    eq(style.fontName, 'Arial', 'font.name');
    eq(normColor(style.fontColor), 'FF0000', 'font.color');
  });

  check('cell.fill', () => {
    const { styled } = buildStyled({ cells: { A1: { value: 'x', fill: { color: '00FF00' } } } });
    eq(normColor(styleOf(styled, 'A1').fillColor), '00FF00', 'fill.color');
  });

  check('cell.alignment', () => {
    const { styled } = buildStyled({
      cells: { A1: { value: 'x', alignment: { horizontal: 'right', vertical: 'middle', wrapText: true } } },
    });
    const style = styleOf(styled, 'A1');
    eq(style.horizontal, 'right', 'alignment.horizontal');
    eq(normVertical(style.vertical), 'middle', 'alignment.vertical');
    eq(style.wrapText, true, 'alignment.wrapText');
  });

  check('cell.border', () => {
    const { styled } = buildStyled({
      cells: {
        A1: {
          value: 'x',
          border: { top: 'thin:FF0000', bottom: 'medium', left: 'dashed:00FF00', right: 'thick:0000FF' },
        },
      },
    });
    const style = styleOf(styled, 'A1');
    eq(normBorder(style.borderTop), 'thin:FF0000', 'border.top');
    eq(normBorder(style.borderBottom), 'medium', 'border.bottom');
    eq(normBorder(style.borderLeft), 'dashed:00FF00', 'border.left');
    eq(normBorder(style.borderRight), 'thick:0000FF', 'border.right');
  });

  check('cell.richText', () => {
    const xlsx = buildSheet({
      cells: {
        A1: {
          richText: [
            { text: 'Hello ', bold: true, color: 'FF0000' },
            { text: 'World', italic: true, underline: true, size: 12, font: 'Arial' },
          ],
        },
      },
    });
    const runs = getSheet(xlsx, 'S1').getRichText('A1');
    if (runs === undefined) throw new Error('richText が復元されない');
    eq(
      runs.map((run) => ({
        text: run.text,
        bold: run.bold ?? false,
        italic: run.italic ?? false,
        underline: run.underline ?? false,
        size: run.size ?? null,
        font: run.font ?? null,
        color: normColor(run.color),
      })),
      [
        { text: 'Hello ', bold: true, italic: false, underline: false, size: null, font: null, color: 'FF0000' },
        { text: 'World', bold: false, italic: true, underline: true, size: 12, font: 'Arial', color: null },
      ],
      'richText runs',
    );
  });

  check('cell.comment', () => {
    const xlsx = buildSheet({
      cells: { A1: { value: 'x', comment: { author: 'Alice', text: 'Note here' } } },
    });
    const comment = getSheet(xlsx, 'S1').comments[0];
    eq({ ref: comment?.ref, author: comment?.author, text: comment?.text }, { ref: 'A1', author: 'Alice', text: 'Note here' }, 'comment');
  });

  check('cell.hyperlink', () => {
    const xlsx = buildSheet({
      cells: { A1: { value: 'x', hyperlink: { target: 'https://example.com', display: 'Example' } } },
    });
    const link = getSheet(xlsx, 'S1').hyperlinks[0];
    eq(
      { ref: link?.ref, target: link?.target, display: link?.display },
      { ref: 'A1', target: 'https://example.com', display: 'Example' },
      'hyperlink',
    );
  });

  // --- シートオブジェクト ---------------------------------------------------

  check('conditionalFormats', () => {
    const rule = { sqref: 'A1:A10', type: 'cellIs', operator: 'greaterThan', formulas: ['5'], priority: 1 };
    const xlsx = buildSheet({ conditionalFormats: [rule] });
    const got = getSheet(xlsx, 'S1').conditionalFormats[0];
    eq(got?.sqref, 'A1:A10', 'cf.sqref');
    eq(got?.type, 'cellIs', 'cf.type');
    eq(got?.operator, 'greaterThan', 'cf.operator');
    eq(got?.formulas, ['5'], 'cf.formulas');
    eq(got?.priority, 1, 'cf.priority');
  });

  check('dataValidations', () => {
    const dv = {
      sqref: 'B1:B5',
      type: 'list',
      formula1: '"a,b"',
      allowBlank: true,
      error: 'bad',
      prompt: 'choose',
    };
    const xlsx = buildSheet({ dataValidations: [dv] });
    const got = getSheet(xlsx, 'S1').dataValidations[0];
    eq(got?.sqref, 'B1:B5', 'dv.sqref');
    eq(got?.type, 'list', 'dv.type');
    eq(got?.formula1, '"a,b"', 'dv.formula1');
    eq(got?.allowBlank, true, 'dv.allowBlank');
    eq(got?.error, 'bad', 'dv.error');
    eq(got?.prompt, 'choose', 'dv.prompt');
  });

  check('tables', () => {
    const table = {
      name: 'Table1',
      displayName: 'Table1',
      ref: 'A1:C3',
      headerRowCount: 1,
      totalsRowCount: 0,
      columns: ['X', 'Y', 'Z'],
    };
    const xlsx = buildSheet({
      cells: {
        A1: { value: 'X' }, B1: { value: 'Y' }, C1: { value: 'Z' },
        A2: { value: 1 }, B2: { value: 2 }, C2: { value: 3 },
      },
      tables: [table],
    });
    const got = xlsx.workbook.tables[0];
    eq(got?.name, 'Table1', 'table.name');
    eq(got?.displayName, 'Table1', 'table.displayName');
    eq(got?.ref, 'A1:C3', 'table.ref');
    eq(got?.headerRowCount, 1, 'table.headerRowCount');
    eq(got?.totalsRowCount, 0, 'table.totalsRowCount');
    eq(got?.columns, ['X', 'Y', 'Z'], 'table.columns');
    eq(got?.sheet, 'S1', 'table.sheet');
  });

  check('charts', () => {
    const chart = {
      type: 'bar',
      title: 'Chart Title',
      series: [{ nameRef: 'S1!$B$1', categoryRef: 'S1!$A$2:$A$4', valueRef: 'S1!$B$2:$B$4' }],
    };
    const xlsx = buildSheet({
      cells: {
        A1: { value: 'Cat' }, B1: { value: 'Val' },
        A2: { value: 'a' }, B2: { value: 1 },
        A3: { value: 'b' }, B3: { value: 2 },
      },
      charts: [chart],
    });
    const got = xlsx.workbook.charts[0];
    eq(got?.type, 'bar', 'chart.type');
    eq(got?.title, 'Chart Title', 'chart.title');
    eq(got?.series[0]?.nameRef, 'S1!$B$1', 'chart.series.nameRef');
    eq(got?.series[0]?.categoryRef, 'S1!$A$2:$A$4', 'chart.series.categoryRef');
    eq(got?.series[0]?.valueRef, 'S1!$B$2:$B$4', 'chart.series.valueRef');
  });

  check('pivots', () => {
    const pivot = {
      fields: [
        { sourceIndex: 0, name: 'Region', area: 'row' },
        { sourceIndex: 1, name: 'Sales', area: 'data', function: 'sum' },
      ],
    };
    const xlsx = buildSheet({ pivots: [pivot] });
    const got = xlsx.workbook.pivots[0];
    if (got === undefined) throw new Error('ピボットが復元されない');
    const rowField = got.fields.find((field) => field.sourceIndex === 0);
    const dataField = got.fields.find((field) => field.sourceIndex === 1);
    eq(rowField?.name, 'Region', 'pivot.row.name');
    eq(rowField?.area, 'row', 'pivot.row.area');
    eq(dataField?.name, 'Sales', 'pivot.data.name');
    eq(dataField?.area, 'data', 'pivot.data.area');
    eq(dataField?.function, 'sum', 'pivot.data.function');
  });

  check('images', () => {
    // 1x1 の透明 PNG。
    const png = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
      'base64',
    );
    const pngPath = join(workDir, 'pixel.png');
    writeFileSync(pngPath, png);
    const anchor = { fromCol: 1, fromRow: 1, toCol: 3, toRow: 3 };
    const xlsx = buildSheet({ images: [{ path: pngPath, ...anchor }] });
    const image = xlsx.workbook.images[0];
    if (image === undefined) throw new Error('画像が復元されない');
    eq(image.extension, 'png', 'image.extension');
    eq(image.anchor, anchor, 'image.anchor');
    eq(image.sheet, 'S1', 'image.sheet');
    eq(image.data.equals(png), true, 'image.bytes');
  });

  check('shapes', () => {
    const anchor = { fromCol: 0, fromRow: 0, toCol: 2, toRow: 2 };
    const xlsx = buildSheet({ shapes: [{ text: 'Shape text', anchor, fillColor: 'FFFF00' }] });
    const shape = xlsx.workbook.shapes[0];
    if (shape === undefined) throw new Error('図形が復元されない');
    eq(shape.text, 'Shape text', 'shape.text');
    eq(shape.anchor, anchor, 'shape.anchor');
    eq(shape.sheet, 'S1', 'shape.sheet');
  });

  // --- 異常系 --------------------------------------------------------------

  expectBuildError('error.missingSpecFile', runCli(['build', join(workDir, 'no-such-spec.json'), join(workDir, 'x.xlsx')]));
  expectBuildError('error.brokenJson', runRawSpec('{ "sheets": ['));
  expectBuildError('error.missingArgs', runCli(['build']));
  expectBuildError('error.sheetsType', runBuild({ sheets: 'not-an-array' }));
  expectBuildError('error.cellsType', runBuild({ sheets: [{ name: 'S1', cells: [{ value: 1 }] }] }));
  expectBuildError('error.unknownField', runBuild({ unknownField: true, sheets: [{ name: 'S1' }] }));

  // --- 出力形式 ------------------------------------------------------------

  const formatSpec = {
    properties: { title: 'Formats' },
    sheets: [
      {
        name: 'S1',
        cells: { A1: { value: 'hello' }, A2: { value: 3.14 }, A3: { formula: '=A2*2' } },
      },
    ],
  };
  const extensions = ['.xlsx', '.ods', '.xls', '.xlsb', '.csv', '.json', '.html', '.md', '.tsv', '.xml', '.pdf', '.xps'];
  for (const ext of extensions) {
    check(`format ${ext}`, () => {
      const run = runBuild(formatSpec, ext);
      if (run.status !== 0) throw new Error(`build failed (exit ${String(run.status)}): ${run.stderr.trim()}`);
      if (!existsSync(run.output)) throw new Error('出力ファイルが存在しない');
      if (statSync(run.output).size === 0) throw new Error('出力ファイルが空');
    });
  }
} finally {
  rmSync(workDir, { recursive: true, force: true });
}

// ---------------------------------------------------------------------------
// 結果
// ---------------------------------------------------------------------------

for (const result of results) {
  if (result.ok) console.log(`PASS ${result.name}`);
  else console.log(`FAIL ${result.name}: ${result.reason ?? 'unknown'}`);
}
const fails = results.filter((result) => !result.ok).length;
console.log(`checked: ${results.length}, fails: ${fails}`);
if (fails > 0) process.exitCode = 1;
