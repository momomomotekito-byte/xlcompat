/**
 * 追加のエクスポート形式。
 *
 * - toMarkdown:       シートを Markdown の見出し + テーブルにする
 * - toTsv:            シートをタブ区切りテキストにする
 * - toSpreadsheetML:  Excel 2003 XML (SpreadsheetML) にする
 *
 * どれも「使用範囲」(値または数式が入っている最大行・最大列) を基準に、
 * A1 から矩形に出力する。既存ファイルは変更せず、このファイルだけで完結する。
 */

import { formatRef, parseRef } from './sheet.ts';
import { XlError, numberToText, toText } from './value.ts';
import { tokenize } from './tokenizer.ts';
import type { ExcelValue } from './value.ts';
import type { Sheet } from './sheet.ts';
import type { Workbook } from './workbook.ts';

export interface ToMarkdownOptions {
  /** このシートだけを出力する。省略時は全シート。 */
  sheet?: string;
}

export interface ToTsvOptions {
  /** このシートだけを出力する。省略時は全シート。 */
  sheet?: string;
}

/** 使用範囲 (0 始まりの最大行・最大列)。 */
interface UsedRange {
  maxRow: number;
  maxCol: number;
}

/** 出力対象のシートを決める (見つからなければ空)。 */
function selectSheets(workbook: Workbook, name: string | undefined): Sheet[] {
  if (name !== undefined) {
    const sheet = workbook.getSheet(name);
    return sheet ? [sheet] : [];
  }
  const out: Sheet[] = [];
  for (const sheetName of workbook.sheetNames()) {
    const sheet = workbook.getSheet(sheetName);
    if (sheet) out.push(sheet);
  }
  return out;
}

/**
 * 使用範囲を求める。値が null のセルは無視し、数式は値が無くても範囲に含める。
 * 何も無ければ null。
 */
function usedRange(sheet: Sheet): UsedRange | null {
  let maxRow = -1;
  let maxCol = -1;
  const extend = (ref: string): void => {
    const { col, row } = parseRef(ref);
    if (col > maxCol) maxCol = col;
    if (row > maxRow) maxRow = row;
  };
  for (const [ref, value] of sheet.cellEntries()) {
    if (value !== null) extend(ref);
  }
  for (const [ref] of sheet.formulaEntries()) extend(ref);
  return maxRow < 0 ? null : { maxRow, maxCol };
}

/** Markdown 用に | と改行をエスケープする。 */
function escapeMarkdown(text: string): string {
  return text.replace(/\r\n|\r|\n/g, '<br>').replace(/\|/g, '\\|');
}

/** シートを Markdown の見出し + テーブルにする。 */
function sheetToMarkdown(sheet: Sheet): string {
  const lines: string[] = [`## ${sheet.name}`];
  const range = usedRange(sheet);
  if (!range) return lines.join('\n');

  lines.push('');
  for (let row = 0; row <= range.maxRow; row++) {
    const cells: string[] = [];
    for (let col = 0; col <= range.maxCol; col++) {
      cells.push(escapeMarkdown(toText(sheet.get(formatRef(col, row)))));
    }
    lines.push(`| ${cells.join(' | ')} |`);
    // 1 行目をヘッダー行とみなし、直後に区切り線を入れる
    if (row === 0) {
      const sep = new Array<string>(range.maxCol + 1).fill('---');
      lines.push(`| ${sep.join(' | ')} |`);
    }
  }
  return lines.join('\n');
}

/**
 * ワークブックを Markdown にする。
 * 各シートは「## シート名」の見出しとテーブルで出力し、シート間は空行で区切る。
 * テーブルは 1 行目をヘッダー行、2 行目を区切り線 (---) とする。
 */
export function toMarkdown(workbook: Workbook, options: ToMarkdownOptions = {}): string {
  return selectSheets(workbook, options.sheet)
    .map((sheet) => sheetToMarkdown(sheet))
    .join('\n\n');
}

/** TSV 用にタブ・改行・ダブルクォートを含むフィールドをクォートする。 */
function tsvField(text: string): string {
  if (!/[\t\r\n"]/.test(text)) return text;
  return `"${text.replace(/"/g, '""')}"`;
}

/** シートをタブ区切りテキストにする (行区切りは CRLF)。 */
function sheetToTsv(sheet: Sheet): string {
  const range = usedRange(sheet);
  if (!range) return '';
  const rows: string[] = [];
  for (let row = 0; row <= range.maxRow; row++) {
    const cells: string[] = [];
    for (let col = 0; col <= range.maxCol; col++) {
      cells.push(tsvField(toText(sheet.get(formatRef(col, row)))));
    }
    rows.push(cells.join('\t'));
  }
  return rows.join('\r\n');
}

/**
 * ワークブックをタブ区切りテキストにする。
 * 行区切りは CRLF。タブ・改行・ダブルクォートを含むセルは "" でクォートする。
 * 複数シートは空行 (CRLF + CRLF) で区切って順に連結する。
 */
export function toTsv(workbook: Workbook, options: ToTsvOptions = {}): string {
  return selectSheets(workbook, options.sheet)
    .map((sheet) => sheetToTsv(sheet))
    .join('\r\n\r\n');
}

/** XML の特殊文字と不正な制御文字を処理する。 */
function escapeXml(text: string): string {
  return text
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/** A1 形式の 1 参照を R1C1 にする (基準セルからの相対/絶対を反映)。 */
function refToR1C1(ref: string, base: { row: number; col: number }): string {
  const m = /^(\$?)([A-Za-z]+)(\$?)([0-9]+)$/.exec(ref);
  if (!m) return ref;
  const colAbs = m[1] === '$';
  const rowAbs = m[3] === '$';
  const { col, row } = parseRef(`${m[2]}${m[4]}`);
  const c = colAbs ? `C${col + 1}` : col === base.col ? 'C' : `C[${col - base.col}]`;
  const r = rowAbs ? `R${row + 1}` : row === base.row ? 'R' : `R[${row - base.row}]`;
  return r + c;
}

/**
 * A1 形式の数式を R1C1 形式へ変換する (SpreadsheetML の ss:Formula 用)。
 * 文字列リテラルなどはトークナイザが識別するので、参照トークンだけを置換する。
 * トークナイズできない数式はそのまま (先頭 = のみ補う) 返す。
 */
function formulaToR1C1(formula: string, base: { row: number; col: number }): string {
  const body = formula.startsWith('=') ? formula.slice(1) : formula;
  let tokens;
  try {
    tokens = tokenize(body);
  } catch {
    return `=${body}`;
  }
  let out = '';
  let last = 0;
  for (const token of tokens) {
    if (token.type !== 'ref') continue;
    out += body.slice(last, token.pos);
    out += refToR1C1(token.value, base);
    last = token.pos + token.value.length;
  }
  out += body.slice(last);
  return `=${out}`;
}

/** ExcelValue を SpreadsheetML の Data の型と文字列にする。 */
function dataOf(value: ExcelValue): { type: string; text: string } | null {
  if (value === null) return null;
  if (value instanceof XlError) return { type: 'Error', text: value.code };
  if (typeof value === 'number') return { type: 'Number', text: numberToText(value) };
  if (typeof value === 'boolean') return { type: 'Boolean', text: value ? '1' : '0' };
  return { type: 'String', text: value };
}

/** 1 セル分の XML。値が無く数式も無ければ <Cell/>。 */
function cellXml(
  value: ExcelValue,
  formula: string | undefined,
  base: { row: number; col: number },
): string {
  const attrs: string[] = [];
  if (formula !== undefined) {
    attrs.push(`ss:Formula="${escapeXml(formulaToR1C1(formula, base))}"`);
  }
  const data = dataOf(value);
  const dataXml =
    data === null ? '' : `<Data ss:Type="${data.type}">${escapeXml(data.text)}</Data>`;
  if (attrs.length === 0 && dataXml === '') return '<Cell/>';
  const attrText = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
  return `<Cell${attrText}>${dataXml}</Cell>`;
}

/** シートを <Worksheet> にする。 */
function sheetToSpreadsheetML(sheet: Sheet): string[] {
  const lines: string[] = [`  <Worksheet ss:Name="${escapeXml(sheet.name)}">`, '    <Table>'];
  const range = usedRange(sheet);
  if (range) {
    for (let row = 0; row <= range.maxRow; row++) {
      // その行で最後に内容がある列 (空セルは <Cell/> で位置を保つ)
      let lastCol = -1;
      const cellAt: { value: ExcelValue; formula: string | undefined }[] = [];
      for (let col = 0; col <= range.maxCol; col++) {
        const ref = formatRef(col, row);
        const value = sheet.get(ref);
        const formula = sheet.getFormula(ref);
        cellAt.push({ value, formula });
        if (value !== null || formula !== undefined) lastCol = col;
      }
      if (lastCol < 0) {
        lines.push('      <Row/>');
        continue;
      }
      lines.push('      <Row>');
      for (let col = 0; col <= lastCol; col++) {
        const cell = cellAt[col] as { value: ExcelValue; formula: string | undefined };
        lines.push(`        ${cellXml(cell.value, cell.formula, { row, col })}`);
      }
      lines.push('      </Row>');
    }
  }
  lines.push('    </Table>', '  </Worksheet>');
  return lines;
}

/**
 * ワークブックを Excel 2003 XML (SpreadsheetML) にする。
 * 数値は Number、文字列は String、論理値は Boolean (1/0)、
 * エラーは Error、数式は ss:Formula (R1C1) として出力する。
 */
export function toSpreadsheetML(workbook: Workbook): string {
  const lines: string[] = [
    '<?xml version="1.0"?>',
    '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">',
  ];
  for (const sheetName of workbook.sheetNames()) {
    const sheet = workbook.getSheet(sheetName);
    if (sheet) lines.push(...sheetToSpreadsheetML(sheet));
  }
  lines.push('</Workbook>');
  return lines.join('\n');
}
