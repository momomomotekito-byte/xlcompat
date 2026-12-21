/**
 * CSV の読み書き。
 *
 * 読み込みは RFC 4180 に準拠する:
 *  - フィールドはダブルクォートで囲める ("a,b")
 *  - クォート内の "" は 1 個のダブルクォート
 *  - クォート内には改行 (CRLF / LF) を含められる
 *  - レコード区切りは CRLF / LF の両方
 *  - 先頭の BOM (U+FEFF) は除去する
 *
 * フィールドの解釈 (既定):
 *  - 空文字 → null
 *  - 数値に見えるもの → number (ただし先頭が 0 の数値文字列は文字列のまま)
 *  - TRUE / FALSE (大文字小文字を区別しない) → boolean
 *  - クォートされたフィールド → string
 *  - それ以外 → string (元の文字列をそのまま保持)
 */

import { Sheet, formatRef } from './sheet.ts';
import { parseErrorLiteral, toText } from './value.ts';
import type { ExcelValue } from './value.ts';

export interface ParseCsvOptions {
  /** フィールド区切り。既定は "," */
  delimiter?: string;
  /** 型推論を行うか。既定は true。false なら全フィールドを string で返す (空文字は '') */
  inferTypes?: boolean;
  /** 空フィールドの扱い。既定は 'null'。'empty' は ''、'zero' は 0 */
  emptyAs?: 'null' | 'empty' | 'zero';
  /** true なら #VALUE! などのエラーリテラルを XlError にする。既定は false */
  errorLiterals?: boolean;
}

export interface ToCsvOptions {
  /** フィールド区切り。既定は "," */
  delimiter?: string;
  /** レコード区切り。既定は "\r\n" (RFC 4180) */
  eol?: string;
}

const DEFAULT_DELIMITER = ',';

/** 数値として解釈できる文字列 (前後の空白を除いたもの)。 */
const NUMERIC_RE = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/** 先頭が 0 の数値文字列 ("00123" など) か。符号・小数部・指数部は無視する。 */
function hasLeadingZero(trimmed: string): boolean {
  const unsigned = trimmed.replace(/^[+-]/, '');
  const integerPart = unsigned.split(/[.eE]/, 1)[0] ?? '';
  return /^0\d/.test(integerPart);
}

/** 1 フィールド分の文字列を ExcelValue に変換する。 */
function parseField(
  raw: string,
  quoted: boolean,
  options: ParseCsvOptions,
): ExcelValue {
  const inferTypes = options.inferTypes ?? true;
  if (!inferTypes) return raw;

  if (raw === '') {
    switch (options.emptyAs) {
      case 'empty':
        return '';
      case 'zero':
        return 0;
      default:
        return null;
    }
  }

  // クォートされたフィールドは常に文字列として扱う ("123" は文字列)
  if (quoted) return raw;

  const trimmed = raw.trim();

  if (options.errorLiterals) {
    const err = parseErrorLiteral(trimmed);
    if (err) return err;
  }

  if (NUMERIC_RE.test(trimmed) && !hasLeadingZero(trimmed)) {
    const n = Number(trimmed);
    if (Number.isFinite(n)) return n;
  }
  const upper = trimmed.toUpperCase();
  if (upper === 'TRUE') return true;
  if (upper === 'FALSE') return false;
  return raw;
}

/**
 * CSV テキストを ExcelValue の 2 次元配列 (行優先) に変換する。
 * 行末の空行は無視する。
 */
export function parseCsv(text: string, options: ParseCsvOptions = {}): ExcelValue[][] {
  const delimiter =
    options.delimiter && options.delimiter.length > 0 ? options.delimiter : DEFAULT_DELIMITER;

  let input = text;
  if (input.charCodeAt(0) === 0xfeff) input = input.slice(1);

  interface RawField {
    text: string;
    quoted: boolean;
  }

  const records: RawField[][] = [];
  let row: RawField[] = [];
  let field = '';
  let fieldQuoted = false;
  let inQuotes = false;
  let recordStarted = false;

  const pushField = (): void => {
    row.push({ text: field, quoted: fieldQuoted });
    field = '';
    fieldQuoted = false;
  };
  const pushRow = (): void => {
    pushField();
    records.push(row);
    row = [];
    recordStarted = false;
  };

  let i = 0;
  while (i < input.length) {
    const ch = input[i] as string;

    if (inQuotes) {
      if (ch === '"') {
        if (input[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
      fieldQuoted = true;
      recordStarted = true;
      i++;
      continue;
    }
    if (input.startsWith(delimiter, i)) {
      pushField();
      recordStarted = true;
      i += delimiter.length;
      continue;
    }
    if (ch === '\r') {
      pushRow();
      i += input[i + 1] === '\n' ? 2 : 1;
      continue;
    }
    if (ch === '\n') {
      pushRow();
      i++;
      continue;
    }

    field += ch;
    recordStarted = true;
    i++;
  }

  // 末尾に改行が無い場合の最終レコード
  if (recordStarted) pushRow();

  // 行末の空行 (空フィールド 1 個だけの行) を除去
  while (records.length > 0) {
    const last = records[records.length - 1] as RawField[];
    if (last.length === 1 && last[0]?.text === '') records.pop();
    else break;
  }

  return records.map((r) => r.map((f) => parseField(f.text, f.quoted, options)));
}

/**
 * CSV テキストから Sheet を作る。セルは A1 起点で左上から順に配置する。
 */
export function sheetFromCsv(
  text: string,
  name = 'Sheet1',
  options: ParseCsvOptions = {},
): Sheet {
  const sheet = new Sheet(name);
  const rows = parseCsv(text, options);
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] as ExcelValue[];
    for (let c = 0; c < row.length; c++) {
      sheet.set(formatRef(c, r), row[c] as ExcelValue);
    }
  }
  return sheet;
}

/** CSV としてクォートが必要なフィールドか。 */
function needsQuoting(s: string, delimiter: string): boolean {
  return (
    s.includes(delimiter) ||
    s.includes('"') ||
    s.includes('\n') ||
    s.includes('\r')
  );
}

/**
 * ExcelValue の 2 次元配列を CSV テキストに変換する。
 *  - null → 空文字
 *  - boolean → TRUE / FALSE
 *  - エラー → コード文字列 (#DIV/0! など)
 *  - 区切り・ダブルクォート・改行を含むフィールドはクォートする
 */
export function toCsv(rows: ExcelValue[][], options: ToCsvOptions = {}): string {
  const delimiter =
    options.delimiter && options.delimiter.length > 0 ? options.delimiter : DEFAULT_DELIMITER;
  const eol = options.eol ?? '\r\n';

  return rows
    .map((row) =>
      row
        .map((v) => {
          const s = toText(v);
          return needsQuoting(s, delimiter) ? `"${s.replace(/"/g, '""')}"` : s;
        })
        .join(delimiter),
    )
    .join(eol);
}

/**
 * Sheet の指定範囲 (A1:B3 形式) を CSV 化する。
 */
export function sheetToCsv(
  sheet: Sheet,
  range: { from: string; to: string },
  options: ToCsvOptions = {},
): string {
  return toCsv(sheet.getRange(range.from, range.to), options);
}
