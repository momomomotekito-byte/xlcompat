/**
 * Excel のテーブル (ListObject) 定義。
 *
 * テーブルはシート上の矩形範囲を名前付きで表す。`ref` はヘッダー行・
 * データ行・集計行を含む全体の範囲 (例: "A1:C5")。
 */

import { formatRef, parseRef } from './sheet.ts';

export interface TableDefinition {
  /** テーブル名 (数式から参照する名前)。英数字と _ のみ、先頭は英字。 */
  name: string;
  /** 表示名。通常は name と同じ。 */
  displayName: string;
  /** 全体範囲 (例: "A1:C5")。 */
  ref: string;
  /** ヘッダー行数 (通常 1)。 */
  headerRowCount: number;
  /** 集計行数 (通常 0)。 */
  totalsRowCount: number;
  /** 列名 (左から順)。 */
  columns: string[];
  /** テーブルが置かれたシート名。 */
  sheet: string;
}

/** Excel のテーブル名として有効か (英字で始まり、英数字と _ のみ)。 */
export function isValidTableName(name: string): boolean {
  return /^[A-Za-z][A-Za-z0-9_]*$/.test(name);
}

function boundsOf(ref: string): {
  col0: number;
  row0: number;
  col1: number;
  row1: number;
} | undefined {
  const parts = ref.split(':');
  const first = parts[0];
  const second = parts[1] ?? first;
  if (!first || !second) return undefined;
  try {
    const a = parseRef(first);
    const b = parseRef(second);
    return {
      col0: Math.min(a.col, b.col),
      row0: Math.min(a.row, b.row),
      col1: Math.max(a.col, b.col),
      row1: Math.max(a.row, b.row),
    };
  } catch {
    return undefined;
  }
}

/** 先頭と末尾が対応する外側の [ ] なら 1 段剥がす。 */
function stripOuterBrackets(text: string): string {
  let s = text.trim();
  for (;;) {
    if (!s.startsWith('[') || !s.endsWith(']')) return s;
    let depth = 0;
    let wraps = true;
    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (ch === '[') depth++;
      else if (ch === ']') {
        depth--;
        if (depth === 0 && i < s.length - 1) {
          wraps = false;
          break;
        }
      }
    }
    if (!wraps) return s;
    s = s.slice(1, -1).trim();
  }
}

/** 括弧の外側にある区切り文字だけで分割する。 */
function splitTopLevel(text: string, separator: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let start = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (ch === '[') depth++;
    else if (ch === ']') depth = Math.max(0, depth - 1);
    else if (ch === separator && depth === 0) {
      out.push(text.slice(start, i));
      start = i + 1;
    }
  }
  out.push(text.slice(start));
  return out;
}

interface Selector {
  item?: string;
  columnFrom?: string;
  columnTo?: string;
  thisRow: boolean;
}

function parseSelector(raw: string): Selector {
  let text = raw.trim();
  let thisRow = false;
  if (text.startsWith('@')) {
    thisRow = true;
    text = text.slice(1);
  }

  let item: string | undefined;
  let columnFrom: string | undefined;
  let columnTo: string | undefined;

  for (const rawPart of splitTopLevel(text, ',')) {
    const part = stripOuterBrackets(rawPart);
    if (part === '') continue;

    if (part.startsWith('#')) {
      item = part.replace(/\s+/g, '').toUpperCase();
      continue;
    }

    const colon = splitTopLevel(part, ':');
    if (colon.length >= 2) {
      columnFrom = stripOuterBrackets(colon[0]!);
      columnTo = stripOuterBrackets(colon.slice(1).join(':'));
    } else {
      columnFrom = stripOuterBrackets(part);
    }
  }

  return { item, columnFrom, columnTo, thisRow };
}

function columnIndex(def: TableDefinition, name: string): number | undefined {
  const wanted = name.trim().toUpperCase();
  const index = def.columns.findIndex((column) => column.toUpperCase() === wanted);
  return index < 0 ? undefined : index;
}

/**
 * 構造化参照 (`Table1[Amount]` の `Amount` 部分) を、シート上の実際の
 * セル範囲へ解決する。未対応・不正な参照は undefined。
 */
export function resolveTableSelection(
  def: TableDefinition,
  selector: string,
): { from: string; to: string } | undefined {
  const bounds = boundsOf(def.ref);
  if (!bounds) return undefined;

  const sel = parseSelector(selector);
  // 現在行 (@) は評価時に数式セルの位置を知る必要があるため未対応。
  if (sel.thisRow) return undefined;

  const header = Math.max(0, def.headerRowCount);
  const totals = Math.max(0, def.totalsRowCount);
  const dataStart = bounds.row0 + header;
  const dataEnd = bounds.row1 - totals;

  let rowStart: number;
  let rowEnd: number;
  switch (sel.item) {
    case '#ALL':
      rowStart = bounds.row0;
      rowEnd = bounds.row1;
      break;
    case '#HEADERS':
      if (header === 0) return undefined;
      rowStart = bounds.row0;
      rowEnd = bounds.row0 + header - 1;
      break;
    case '#TOTALS':
      if (totals === 0) return undefined;
      rowStart = bounds.row1 - totals + 1;
      rowEnd = bounds.row1;
      break;
    case '#DATA':
    case undefined:
      rowStart = dataStart;
      rowEnd = dataEnd;
      break;
    default:
      // #This Row など。
      return undefined;
  }
  if (rowStart > rowEnd) return undefined;

  let colStart = bounds.col0;
  let colEnd = bounds.col1;
  if (sel.columnFrom !== undefined) {
    const from = columnIndex(def, sel.columnFrom);
    if (from === undefined) return undefined;
    const to = sel.columnTo === undefined ? from : columnIndex(def, sel.columnTo);
    if (to === undefined) return undefined;
    colStart = bounds.col0 + Math.min(from, to);
    colEnd = bounds.col0 + Math.max(from, to);
  }

  return {
    from: formatRef(colStart, rowStart),
    to: formatRef(colEnd, rowEnd),
  };
}
