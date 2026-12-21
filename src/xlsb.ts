/**
 * 最小限の .xlsb (Excel バイナリブック / BIFF12) リーダー。
 *
 * - ZIP 展開は既存の xlsx.ts の readZip を利用
 * - レコードは「ID (1-2 バイト) + 可変長データ長 + データ」の列
 * - workbook.bin の BrtBundleSh からシート名とリレーション ID を取得
 * - xl/_rels/workbook.bin.rels でシートの .bin を解決
 * - sharedStrings.bin の BrtSSTItem を共有文字列として読み込む
 * - シートは BrtRowHdr で行を切り替えながらセルレコードを読む
 *
 * 数式 (BrtFmla*) は結果値と rgce (数式トークン列) の両方を読み、
 * トークン列を AST -> 数式文字列へ復元して `formulas` マップと Sheet に登録する。
 * 復元に失敗した場合はトークン列の hex 表記を残す。
 *
 * 外部依存なし。
 */

import { readFileSync } from 'node:fs';
import { readZip } from './xlsx.ts';
import { Workbook } from './workbook.ts';
import { Sheet, formatRef } from './sheet.ts';
import { XlError } from './value.ts';
import type { ExcelErrorCode, ExcelValue } from './value.ts';
import { serializeFormula } from './serialize.ts';
import type { Node } from './parser.ts';
import { ERROR_CODES, FUNCTION_IDS, PTG } from './xls-ptg.ts';

// ---------------------------------------------------------------------------
// BIFF12 レコード
// ---------------------------------------------------------------------------

export interface BiffRecord {
  id: number;
  data: Buffer;
}

/**
 * レコード ID の読み取り方式。
 * - 'msb': 実際の MS-XLSB 仕様 (第 1 バイトの 0x80 が 2 バイト継続フラグ)
 * - 'low-bit': 下位ビットが 1 なら 2 バイト、ID はリトルエンディアン 16bit
 */
type IdEncoding = 'msb' | 'low-bit';

function readRecordId(buf: Buffer, pos: number, encoding: IdEncoding): [number, number] {
  const b0 = buf.readUInt8(pos);
  pos += 1;
  if (encoding === 'msb') {
    if ((b0 & 0x80) === 0) return [b0, pos];
    const b1 = buf.readUInt8(pos);
    return [((b0 & 0x7f) | (b1 << 7)) >>> 0, pos + 1];
  }
  if ((b0 & 0x01) === 0) return [b0, pos];
  const b1 = buf.readUInt8(pos);
  return [(b0 | (b1 << 8)) >>> 0, pos + 1];
}

/** 可変長データ長 (各バイトの MSB が継続フラグ、最大 4 バイト)。 */
function readRecordLength(buf: Buffer, pos: number): [number, number] {
  let len = 0;
  for (let i = 0; i < 4; i++) {
    const b = buf.readUInt8(pos);
    pos += 1;
    len |= (b & 0x7f) << (7 * i);
    if ((b & 0x80) === 0) return [len >>> 0, pos];
  }
  throw new Error('xlsb: invalid record length');
}

function parseRecords(buf: Buffer, encoding: IdEncoding): BiffRecord[] {
  const out: BiffRecord[] = [];
  let pos = 0;
  while (pos < buf.length) {
    const start = pos;
    let id = -1;
    try {
      const [recordId, afterId] = readRecordId(buf, start, encoding);
      id = recordId;
      const [len, afterLen] = readRecordLength(buf, afterId);
      const end = afterLen + len;
      if (end > buf.length) {
        throw new Error(
          `declared data length ${len} exceeds remaining ${buf.length - afterLen} bytes`,
        );
      }
      out.push({ id, data: buf.subarray(afterLen, end) });
      pos = end;
    } catch (error) {
      // 壊れたレコードを黙って読み飛ばすと後段が空データとして扱ってしまうため、
      // どのレコード (offset / ID / 方式) で失敗したかを添えて投げ直す。
      const idText = id >= 0 ? `0x${id.toString(16)}` : 'unknown';
      const reason = error instanceof Error ? error.message : String(error);
      throw new Error(
        `xlsb: invalid record at offset ${start} (encoding=${encoding}, id=${idText}): ${reason}`,
        { cause: error },
      );
    }
  }
  return out;
}

/**
 * 先頭レコードの ID を手掛かりに、実ファイル (MSB) か
 * 下位ビット方式のストリームかを自動判別してレコード列を返す。
 */
function decodeRecords(buf: Buffer, expectedFirstId: number): BiffRecord[] {
  // 実ファイルは MSB 方式だが、一部の生成系は下位ビット方式で書くため、
  // 先頭レコード ID が期待値と一致する方式を採用する。
  let primary: BiffRecord[] = [];
  let primaryError: unknown;
  try {
    primary = parseRecords(buf, 'msb');
  } catch (error) {
    // MSB 方式で壊れていても下位ビット方式なら読める可能性があるので、
    // ここでは握りつぶさず記録だけしてフォールバックを試す。
    primaryError = error;
    primary = [];
  }
  if (primary.length > 0 && primary[0]!.id === expectedFirstId) return primary;

  let altError: unknown;
  try {
    const alt = parseRecords(buf, 'low-bit');
    if (alt.length > 0 && alt[0]!.id === expectedFirstId) return alt;
  } catch (error) {
    altError = error;
  }

  // どちらの方式でも先頭レコードすら読めなかった場合は想定外の破損。
  // 空のワークブックとして扱わず、文脈付きで投げる。
  if (primary.length === 0 && primaryError !== undefined) {
    const msbReason =
      primaryError instanceof Error ? primaryError.message : String(primaryError);
    const altReason =
      altError !== undefined
        ? altError instanceof Error
          ? altError.message
          : String(altError)
        : 'parsed but first record ID did not match';
    throw new Error(
      `xlsb: failed to decode records (expected first record ID 0x${expectedFirstId.toString(16)}): ` +
        `msb: ${msbReason}; low-bit: ${altReason}`,
      { cause: altError ?? primaryError },
    );
  }
  return primary;
}

// 先頭レコード ID
const BRT_BEGIN_SHEET = 0x0081;
const BRT_BEGIN_BOOK = 0x0083;
const BRT_BEGIN_SST = 0x009f;

// セルのレコード ID
const BRT_ROW_HDR = 0x0000;
const BRT_CELL_BLANK = 0x0001;
const BRT_CELL_RK = 0x0002;
const BRT_CELL_ERROR = 0x0003;
const BRT_CELL_BOOL = 0x0004;
const BRT_CELL_REAL = 0x0005;
const BRT_CELL_ST = 0x0006;
const BRT_CELL_ISST = 0x0007;
const BRT_FMLA_STRING = 0x0008;
const BRT_FMLA_NUM = 0x0009;
const BRT_FMLA_BOOL = 0x000a;
const BRT_FMLA_ERROR = 0x000b;

// ワークブック / 共有文字列
const BRT_SST_ITEM = 0x0013;
const BRT_BUNDLE_SH = 0x009c;
const BRT_WB_PROP = 0x0099;

// ---------------------------------------------------------------------------
// 文字列 (UTF-16LE)
// ---------------------------------------------------------------------------

/** XLWideString: 4 バイト文字数 + UTF-16LE。0xFFFFFFFF は null。 */
function readWideString(buf: Buffer, pos: number): [string, number] {
  const cch = buf.readUInt32LE(pos);
  pos += 4;
  if (cch === 0xffffffff) return ['', pos];
  const end = pos + cch * 2;
  return [buf.toString('utf16le', pos, end), end];
}

/** RichStr: 1 バイトフラグ + XLWideString (+ 書式ラン / 音声データ)。 */
function readRichStr(buf: Buffer, pos: number): [string, number] {
  buf.readUInt8(pos); // flags (fRichStr / fExtStr) は文字列本体には不要
  return readWideString(buf, pos + 1);
}

// ---------------------------------------------------------------------------
// RkNumber / BErr
// ---------------------------------------------------------------------------

/** RkNumber (32bit) を数値に変換する。 */
function readRkNumber(rk: number): number {
  let value: number;
  if ((rk & 0x02) !== 0) {
    // 30bit 符号付き整数
    value = rk >> 2;
  } else {
    // double の上位 32 ビット
    const b = Buffer.alloc(8);
    b.writeUInt32LE((rk & 0xfffffffc) >>> 0, 4);
    value = b.readDoubleLE(0);
  }
  if ((rk & 0x01) !== 0) value /= 100;
  return value;
}

/** BErr (1 バイト) を Excel のエラー値に変換する。 */
function readBErr(code: number): XlError {
  const map: Record<number, ExcelErrorCode> = {
    0x00: '#NULL!',
    0x07: '#DIV/0!',
    0x0f: '#VALUE!',
    0x17: '#REF!',
    0x1d: '#NAME?',
    0x24: '#NUM!',
    0x2a: '#N/A',
  };
  return new XlError(map[code] ?? '#VALUE!');
}

// ---------------------------------------------------------------------------
// 共有文字列
// ---------------------------------------------------------------------------

function parseSharedStrings(bin: Buffer | undefined): string[] {
  const out: string[] = [];
  if (!bin) return out;
  for (const rec of decodeRecords(bin, BRT_BEGIN_SST)) {
    if (rec.id !== BRT_SST_ITEM) continue;
    const [text] = readRichStr(rec.data, 0);
    out.push(text);
  }
  return out;
}

// ---------------------------------------------------------------------------
// ワークブック
// ---------------------------------------------------------------------------

export interface XlsbSheetMeta {
  name: string;
  relId: string;
  sheetId: number;
}

function parseWorkbookBin(bin: Buffer | undefined, workbook: Workbook): XlsbSheetMeta[] {
  const sheets: XlsbSheetMeta[] = [];
  if (!bin) return sheets;
  for (const rec of decodeRecords(bin, BRT_BEGIN_BOOK)) {
    if (rec.id === BRT_WB_PROP) {
      // dwFlags の最下位ビットが 1904 日付システム
      const flags = rec.data.readUInt32LE(0);
      workbook.date1904 = (flags & 0x01) !== 0;
    } else if (rec.id === BRT_BUNDLE_SH) {
      const d = rec.data;
      // hsState (4) + iTabID (4) + strRelID + strName
      const sheetId = d.readUInt32LE(8);
      const [relId, afterRel] = readWideString(d, 8);
      const [name] = readWideString(d, afterRel);
      sheets.push({ name, relId, sheetId });
    }
  }
  return sheets;
}

/** workbook.bin.rels (XML) から rId → ターゲットの対応を読む。 */
function parseRels(xml: Buffer | undefined): Map<string, string> {
  const out = new Map<string, string>();
  if (!xml) return out;
  const text = xml.toString('utf8');
  const re = /<Relationship\b([^>]*)\/?>/g;
  for (let m = re.exec(text); m !== null; m = re.exec(text)) {
    const attrs = m[1] ?? '';
    const id = /\bId="([^"]*)"/.exec(attrs)?.[1];
    const target = /\bTarget="([^"]*)"/.exec(attrs)?.[1];
    if (id !== undefined && target !== undefined) out.set(id, target);
  }
  return out;
}

/** リレーションのターゲットを ZIP 内のパスに正規化する。 */
function resolveTarget(target: string, base: string): string {
  const raw = target.startsWith('/') ? target.slice(1) : `${base}/${target}`;
  const parts: string[] = [];
  for (const seg of raw.split('/')) {
    if (seg === '' || seg === '.') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

// ---------------------------------------------------------------------------
// 数式トークン列 (rgce) のデコード
//
// XLSB の Ptg は BIFF8 と概ね同じだが、セル参照の座標が
//   行 4 バイト + 列 2 バイト (0 始まり、フラグは行 bit31 / 列 bit14)
// になる点が異なる。xls-ptg.ts の decodePtgs は BIFF8 (2+2, 1 始まり) 前提なので、
// ここでは XLSB 用のデコーダをローカルに持つ。
// ---------------------------------------------------------------------------

const ERROR_NAMES: Record<number, string> = Object.fromEntries(
  Object.entries(ERROR_CODES).map(([name, code]) => [code, name]),
);

const FUNC_BY_ID: Record<number, string> = Object.fromEntries(
  Object.entries(FUNCTION_IDS).map(([name, id]) => [id, name]),
);

const BINARY_BY_PTG: Record<number, string> = {
  [PTG.tAdd]: '+',
  [PTG.tSub]: '-',
  [PTG.tMul]: '*',
  [PTG.tDiv]: '/',
  [PTG.tPower]: '^',
  [PTG.tConcat]: '&',
  [PTG.tLT]: '<',
  [PTG.tLE]: '<=',
  [PTG.tEQ]: '=',
  [PTG.tGE]: '>=',
  [PTG.tGT]: '>',
  [PTG.tNE]: '<>',
};

const PTG_ATTR = 0x19;
const PTG_MISS_ARG = 0x16;
const ROW_REL_FLAG = 0x80000000;
const ROW_INDEX_MASK = 0x3fffffff;
const COL_REL_FLAG = 0x4000;
const COL_INDEX_MASK = 0x3fff;

/** 0 始まり座標 + 相対フラグを "A1" / "$A$1" 形式にする。 */
function formatLoc(col: number, row: number, colRel: boolean, rowRel: boolean): string {
  const m = /^([A-Z]+)([0-9]+)$/.exec(formatRef(col, row));
  if (!m) return formatRef(col, row);
  return `${colRel ? '' : '$'}${m[1]}${rowRel ? '' : '$'}${m[2]}`;
}

interface XlsbLoc {
  row: number;
  col: number;
  rowRel: boolean;
  colRel: boolean;
}

function readLoc(buf: Buffer, pos: number): [XlsbLoc, number] {
  const rowRaw = buf.readUInt32LE(pos);
  const colRaw = buf.readUInt16LE(pos + 4);
  return [
    {
      row: rowRaw & ROW_INDEX_MASK,
      col: colRaw & COL_INDEX_MASK,
      rowRel: (rowRaw & ROW_REL_FLAG) !== 0,
      colRel: (colRaw & COL_REL_FLAG) !== 0,
    },
    pos + 6,
  ];
}

interface PtgCursor {
  buf: Buffer;
  pos: number;
}

/** rgce を AST に戻す。BIFF 系の rgce は前置記法なので再帰下降で読む。 */
function decodeXlsbPtgs(rgce: Buffer): Node {
  const c: PtgCursor = { buf: rgce, pos: 0 };
  const node = decodeXlsbPtg(c);
  return node;
}

/** tAttr (0x19) を読み飛ばす。選択肢付きならジャンプ表も進める。 */
function skipAttr(c: PtgCursor): void {
  if (c.pos + 4 > c.buf.length) throw new Error('xlsb: truncated tAttr');
  const flags = c.buf.readUInt16LE(c.pos);
  const data = c.buf.readUInt16LE(c.pos + 2);
  c.pos += 4;
  if ((flags & 0x04) !== 0) {
    // tAttrChoose: 選択肢数 + 1 個の 2 バイトジャンプ表
    const tableBytes = (data + 1) * 2;
    if (c.pos + tableBytes > c.buf.length) throw new Error('xlsb: truncated tAttrChoose');
    c.pos += tableBytes;
  }
}

function decodeXlsbPtg(c: PtgCursor): Node {
  // tAttr は値を作らないので、値トークンに当たるまで読み飛ばす。
  let id = c.buf.readUInt8(c.pos);
  c.pos += 1;
  while (id === PTG_ATTR) {
    c.pos -= 1;
    skipAttr(c);
    if (c.pos >= c.buf.length) throw new Error('xlsb: dangling tAttr');
    id = c.buf.readUInt8(c.pos);
    c.pos += 1;
  }

  const need = (n: number): void => {
    if (c.pos + n > c.buf.length) throw new Error('xlsb: truncated formula token');
  };

  switch (id) {
    case PTG.tNum: {
      need(8);
      const value = c.buf.readDoubleLE(c.pos);
      c.pos += 8;
      return { kind: 'number', value };
    }
    case PTG.tStr: {
      need(2);
      const cch = c.buf.readUInt8(c.pos);
      const flags = c.buf.readUInt8(c.pos + 1);
      c.pos += 2;
      const highByte = (flags & 0x01) !== 0;
      const byteLen = cch * (highByte ? 2 : 1);
      need(byteLen);
      const value = c.buf.subarray(c.pos, c.pos + byteLen).toString(highByte ? 'utf16le' : 'latin1');
      c.pos += byteLen;
      return { kind: 'string', value };
    }
    case PTG.tBool: {
      need(1);
      const value = c.buf.readUInt8(c.pos) !== 0;
      c.pos += 1;
      return { kind: 'boolean', value };
    }
    case PTG.tErr: {
      need(1);
      const code = c.buf.readUInt8(c.pos);
      c.pos += 1;
      return { kind: 'error', code: ERROR_NAMES[code] ?? '#VALUE!' };
    }
    case PTG.tRef:
    case PTG.tRefV: {
      need(6);
      const [loc, next] = readLoc(c.buf, c.pos);
      c.pos = next;
      return { kind: 'ref', ref: formatLoc(loc.col, loc.row, loc.colRel, loc.rowRel) };
    }
    case PTG.tArea:
    case PTG.tAreaV: {
      need(12);
      const rowFirstRaw = c.buf.readUInt32LE(c.pos);
      const rowLastRaw = c.buf.readUInt32LE(c.pos + 4);
      const colFirstRaw = c.buf.readUInt16LE(c.pos + 8);
      const colLastRaw = c.buf.readUInt16LE(c.pos + 10);
      c.pos += 12;
      return {
        kind: 'range',
        from: formatLoc(
          colFirstRaw & COL_INDEX_MASK,
          rowFirstRaw & ROW_INDEX_MASK,
          (colFirstRaw & COL_REL_FLAG) !== 0,
          (rowFirstRaw & ROW_REL_FLAG) !== 0,
        ),
        to: formatLoc(
          colLastRaw & COL_INDEX_MASK,
          rowLastRaw & ROW_INDEX_MASK,
          (colLastRaw & COL_REL_FLAG) !== 0,
          (rowLastRaw & ROW_REL_FLAG) !== 0,
        ),
      };
    }
    case PTG.tFuncVar:
    case PTG.tFuncVarV: {
      need(3);
      const argc = c.buf.readUInt8(c.pos);
      const fnId = c.buf.readUInt16LE(c.pos + 1);
      c.pos += 3;
      const args: Node[] = [];
      for (let i = 0; i < argc; i++) args.push(decodeXlsbPtg(c));
      return { kind: 'func', name: FUNC_BY_ID[fnId] ?? `FN_${fnId}`, args };
    }
    case PTG.tParen:
      return decodeXlsbPtg(c);
    case PTG.tPercent:
      return { kind: 'percent', expr: decodeXlsbPtg(c) };
    case PTG.tUplus:
      return { kind: 'unary', op: '+', expr: decodeXlsbPtg(c) };
    case PTG.tUminus:
      return { kind: 'unary', op: '-', expr: decodeXlsbPtg(c) };
    case PTG_MISS_ARG:
      return { kind: 'missing' };
    default: {
      const op = BINARY_BY_PTG[id];
      if (op === undefined) throw new Error(`xlsb: unsupported Ptg 0x${id.toString(16)}`);
      const left = decodeXlsbPtg(c);
      const right = decodeXlsbPtg(c);
      return { kind: 'binary', op, left, right };
    }
  }
}

// ---------------------------------------------------------------------------
// ワークシート
// ---------------------------------------------------------------------------

type FormulaRecordKind = 'string' | 'num' | 'bool' | 'error';

/**
 * BrtFmla* レコードを読む。セル値を書き込み、rgce があれば数式文字列へ復元する。
 * レイアウト (本プロジェクトのセルレコード規約):
 *   列 (4) + スタイル (4) + 結果値 + grbit (2) + cce (4) + rgce
 */
function parseFormulaRecord(
  d: Buffer,
  kind: FormulaRecordKind,
  row: number,
  sheet: Sheet,
  formulas: Map<string, string>,
): void {
  if (d.length < 8) return;
  const col = d.readUInt32LE(0);
  const ref = formatRef(col, row);

  let value: ExcelValue;
  let after: number;
  if (kind === 'string') {
    const [text, end] = readWideString(d, 8);
    value = text;
    after = end;
  } else if (kind === 'num') {
    if (d.length < 16) return;
    value = d.readDoubleLE(8);
    after = 16;
  } else if (kind === 'bool') {
    if (d.length < 9) return;
    value = d.readUInt8(8) !== 0;
    after = 9;
  } else {
    if (d.length < 9) return;
    value = readBErr(d.readUInt8(8));
    after = 9;
  }

  sheet.set(ref, value);

  if (after + 6 > d.length) return;
  const cce = d.readUInt32LE(after + 2);
  const start = after + 6;
  if (cce === 0 || start + cce > d.length) return;
  const tokens = d.subarray(start, start + cce);

  let text: string;
  try {
    text = '=' + serializeFormula(decodeXlsbPtgs(tokens));
  } catch {
    // 復元できないトークンは hex のまま残す (情報を失わない)
    text = tokens.toString('hex').toUpperCase();
  }
  formulas.set(ref, text);
  sheet.setFormula(ref, text);
}

function parseWorksheet(
  bin: Buffer,
  sheet: Sheet,
  sharedStrings: string[],
  formulas: Map<string, string>,
): void {
  let row = 0;
  for (const rec of decodeRecords(bin, BRT_BEGIN_SHEET)) {
    const d = rec.data;
    try {
      switch (rec.id) {
        case BRT_ROW_HDR:
          row = d.readUInt32LE(0);
          break;
        case BRT_CELL_BLANK:
          break;
        case BRT_CELL_RK: {
          const col = d.readUInt32LE(0);
          sheet.set(formatRef(col, row), readRkNumber(d.readInt32LE(8)));
          break;
        }
        case BRT_CELL_ERROR: {
          const col = d.readUInt32LE(0);
          sheet.set(formatRef(col, row), readBErr(d.readUInt8(8)));
          break;
        }
        case BRT_CELL_BOOL: {
          const col = d.readUInt32LE(0);
          sheet.set(formatRef(col, row), d.readUInt8(8) !== 0);
          break;
        }
        case BRT_CELL_REAL: {
          const col = d.readUInt32LE(0);
          sheet.set(formatRef(col, row), d.readDoubleLE(8));
          break;
        }
        case BRT_CELL_ST: {
          const col = d.readUInt32LE(0);
          const [text] = readWideString(d, 8);
          sheet.set(formatRef(col, row), text);
          break;
        }
        case BRT_CELL_ISST: {
          const col = d.readUInt32LE(0);
          const idx = d.readUInt32LE(8);
          const value: ExcelValue = sharedStrings[idx] ?? null;
          sheet.set(formatRef(col, row), value);
          break;
        }
        case BRT_FMLA_STRING:
          parseFormulaRecord(d, 'string', row, sheet, formulas);
          break;
        case BRT_FMLA_NUM:
          parseFormulaRecord(d, 'num', row, sheet, formulas);
          break;
        case BRT_FMLA_BOOL:
          parseFormulaRecord(d, 'bool', row, sheet, formulas);
          break;
        case BRT_FMLA_ERROR:
          parseFormulaRecord(d, 'error', row, sheet, formulas);
          break;
        default:
          break;
      }
    } catch {
      // 個々のセルレコードが壊れていても他のセルは読めるようにする
    }
  }
}

// ---------------------------------------------------------------------------
// 公開 API
// ---------------------------------------------------------------------------

export interface XlsbWorkbook {
  workbook: Workbook;
  sheet: Sheet;
  formulas: Map<string, string>;
}

export function readXlsb(path: string): XlsbWorkbook {
  return readXlsbBuffer(readFileSync(path));
}

export function readXlsbBuffer(buf: Buffer): XlsbWorkbook {
  const zip = readZip(buf);
  const sharedStrings = parseSharedStrings(zip.get('xl/sharedStrings.bin'));

  const workbook = new Workbook();
  const metas = parseWorkbookBin(zip.get('xl/workbook.bin'), workbook);
  const rels = parseRels(zip.get('xl/_rels/workbook.bin.rels'));
  const formulas = new Map<string, string>();

  let first: Sheet | undefined;
  for (const meta of metas) {
    const sheet = new Sheet(meta.name);
    const target =
      rels.get(meta.relId) ?? `worksheets/sheet${meta.sheetId}.bin`;
    const bin = zip.get(resolveTarget(target, 'xl'));
    if (bin) parseWorksheet(bin, sheet, sharedStrings, formulas);
    workbook.addExistingSheet(sheet);
    if (first === undefined) first = sheet;
  }
  if (first === undefined) first = workbook.addSheet('Sheet1');

  return { workbook, sheet: first, formulas };
}
