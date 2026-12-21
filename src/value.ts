/**
 * Excel の値モデル。
 *
 * Excel のセル値は次のどれか:
 *  - number
 *  - string
 *  - boolean
 *  - error (#VALUE! など)
 *  - 空 (null)
 *
 * ここでは「配列 (range)」は ExcelValue[][] として別に扱う。
 */

export type ExcelErrorCode =
  | '#NULL!'
  | '#DIV/0!'
  | '#VALUE!'
  | '#REF!'
  | '#NAME?'
  | '#NUM!'
  | '#N/A'
  | '#SPILL!';

/** Excel のエラー値。コードだけを持つ不変オブジェクト。 */
export class XlError {
  readonly code: ExcelErrorCode;
  constructor(code: ExcelErrorCode) {
    this.code = code;
  }
  toString(): string {
    return this.code;
  }
}

export type ExcelValue = number | string | boolean | XlError | null;

export const ERR = {
  NULL: (): XlError => new XlError('#NULL!'),
  DIV0: (): XlError => new XlError('#DIV/0!'),
  VALUE: (): XlError => new XlError('#VALUE!'),
  REF: (): XlError => new XlError('#REF!'),
  NAME: (): XlError => new XlError('#NAME?'),
  NUM: (): XlError => new XlError('#NUM!'),
  NA: (): XlError => new XlError('#N/A'),
} as const;

export function isError(v: ExcelValue): v is XlError {
  return v instanceof XlError;
}

const ERROR_CODES: ReadonlySet<string> = new Set([
  '#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!',
]);

export function parseErrorLiteral(text: string): XlError | null {
  const up = text.toUpperCase();
  return ERROR_CODES.has(up) ? new XlError(up as ExcelErrorCode) : null;
}

/**
 * 数値への強制変換（Excel の暗黙変換）。
 * boolean は 1/0、空セルは 0、数値に見える文字列は数値、それ以外は #VALUE!。
 */
export function toNumber(v: ExcelValue): number | XlError {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v === null) return 0;
  if (v instanceof XlError) return v;
  const t = v.trim();
  if (t === '') return ERR.VALUE(); // 空文字列は数値ではない (空セル null は 0)
  // "50%" は演算で 0.5 として扱われる
  if (t.endsWith('%')) {
    const p = Number(t.slice(0, -1).trim());
    if (Number.isFinite(p)) return p / 100;
  }
  const n = Number(t);
  return Number.isFinite(n) ? n : ERR.VALUE();
}

/** 文字列への変換（Excel の表示規則に寄せる）。 */
export function toText(v: ExcelValue): string {
  if (v === null) return '';
  if (v instanceof XlError) return v.code;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return numberToText(v);
  return v;
}

/**
 * 数値 → テキスト（一般書式）。
 * Excel は最大 15 桁の有効数字で表示する。
 */
export function numberToText(n: number): string {
  if (!Number.isFinite(n)) return '#NUM!';
  if (Object.is(n, -0)) n = 0;
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  // 15 桁の有効数字に丸める
  const rounded = Number.parseFloat(n.toPrecision(15));
  const s = String(rounded);
  // 指数表記は Excel 風に大文字 E にする (例: 1.23E+20)
  return s.replace(/e([+-])(\d+)/i, (_m, sign: string, exp: string) => `E${sign}${exp}`);
}

/** 論理値への変換。 */
export function toBool(v: ExcelValue): boolean | XlError {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === null) return false;
  if (v instanceof XlError) return v;
  const up = v.trim().toUpperCase();
  if (up === 'TRUE') return true;
  if (up === 'FALSE') return false;
  return ERR.VALUE();
}
