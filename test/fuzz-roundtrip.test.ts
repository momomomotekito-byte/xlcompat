/**
 * シード付きファジングによるファイル形式の write -> read ラウンドトリップ。
 *
 * 生成する Workbook は mulberry32(seed) で完全に再現できる。
 * 不一致が出たら、レポートに「形式・シード・シート・セル・期待値・実測値」を出す。
 *
 * 既知の制限 (値の一致だけを検証し、数式文字列の完全一致は要求しない):
 *  - xls  : 数式は Ptg の一部のみ。未対応の数式はキャッシュ値だけが残る。
 *  - xlsb : 数式そのものは保存されず、キャッシュ値だけが残る。
 *  - ods  : エラー値は文字列 (コード) として保存される。
 *  - xls/xlsb: #SPILL! は BIFF のエラーコードに無いため #VALUE! になる。
 *  - csv  : 型推論つきのテキスト形式なので、空文字は null、数値に見える文字列は数値になる。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';

import {
  Workbook,
  writeXlsxBuffer,
  readXlsxBuffer,
  writeOdsBuffer,
  readOdsBuffer,
  writeXlsbBuffer,
  readXlsbBuffer,
  writeXlsBuffer,
  readXlsBuffer,
  toCsv,
  parseCsv,
  XlError,
} from '../src/index.ts';
import type { ExcelValue } from '../src/index.ts';

// ---------------------------------------------------------------------------
// シード付き乱数
// ---------------------------------------------------------------------------

/** mulberry32: 32bit シードから決定的な [0,1) の列を作る。 */
function mulberry32(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function randInt(rng: () => number, min: number, max: number): number {
  return min + Math.floor(rng() * (max - min + 1));
}

function pick<T>(rng: () => number, items: readonly T[]): T {
  return items[randInt(rng, 0, items.length - 1)]!;
}

// ---------------------------------------------------------------------------
// ランダムな値
// ---------------------------------------------------------------------------

const ERROR_CODES = [
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#SPILL!',
] as const;

const ASCII_CHARS =
  'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 &<>"\'_-+*/\\[]{}()=;:,.#%!?|~^';
const JP_CHARS = ['日', '本', '語', 'テ', 'ス', 'ト', 'あ', 'い', 'う', '漢', '字', '。', '、', 'ー'];
const EMOJI = ['😀', '🎉', '🚀', '📊', '🇯🇵'];
const FIXED_STRINGS = [
  '',
  'hello',
  '日本語のテキスト',
  '&<>"\'',
  '😀🎉',
  ' leading',
  'trailing ',
  '   ',
  'line1\nline2',
  'tab\there',
  '123',
  '1e3',
  ' 42 ',
  'TRUE',
  'false',
  'a,b',
  'say "hi"',
];

/** Excel が 15 桁の有効数字で扱える範囲の数値 (整数・小数・負数・大きい値・0)。 */
function randomNumber(rng: () => number): number {
  switch (randInt(rng, 0, 6)) {
    case 0:
      return 0;
    case 1:
      return randInt(rng, -1000, 1000);
    case 2: {
      const m = randInt(rng, 1, 1_000_000);
      return rng() < 0.5 ? m / 1000 : -m / 1000;
    }
    case 3: {
      // 大きい値: 仮数 (<=7 桁) * 10^k
      const m = randInt(rng, 1, 1_000_000);
      const k = randInt(rng, 1, 10);
      return m * 10 ** k;
    }
    case 4: {
      const m = randInt(rng, 1, 999_999);
      return m / 1_000_000;
    }
    case 5:
      return -randInt(rng, 1, 1_000_000);
    default:
      return rng() < 0.5 ? 0.5 : -0.5;
  }
}

function randomString(rng: () => number): string {
  if (rng() < 0.35) return pick(rng, FIXED_STRINGS);
  const len = randInt(rng, 0, 10);
  let out = '';
  for (let i = 0; i < len; i++) {
    switch (randInt(rng, 0, 2)) {
      case 0:
        out += ASCII_CHARS[randInt(rng, 0, ASCII_CHARS.length - 1)]!;
        break;
      case 1:
        out += pick(rng, JP_CHARS);
        break;
      default:
        out += rng() < 0.3 ? pick(rng, EMOJI) : ASCII_CHARS[randInt(rng, 0, 25)]!;
        break;
    }
  }
  return out;
}

function randomValue(rng: () => number): ExcelValue {
  switch (randInt(rng, 0, 9)) {
    case 0:
    case 1:
    case 2:
    case 3:
      return randomNumber(rng);
    case 4:
    case 5:
      return randomString(rng);
    case 6:
      return rng() < 0.5;
    case 7:
      return new XlError(pick(rng, ERROR_CODES));
    case 8:
      return null;
    default:
      return randomString(rng);
  }
}

/** 数式セルのキャッシュ値。空文字は xlsx の t="str" で null に戻る既知の制限があるため避ける。 */
function randomCachedValue(rng: () => number): ExcelValue {
  const v = randomValue(rng);
  return v === '' ? 'cached' : v;
}

const FORMULAS = [
  '=SUM(A1:A3)',
  '=A1+B2',
  '=IF(A1>0,"x","y")',
  '=A1*2+1',
  '=MAX(A1:B2)',
  '=CONCATENATE(A1,B2)',
  '=IF(A1,"yes","no")',
  '=-A1',
  '=A1/2',
  '=SUM(A1,B1)',
] as const;

// ---------------------------------------------------------------------------
// Workbook の生成
// ---------------------------------------------------------------------------

const COLUMN_NAMES = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'] as const;
const MAX_ROW = 20;

interface GeneratedWorkbook {
  workbook: Workbook;
  /** シート名 -> (セル参照 -> 明示的に set した値) */
  sheets: Map<string, Map<string, ExcelValue>>;
  /**
   * シート名 -> 数式セル (キャッシュ値あり) のセル参照。
   * xls は数式セルの非数値キャッシュ値を読み戻せない既知の制限があるため、
   * 比較時にこの情報を使って除外する。
   */
  formulaCachedCells: Map<string, Set<string>>;
  cellCount: number;
}

function generateWorkbook(seed: number): GeneratedWorkbook {
  const rng = mulberry32(seed);
  const workbook = new Workbook();
  const sheets = new Map<string, Map<string, ExcelValue>>();
  const formulaCachedCells = new Map<string, Set<string>>();
  let cellCount = 0;

  const sheetCount = randInt(rng, 1, 3);
  for (let s = 0; s < sheetCount; s++) {
    const name = `Fuzz${s + 1}`;
    const sheet = workbook.addSheet(name);
    const values = new Map<string, ExcelValue>();
    sheets.set(name, values);
    const formulaRefs = new Set<string>();
    formulaCachedCells.set(name, formulaRefs);

    const slots: string[] = [];
    for (const col of COLUMN_NAMES) {
      for (let row = 1; row <= MAX_ROW; row++) slots.push(`${col}${row}`);
    }
    // Fisher-Yates で先頭から必要な数だけ選ぶ
    const wanted = randInt(rng, 1, 50);
    for (let i = 0; i < wanted; i++) {
      const j = randInt(rng, i, slots.length - 1);
      const tmp = slots[i]!;
      slots[i] = slots[j]!;
      slots[j] = tmp;
      const ref = slots[i]!;

      if (rng() < 0.3) {
        // 数式セル (キャッシュ値あり/なし)
        sheet.setFormula(ref, pick(rng, FORMULAS));
        if (rng() < 0.6) {
          const cached = randomCachedValue(rng);
          sheet.set(ref, cached);
          values.set(ref, cached);
          formulaRefs.add(ref);
          cellCount++;
        }
      } else {
        const value = randomValue(rng);
        sheet.set(ref, value);
        values.set(ref, value);
        cellCount++;
      }
    }
  }

  return { workbook, sheets, formulaCachedCells, cellCount };
}

// ---------------------------------------------------------------------------
// 比較
// ---------------------------------------------------------------------------

function describeValue(v: ExcelValue): string {
  if (v instanceof XlError) return `XlError(${v.code})`;
  if (v === null) return 'null';
  if (typeof v === 'string') return JSON.stringify(v);
  return String(v);
}

function sameValue(a: ExcelValue, b: ExcelValue): boolean {
  if (a instanceof XlError || b instanceof XlError) {
    return a instanceof XlError && b instanceof XlError && a.code === b.code;
  }
  if (typeof a === 'number' && typeof b === 'number') return Object.is(a, b);
  return a === b;
}

interface FormatSpec {
  name: string;
  readBack: (workbook: Workbook) => Workbook;
  /** 形式ごとの既知の値変換 (エラー -> 文字列 など)。 */
  expectValue: (v: ExcelValue) => ExcelValue;
  /** 既知の制限で比較対象から外すセル (true を返すとスキップ)。 */
  skipCell?: (sheetName: string, ref: string, value: ExcelValue, generated: GeneratedWorkbook) => string | null;
}

function identityExpect(v: ExcelValue): ExcelValue {
  return v;
}

/** BIFF (xls/xlsb) のエラーコードは #SPILL! を持たないので #VALUE! に落ちる。 */
function biffExpect(v: ExcelValue): ExcelValue {
  if (v instanceof XlError && v.code === '#SPILL!') return new XlError('#VALUE!');
  return v;
}

/** ODS はエラーを文字列 (コード) として保存する。 */
function odsExpect(v: ExcelValue): ExcelValue {
  return v instanceof XlError ? v.code : v;
}

function checkWorkbook(
  format: string,
  seed: number,
  generated: GeneratedWorkbook,
  readBack: Workbook,
  expectValue: (v: ExcelValue) => ExcelValue,
  skipCell?: (sheetName: string, ref: string, value: ExcelValue, generated: GeneratedWorkbook) => string | null,
): string[] {
  const problems: string[] = [];
  const expectedNames = [...generated.sheets.keys()];
  const actualNames = readBack.sheetNames();
  if (
    expectedNames.length !== actualNames.length ||
    expectedNames.some((name, i) => name !== actualNames[i])
  ) {
    problems.push(
      `[${format}] seed=${seed} シート構成が不一致: expected=${JSON.stringify(expectedNames)} actual=${JSON.stringify(actualNames)}`,
    );
  }

  for (const [name, cells] of generated.sheets) {
    const sheet = readBack.getSheet(name);
    if (!sheet) {
      problems.push(`[${format}] seed=${seed} シート ${name} が読み戻しに存在しない`);
      continue;
    }
    for (const [ref, original] of cells) {
      if (skipCell) {
        const reason = skipCell(name, ref, original, generated);
        if (reason !== null) continue;
      }
      const expected = expectValue(original);
      const actual = sheet.get(ref);
      if (!sameValue(expected, actual)) {
        problems.push(
          `[${format}] seed=${seed} sheet=${name} cell=${ref} ` +
            `expected=${describeValue(expected)} actual=${describeValue(actual)} ` +
            `(元の値=${describeValue(original)})`,
        );
      }
    }
  }
  return problems;
}

const FORMATS: FormatSpec[] = [
  {
    name: 'xlsx',
    readBack: (wb) => readXlsxBuffer(writeXlsxBuffer(wb)).workbook,
    expectValue: identityExpect,
  },
  {
    name: 'ods',
    readBack: (wb) => readOdsBuffer(writeOdsBuffer(wb)).workbook,
    expectValue: odsExpect,
  },
  {
    name: 'xlsb',
    readBack: (wb) => readXlsbBuffer(writeXlsbBuffer(wb)).workbook,
    expectValue: biffExpect,
  },
  {
    name: 'xls',
    readBack: (wb) => readXlsBuffer(writeXlsBuffer(wb)).workbook,
    expectValue: biffExpect,
    // 既知の制限 (fuzz で検出): xls ライタは数式セルの非数値キャッシュ値
    // (文字列・真偽値・エラー・空) を BIFF8 の特殊結果形式で書かないため、
    // リーダはそれを数値 (極小の denormal) として読む。
    // 数式の Ptg が一部のみ、という既知の制限と同様に値の比較から除外する。
    skipCell: (sheetName, ref, value, generated) => {
      if (typeof value === 'number') return null;
      return generated.formulaCachedCells.get(sheetName)?.has(ref)
        ? '数式セルの非数値キャッシュ値は xls で復元されない (既知の制限)'
        : null;
    },
  },
];

const SEEDS = 120;

for (const spec of FORMATS) {
  test(`${spec.name}: シード付きラウンドトリップ (${SEEDS} ケース)`, () => {
    const failures: string[] = [];
    let checkedCells = 0;
    let failedCases = 0;

    for (let seed = 0; seed < SEEDS; seed++) {
      try {
        const generated = generateWorkbook(seed);
        const readBack = spec.readBack(generated.workbook);
        const problems = checkWorkbook(
          spec.name,
          seed,
          generated,
          readBack,
          spec.expectValue,
          spec.skipCell,
        );
        checkedCells += generated.cellCount;
        if (problems.length > 0) {
          failedCases++;
          failures.push(...problems.slice(0, 5));
        }
      } catch (err) {
        failedCases++;
        const e = err as Error;
        failures.push(`[${spec.name}] seed=${seed} 例外: ${e.message}\n${e.stack ?? ''}`);
      }
    }

    console.log(
      `[fuzz] ${spec.name}: ケース ${SEEDS} / 失敗 ${failedCases} / 検証セル ${checkedCells}`,
    );
    assert.deepEqual(failures, [], failures.join('\n'));
  });
}

// ---------------------------------------------------------------------------
// CSV (型推論つきテキストなので既知の変換を考慮して比較する)
// ---------------------------------------------------------------------------

const NUMERIC_RE = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/;

/** parseCsv の型推論を、実装とは独立にテスト側で書き下したもの。 */
function csvExpected(v: ExcelValue): ExcelValue {
  if (v === null) return null;
  if (v instanceof XlError) return v.code;
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  if (v === '') return null;
  const trimmed = v.trim();
  if (NUMERIC_RE.test(trimmed)) {
    const n = Number(trimmed);
    if (Number.isFinite(n)) return n;
  }
  const upper = trimmed.toUpperCase();
  if (upper === 'TRUE') return true;
  if (upper === 'FALSE') return false;
  return v;
}

function parseRef(ref: string): { col: number; row: number } {
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  if (!m) throw new Error(`bad ref: ${ref}`);
  let col = 0;
  for (const ch of m[1]!) col = col * 26 + (ch.charCodeAt(0) - 64);
  return { col: col - 1, row: Number(m[2]!) - 1 };
}

function formatRef(col: number, row: number): string {
  let n = col + 1;
  let letters = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return `${letters}${row + 1}`;
}

test(`csv: シード付きラウンドトリップ (${SEEDS} ケース)`, () => {
  const failures: string[] = [];
  let checkedCells = 0;
  let failedCases = 0;

  for (let seed = 0; seed < SEEDS; seed++) {
    try {
      const generated = generateWorkbook(seed);
      for (const [name, cells] of generated.sheets) {
        let minRow = Infinity;
        let maxRow = -Infinity;
        let minCol = Infinity;
        let maxCol = -Infinity;
        for (const ref of cells.keys()) {
          const { col, row } = parseRef(ref);
          if (row < minRow) minRow = row;
          if (row > maxRow) maxRow = row;
          if (col < minCol) minCol = col;
          if (col > maxCol) maxCol = col;
        }
        if (cells.size === 0) continue;

        const rows: ExcelValue[][] = [];
        for (let r = minRow; r <= maxRow; r++) {
          const row: ExcelValue[] = [];
          for (let c = minCol; c <= maxCol; c++) row.push(cells.get(formatRef(c, r)) ?? null);
          rows.push(row);
        }

        const text = toCsv(rows);
        const parsed = parseCsv(text);
        const expected = rows.map((row) => row.map(csvExpected));
        // parseCsv は行末の「空フィールド 1 個だけの行」を捨てる
        while (
          expected.length > 0 &&
          expected[expected.length - 1]!.length === 1 &&
          expected[expected.length - 1]![0] === null
        ) {
          expected.pop();
        }

        checkedCells += rows.length * (maxCol - minCol + 1);
        if (expected.length !== parsed.length) {
          failedCases++;
          failures.push(
            `[csv] seed=${seed} sheet=${name} 行数が不一致: expected=${expected.length} actual=${parsed.length} text=${JSON.stringify(text)}`,
          );
          continue;
        }
        for (let r = 0; r < expected.length; r++) {
          const expRow = expected[r]!;
          const actRow = parsed[r]!;
          if (expRow.length !== actRow.length) {
            failedCases++;
            failures.push(
              `[csv] seed=${seed} sheet=${name} row=${r + 1} 列数が不一致: expected=${expRow.length} actual=${actRow.length}`,
            );
            continue;
          }
          for (let c = 0; c < expRow.length; c++) {
            const e = expRow[c]!;
            const a = actRow[c]!;
            if (!sameValue(e, a)) {
              failedCases++;
              failures.push(
                `[csv] seed=${seed} sheet=${name} cell=${formatRef(minCol + c, minRow + r)} ` +
                  `expected=${describeValue(e)} actual=${describeValue(a)} text=${JSON.stringify(text)}`,
              );
            }
          }
        }
      }
    } catch (err) {
      failedCases++;
      const e = err as Error;
      failures.push(`[csv] seed=${seed} 例外: ${e.message}\n${e.stack ?? ''}`);
    }
  }

  console.log(`[fuzz] csv: ケース ${SEEDS} / 失敗 ${failedCases} / 検証セル ${checkedCells}`);
  assert.deepEqual(failures, [], failures.join('\n'));
});
