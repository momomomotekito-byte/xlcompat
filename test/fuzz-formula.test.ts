/**
 * 数式エンジンのファジングテスト。
 *
 * シード付き乱数 (mulberry32) でランダムな AST を生成し、
 *   serializeFormula -> parseFormula -> evaluate / recalc
 * の一連の流れでクラッシュ・ハング・ラウンドトリップ不一致を探す。
 *
 * 失敗時は seed と数式文字列を出力するので、同じ seed で再現できる。
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';

import {
  parseFormula,
  serializeFormula,
  evaluate,
  recalc,
  Sheet,
  FUNCTIONS,
  XlError,
} from '../src/index.ts';
import { ParseError } from '../src/parser.ts';
import type { Node } from '../src/parser.ts';
import type { ExcelValue } from '../src/value.ts';

// ---------------------------------------------------------------------------
// シード付き乱数
// ---------------------------------------------------------------------------

function mulberry32(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function randInt(rng: () => number, max: number): number {
  return Math.floor(rng() * max);
}

function pick<T>(rng: () => number, values: readonly T[]): T {
  return values[randInt(rng, values.length)]!;
}

// ---------------------------------------------------------------------------
// 乱数 AST 生成
// ---------------------------------------------------------------------------

const NUMBERS = [0, 1, -1, 2, 3, 0.5, -0.5, 10, 100, 42, -7, 3.14159, 1e-3, 1e10, 1e15] as const;

const STRINGS = [
  '',
  'a',
  'Hello',
  '123',
  '1.5',
  '50%',
  'TRUE',
  'a"b',
  "it's",
  '日本語',
  ' ',
  '0',
  '-2',
  '1e3',
  '#N/A',
  'A1',
] as const;

const ERROR_CODES = ['#N/A', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#NULL!', '#SPILL!'] as const;

const FUNC_NAMES = [
  'SUM',
  'AVERAGE',
  'MIN',
  'MAX',
  'IF',
  'AND',
  'OR',
  'ROUND',
  'ABS',
  'INT',
  'MOD',
  'SQRT',
  'POWER',
  'LEN',
  'LEFT',
  'MID',
  'VLOOKUP',
  'INDEX',
  'MATCH',
  'TEXT',
  'DATE',
  'YEAR',
  'NPV',
  'PMT',
  'MEDIAN',
  'STDEV.S',
  'LARGE',
  'CORREL',
  'LOG10',
  'CONVERT',
] as const;

const BINARY_OPS = ['+', '-', '*', '/', '^', '&', '=', '<>', '<', '>', '<=', '>='] as const;

const CELL_REFS = ['A1', 'A2', 'A3', 'B1', 'B2', 'B3', 'C1', 'C2', 'C3'] as const;

const MAX_DEPTH = 4;

function genRef(rng: () => number): string {
  const col = pick(rng, ['A', 'B', 'C'] as const);
  const row = randInt(rng, 3) + 1;
  return `${col}${row}`;
}

function genLeaf(rng: () => number): Node {
  const roll = randInt(rng, 100);
  if (roll < 32) return { kind: 'number', value: pick(rng, NUMBERS) };
  if (roll < 48) return { kind: 'string', value: pick(rng, STRINGS) };
  if (roll < 56) return { kind: 'boolean', value: rng() < 0.5 };
  if (roll < 64) return { kind: 'error', code: pick(rng, ERROR_CODES) };
  if (roll < 84) return { kind: 'ref', ref: genRef(rng) };
  return { kind: 'range', from: genRef(rng), to: genRef(rng) };
}

function genNode(rng: () => number, depth: number): Node {
  if (depth <= 0) return genLeaf(rng);
  const roll = randInt(rng, 100);
  if (roll < 45) return genLeaf(rng);
  if (roll < 65) {
    const name = pick(rng, FUNC_NAMES);
    const argc = randInt(rng, 5); // 0..4
    const args: Node[] = [];
    for (let i = 0; i < argc; i++) args.push(genNode(rng, depth - 1));
    return { kind: 'func', name, args };
  }
  if (roll < 85) {
    return {
      kind: 'binary',
      op: pick(rng, BINARY_OPS),
      left: genNode(rng, depth - 1),
      right: genNode(rng, depth - 1),
    };
  }
  if (roll < 92) {
    return { kind: 'unary', op: pick(rng, ['-', '+'] as const), expr: genNode(rng, depth - 1) };
  }
  return { kind: 'percent', expr: genNode(rng, depth - 1) };
}

// ---------------------------------------------------------------------------
// シートの初期化 (A1..C3 にランダム値)
// ---------------------------------------------------------------------------

function genCellValue(rng: () => number): ExcelValue {
  const roll = randInt(rng, 100);
  if (roll < 35) return pick(rng, NUMBERS);
  if (roll < 60) return pick(rng, STRINGS);
  if (roll < 70) return rng() < 0.5;
  return null;
}

function makeSheet(rng: () => number): Sheet {
  const sheet = new Sheet();
  for (const ref of CELL_REFS) {
    // 空セルはあえて set しない (get が null を返す)
    if (rng() < 0.2) continue;
    sheet.set(ref, genCellValue(rng));
  }
  return sheet;
}

// ---------------------------------------------------------------------------
// 検証ヘルパ
// ---------------------------------------------------------------------------

interface Failure {
  seed: number;
  stage: string;
  formula: string;
  message: string;
}

function errorText(err: unknown): string {
  if (err instanceof Error) return `${err.name}: ${err.message}`;
  return String(err);
}

/**
 * Excel の値としての妥当性。
 * - ok: 正常
 * - nonfinite: 型は数値だが NaN/Infinity (Excel では #NUM! 等になるはず。バグ候補)
 * - invalid: ExcelValue ですらない
 */
type ValueCheck = 'ok' | 'nonfinite' | 'invalid';

function checkExcelValue(v: unknown): ValueCheck {
  if (v === null) return 'ok';
  if (v instanceof XlError) return 'ok';
  if (typeof v === 'number') return Number.isFinite(v) ? 'ok' : 'nonfinite';
  if (typeof v === 'string' || typeof v === 'boolean') return 'ok';
  return 'invalid';
}

/** evaluate の戻り値 (スカラー or 2 次元配列) を検査する。 */
function checkArgValue(v: unknown): ValueCheck {
  if (!Array.isArray(v)) return checkExcelValue(v);
  let worst: ValueCheck = 'ok';
  for (const row of v) {
    if (!Array.isArray(row)) return 'invalid';
    for (const cell of row) {
      const c = checkExcelValue(cell);
      if (c === 'invalid') return 'invalid';
      if (c === 'nonfinite') worst = 'nonfinite';
    }
  }
  return worst;
}

function formatFailures(failures: Failure[]): string {
  const head = failures
    .slice(0, 25)
    .map((f) => `  seed=${f.seed} stage=${f.stage}\n    formula=${JSON.stringify(f.formula)}\n    ${f.message}`)
    .join('\n');
  const tail = failures.length > 25 ? `\n  ... 他 ${failures.length - 25} 件` : '';
  return `ファジングで ${failures.length} 件の失敗:\n${head}${tail}`;
}

// ---------------------------------------------------------------------------
// 本体
// ---------------------------------------------------------------------------

const CASES = 2000;
/** 1 ケースあたりの許容時間 (ハング検出の目安, ms)。 */
const CASE_TIME_LIMIT_MS = 2000;

test('fuzz: ランダム数式の parse/evaluate/recalc が壊れない', { timeout: 180_000 }, (t) => {
  const failures: Failure[] = [];
  /** 例外ではないが Excel 互換性上あやしい結果 (NaN/Infinity) */
  const findings: Failure[] = [];

  for (let seed = 1; seed <= CASES; seed++) {
    const rng = mulberry32(seed);
    const sheet = makeSheet(rng);
    const ast = genNode(rng, MAX_DEPTH);
    const formula = serializeFormula(ast);
    const started = performance.now();

    const fail = (stage: string, message: string): void => {
      failures.push({ seed, stage, formula, message });
    };
    const note = (stage: string, message: string): void => {
      findings.push({ seed, stage, formula, message });
    };

    // 1. パース (serialize した数式なので成功するはず)
    let parsed: Node;
    try {
      parsed = parseFormula(formula);
    } catch (err) {
      if (err instanceof ParseError) {
        // 仕様上は「想定内」だが、正当な AST の出力なのでここに来たらシリアライザのバグ。
        fail('parse', `ParseError: ${err.message} (pos=${err.pos})`);
      } else {
        fail('parse', `unexpected exception: ${errorText(err)}`);
      }
      continue;
    }

    // 2. ラウンドトリップ: serialize(parse(s)) を再パースして AST 一致
    try {
      const reserialized = serializeFormula(parsed);
      if (typeof reserialized !== 'string') {
        // 既知のギャップ: apply ノード等、シリアライザが文字列を返さないケース。
        note('roundtrip', `serializeFormula returned ${typeof reserialized} for kind=${parsed.kind}`);
      } else {
        const reparsed = parseFormula(reserialized);
        if (JSON.stringify(reparsed) !== JSON.stringify(parsed)) {
          fail(
            'roundtrip',
            `AST mismatch: ${formula} -> ${reserialized}\n    first=${JSON.stringify(parsed)}\n    second=${JSON.stringify(reparsed)}`,
          );
        }
      }
    } catch (err) {
      fail('roundtrip', `exception while re-parsing: ${errorText(err)}`);
    }

    // 3. evaluate (例外は XlError のみ許容)
    try {
      const value = evaluate(parsed, { sheet, functions: FUNCTIONS });
      const check = checkArgValue(value);
      if (check === 'invalid') {
        fail('evaluate', `invalid result value: ${JSON.stringify(value)}`);
      } else if (check === 'nonfinite') {
        note('evaluate', `non-finite number result: ${String(value)} (Excel ならエラー値のはず)`);
      }
    } catch (err) {
      if (!(err instanceof XlError)) {
        fail('evaluate', `unexpected exception: ${errorText(err)}`);
      }
    }

    // 4. recalc (文字列からやり直す公開 API 経路)
    try {
      const value = recalc(formula, sheet);
      const check = checkExcelValue(value);
      if (check === 'invalid') {
        fail('recalc', `invalid result value: ${JSON.stringify(value)}`);
      } else if (check === 'nonfinite') {
        note('recalc', `non-finite number result: ${String(value)} (Excel ならエラー値のはず)`);
      }
    } catch (err) {
      if (!(err instanceof XlError)) {
        fail('recalc', `unexpected exception: ${errorText(err)}`);
      }
    }

    // 5. ハング検出 (現実的な時間で終わっているか)
    const elapsed = performance.now() - started;
    if (elapsed > CASE_TIME_LIMIT_MS) {
      fail('timeout', `took ${elapsed.toFixed(0)}ms (limit ${CASE_TIME_LIMIT_MS}ms)`);
    }
  }

  t.diagnostic(`fuzzed ${CASES} cases (seeds 1..${CASES})`);
  if (findings.length > 0) {
    t.diagnostic(`診断 (NaN/Infinity やシリアライザのギャップ): ${findings.length} 件`);
    for (const f of findings.slice(0, 10)) {
      t.diagnostic(`  seed=${f.seed} stage=${f.stage} formula=${JSON.stringify(f.formula)} -> ${f.message}`);
    }
    if (findings.length > 10) t.diagnostic(`  ... 他 ${findings.length - 10} 件`);
  }
  assert.equal(failures.length, 0, formatFailures(failures));
});
