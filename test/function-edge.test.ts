/**
 * 全関数の境界値・異常系テスト。
 *
 * 公開している FUNCTIONS (466 関数) を列挙し、各関数を次の引数パターンで呼ぶ:
 *   - 引数なし        NAME()
 *   - 空セル参照      NAME(A1)     (A1 は未設定)
 *   - テキスト        NAME("x")
 *   - エラー          NAME(#N/A)
 *   - 範囲            NAME(A1:A3)
 *   - 数値            NAME(1)
 *
 * 検証すること:
 *   1. どのパターンでも例外 (TypeError / ReferenceError / スタックオーバーフロー等) を投げない。
 *   2. エラー引数を渡したとき、Excel のエラー伝播に従わず XlError 以外を返す関数を洗い出す
 *      (検出のみ。実装の修正はしない)。
 *
 * 既存ファイルは変更せず、このファイルだけで完結する。
 * 実行: node --test "test/function-edge.test.ts"
 */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { FUNCTIONS, recalc, isError } from '../src/index.ts';

interface CrashRecord {
  name: string;
  pattern: string;
  formula: string;
  message: string;
}

interface EdgeResult {
  checked: number;
  crashes: CrashRecord[];
  noErrorPropagation: string[];
}

/**
 * 1 関数を全パターンで呼び、クラッシュとエラー伝播の欠陥を記録する。
 */
function probe(name: string, crashes: CrashRecord[], noErrorPropagation: string[]): void {
  const patterns: Array<{ label: string; formula: string }> = [
    { label: 'no-args', formula: `${name}()` },
    { label: 'empty-cell', formula: `${name}(A1)` },
    { label: 'text', formula: `${name}("x")` },
    { label: 'error', formula: `${name}(#N/A)` },
    { label: 'range', formula: `${name}(A1:A3)` },
    { label: 'number', formula: `${name}(1)` },
  ];

  for (const { label, formula } of patterns) {
    try {
      const value = recalc(formula);
      // エラー引数は Excel ではエラーとして伝播するのが原則。
      // 例外: IFERROR / ISERROR / COUNT など意図的に握りつぶす関数もあるため、
      // ここでは検出して一覧にするだけにとどめる。
      if (label === 'error' && !isError(value)) {
        noErrorPropagation.push(name);
      }
    } catch (error) {
      crashes.push({
        name,
        pattern: label,
        formula,
        message: error instanceof Error ? `${error.name}: ${error.message}` : String(error),
      });
    }
  }
}

function runAll(): EdgeResult {
  const crashes: CrashRecord[] = [];
  const noErrorPropagation: string[] = [];
  let checked = 0;

  for (const name of FUNCTIONS.keys()) {
    probe(name, crashes, noErrorPropagation);
    checked++;
  }

  return { checked, crashes, noErrorPropagation };
}

test('全 466 関数が境界値・異常系の引数でクラッシュしない', { timeout: 180_000 }, () => {
  const { checked, crashes, noErrorPropagation } = runAll();

  console.log(`checked: ${checked}, crashes: ${crashes.length}, no-error-propagation: ${noErrorPropagation.length}`);

  if (noErrorPropagation.length > 0) {
    console.log(`no-error-propagation: ${noErrorPropagation.join(', ')}`);
  }

  if (crashes.length > 0) {
    const detail = crashes
      .map((c) => `  ${c.formula}  [${c.pattern}]  ->  ${c.message}`)
      .join('\n');
    assert.fail(`${crashes.length} 件のクラッシュ:\n${detail}`);
  }

  assert.equal(crashes.length, 0);
  assert.equal(checked, FUNCTIONS.size);
});
