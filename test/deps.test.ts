import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseFormula } from '../src/parser.ts';
import { extractRefs, buildDependencyGraph, findCircularReferences } from '../src/deps.ts';

test('extractRefs: 単純なセル参照と既定シート', () => {
  const refs = extractRefs(parseFormula('=A1+B2'), 'Sheet1');
  assert.deepEqual(refs, [
    { kind: 'cell', sheet: 'Sheet1', ref: 'A1' },
    { kind: 'cell', sheet: 'Sheet1', ref: 'B2' },
  ]);
});

test('extractRefs: 範囲', () => {
  assert.deepEqual(extractRefs(parseFormula('=SUM(A1:A3)')), [
    { kind: 'range', sheet: null, ref: 'A1:A3' },
  ]);
});

test('extractRefs: シート修飾は参照側を優先', () => {
  assert.deepEqual(extractRefs(parseFormula('=Sheet2!C1'), 'Sheet1'), [
    { kind: 'cell', sheet: 'Sheet2', ref: 'C1' },
  ]);
});

test('extractRefs: IF と比較演算', () => {
  const refs = extractRefs(parseFormula('=IF(A1>0,A1,0)'), 'S');
  assert.deepEqual(refs, [
    { kind: 'cell', sheet: 'S', ref: 'A1' },
    { kind: 'cell', sheet: 'S', ref: 'A1' },
  ]);
});

test('extractRefs: 入れ子の関数を再帰的に走査', () => {
  const refs = extractRefs(parseFormula('=IF(SUM(A1:A2)>B1,MAX(C1:C3),D1)'), 'S');
  assert.deepEqual(
    refs.map((r) => r.ref),
    ['A1:A2', 'B1', 'C1:C3', 'D1'],
  );
});

test('extractRefs: 名前付き範囲と TRUE/FALSE 除外', () => {
  assert.deepEqual(extractRefs(parseFormula('=MyRange+1')), [
    { kind: 'name', sheet: null, ref: 'MyRange' },
  ]);
  assert.deepEqual(extractRefs({ kind: 'name', name: 'TRUE' }), []);
  assert.deepEqual(extractRefs({ kind: 'name', name: 'FALSE' }), []);
});

test('extractRefs: $ を除去して大文字化', () => {
  assert.deepEqual(extractRefs(parseFormula('=$a$1+$B2')), [
    { kind: 'cell', sheet: null, ref: 'A1' },
    { kind: 'cell', sheet: null, ref: 'B2' },
  ]);
});

test('extractRefs: 単項・パーセント・文字列は参照なし', () => {
  assert.deepEqual(extractRefs(parseFormula('=-A1%')), [
    { kind: 'cell', sheet: null, ref: 'A1' },
  ]);
  assert.deepEqual(extractRefs(parseFormula('="A1"&"B2"')), []);
});

test('buildDependencyGraph: precedents と dependents', () => {
  const g = buildDependencyGraph([
    { sheet: 'Sheet1', ref: 'A1', formula: '=B1+1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=2' },
  ]);
  assert.deepEqual(g.precedents.get('Sheet1!A1'), ['Sheet1!B1']);
  assert.deepEqual(g.precedents.get('Sheet1!B1'), []);
  assert.deepEqual(g.dependents.get('Sheet1!B1'), ['Sheet1!A1']);
  assert.deepEqual(g.allRefs.get('Sheet1!A1'), [
    { kind: 'cell', sheet: 'Sheet1', ref: 'B1' },
  ]);
});

test('buildDependencyGraph: 範囲を展開', () => {
  const g = buildDependencyGraph([{ sheet: 'S', ref: 'A1', formula: '=SUM(B1:B3)' }]);
  assert.deepEqual(g.precedents.get('S!A1'), ['S!B1', 'S!B2', 'S!B3']);
  assert.deepEqual(g.dependents.get('S!B2'), ['S!A1']);
});

test('buildDependencyGraph: 複数列の範囲は行優先で展開', () => {
  const g = buildDependencyGraph([{ sheet: 'S', ref: 'D1', formula: '=SUM(A1:B2)' }]);
  assert.deepEqual(g.precedents.get('S!D1'), ['S!A1', 'S!B1', 'S!A2', 'S!B2']);
});

test('buildDependencyGraph: 名前付き範囲は precedents に含めない', () => {
  const g = buildDependencyGraph([{ sheet: 'S', ref: 'A1', formula: '=MyRange+1' }]);
  assert.deepEqual(g.precedents.get('S!A1'), []);
  assert.deepEqual(g.allRefs.get('S!A1'), [
    { kind: 'name', sheet: null, ref: 'MyRange' },
  ]);
});

test('buildDependencyGraph: シート修飾参照とシート名の大文字小文字保持', () => {
  const g = buildDependencyGraph([
    { sheet: 'Sheet1', ref: 'A1', formula: '=Sheet2!B2' },
    { sheet: 'Sheet2', ref: 'B2', formula: '=1' },
  ]);
  assert.deepEqual(g.precedents.get('Sheet1!A1'), ['Sheet2!B2']);
  assert.deepEqual(g.dependents.get('Sheet2!B2'), ['Sheet1!A1']);
});

test('buildDependencyGraph: 同じ参照の重複は除去', () => {
  const g = buildDependencyGraph([{ sheet: 'S', ref: 'A1', formula: '=B1+B1' }]);
  assert.deepEqual(g.precedents.get('S!A1'), ['S!B1']);
});

test('findCircularReferences: 相互参照', () => {
  const g = buildDependencyGraph([
    { sheet: 'Sheet1', ref: 'A1', formula: '=B1' },
    { sheet: 'Sheet1', ref: 'B1', formula: '=A1' },
  ]);
  assert.deepEqual(findCircularReferences(g), [['Sheet1!A1', 'Sheet1!B1']]);
});

test('findCircularReferences: 自己参照', () => {
  const g = buildDependencyGraph([{ sheet: 'S', ref: 'A1', formula: '=A1+1' }]);
  assert.deepEqual(findCircularReferences(g), [['S!A1']]);
});

test('findCircularReferences: 範囲経由の自己参照', () => {
  const g = buildDependencyGraph([{ sheet: 'S', ref: 'A1', formula: '=SUM(A1:A2)' }]);
  assert.deepEqual(findCircularReferences(g), [['S!A1']]);
});

test('findCircularReferences: 循環なし', () => {
  const g = buildDependencyGraph([
    { sheet: 'S', ref: 'A1', formula: '=B1' },
    { sheet: 'S', ref: 'B1', formula: '=C1' },
    { sheet: 'S', ref: 'C1', formula: '=1' },
  ]);
  assert.deepEqual(findCircularReferences(g), []);
});

test('findCircularReferences: 3 セルの循環', () => {
  const g = buildDependencyGraph([
    { sheet: 'S', ref: 'A1', formula: '=B1' },
    { sheet: 'S', ref: 'B1', formula: '=C1' },
    { sheet: 'S', ref: 'C1', formula: '=A1' },
  ]);
  assert.deepEqual(findCircularReferences(g), [['S!A1', 'S!B1', 'S!C1']]);
});

test('findCircularReferences: 独立した複数の循環', () => {
  const g = buildDependencyGraph([
    { sheet: 'S', ref: 'A1', formula: '=A2' },
    { sheet: 'S', ref: 'A2', formula: '=A1' },
    { sheet: 'S', ref: 'B1', formula: '=B1' },
  ]);
  assert.deepEqual(findCircularReferences(g), [
    ['S!A1', 'S!A2'],
    ['S!B1'],
  ]);
});
