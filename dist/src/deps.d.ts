/**
 * 数式の参照解析 (precedents / dependents) と循環参照検出。
 *
 * - extractRefs: パース済み AST からセル・範囲・名前の参照を再帰的に収集
 * - buildDependencyGraph: セル一覧から依存グラフ (順方向・逆方向) を構築
 * - findCircularReferences: 依存グラフの強連結成分 (SCC) から循環を検出
 *
 * キーは "SHEET!A1" 形式。シート名は大文字化せず、セル参照だけを大文字化する。
 */
import { type Node } from './parser.ts';
/** セル参照。sheet が null なら呼び出し元のシートを意味する。 */
export interface CellRef {
    sheet: string | null;
    ref: string;
}
/** 参照の種類。 */
export type RefKind = 'cell' | 'range' | 'name';
/** 数式から抽出された 1 参照。 */
export interface ExtractedRef {
    kind: RefKind;
    sheet: string | null;
    ref: string;
}
/** 1 セルの数式とその参照一覧。 */
export interface FormulaRefs {
    cell: CellRef;
    refs: ExtractedRef[];
}
/** 依存グラフ。 */
export interface DependencyGraph {
    /** "Sheet1!A1" -> 参照先の一覧 */
    precedents: Map<string, string[]>;
    /** "Sheet1!B2" -> これに依存するセル一覧 */
    dependents: Map<string, string[]>;
    /** "Sheet1!A1" -> 数式から抽出した生の参照一覧 */
    allRefs: Map<string, ExtractedRef[]>;
}
/**
 * AST から参照を再帰的に抽出する。
 * sheet は参照側のシート指定を優先し、無ければ defaultSheet、それも無ければ null。
 */
export declare function extractRefs(node: Node, defaultSheet?: string): ExtractedRef[];
/**
 * セル一覧から依存グラフを構築する。
 * - 範囲は個々のセルに展開する
 * - 名前付き範囲は allRefs に残すが precedents には含めない
 */
export declare function buildDependencyGraph(cells: {
    sheet: string;
    ref: string;
    formula: string;
}[]): DependencyGraph;
/**
 * 依存グラフの強連結成分 (SCC) のうち、サイクルを含むもの (自己参照を含む) を返す。
 * 各成分内のノードと成分自体はソートして決定的な順序にする。
 */
export declare function findCircularReferences(graph: Pick<DependencyGraph, 'precedents' | 'dependents'>): string[][];
