/**
 * 式の評価器。
 *
 * スプレッドシート全体の再計算グラフは持たず、「1 つのセルを評価する」
 * 純粋な関数として実装する。循環参照は呼び出し側で検出する。
 */
import type { Node } from './parser.ts';
import { Sheet } from './sheet.ts';
import { Workbook } from './workbook.ts';
import { XlError } from './value.ts';
import type { ExcelValue } from './value.ts';
/** 関数に渡せる値: スカラーまたは範囲 (2 次元配列) */
export type ArgValue = ExcelValue | ExcelValue[][];
export type FunctionImpl = (args: ArgValue[], meta?: ArgMeta[]) => ExcelValue;
/** 引数の由来。Excel は「セル参照由来のテキスト」と「リテラルのテキスト」を区別する。 */
export interface ArgMeta {
    /** 引数がセル参照・範囲・名前付き範囲に由来するか */
    fromRef: boolean;
    /** 元の参照文字列 (参照なら "A5"、範囲なら左上 "A1") */
    ref?: string;
}
export interface EvalContext {
    sheet: Sheet;
    functions: ReadonlyMap<string, FunctionImpl>;
    workbook?: Workbook;
    /** LET などで束縛されたローカル名 (大文字) */
    locals?: ReadonlyMap<string, ArgValue>;
    /** LET で束縛された LAMBDA のパラメータ列 (大文字名) */
    localLambdas?: ReadonlyMap<string, Node[]>;
}
export declare function isRange(v: ArgValue): v is ExcelValue[][];
/** 範囲を 1 次元に平坦化 */
export declare function flatten(v: ArgValue): ExcelValue[];
/** 範囲の左上のセル（暗黙的な交差の簡易版） */
export declare function firstOf(v: ArgValue): ExcelValue;
export declare function evaluate(node: Node, ctx: EvalContext): ArgValue;
/**
 * Excel の比較順序: 数値 < 文字列 < 論理値。
 * 同一型なら通常比較。空セルは 0 / "" / FALSE として振る舞う。
 */
export declare function compare(a: ExcelValue, b: ExcelValue): number;
/** 循環参照検出付きでワークブックを再計算する */
export declare class WorkbookEvaluator {
    private readonly workbook;
    private readonly functions;
    private readonly rawCache;
    private readonly astCache;
    private readonly stack;
    /** 前回のスピルで書き込んだセル ("SHEET!A1" -> ["A1","B1",...]) */
    private readonly lastSpill;
    constructor(source: Workbook | Sheet, functions: ReadonlyMap<string, FunctionImpl>);
    /**
     * 全シートの数式セルを再計算し、値を書き戻す。
     * 配列を返す式はスピルして隣接セルに展開する (動的配列)。
     */
    recalcAll(): {
        errors: number;
    };
    /** セルの生の評価結果 (範囲を保持する)。 */
    getValueRaw(sheetName: string, ref: string): ArgValue;
    /** シートのセル値を再計算して返す (範囲は左上)。 */
    getValue(sheetName: string, ref: string): ExcelValue;
    /** 単一の式を評価する (アクティブシート上)。 */
    evaluateFormula(formula: Node): ExcelValue;
    private readonly ctxCache;
    private contextFor;
}
export declare function makeError(code: XlError): XlError;
