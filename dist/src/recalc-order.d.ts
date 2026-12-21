/**
 * 依存関係を考慮した再計算順序の決定。
 *
 * - planRecalc: 依存グラフを構築し、循環 (強連結成分) を除外して
 *   トポロジカルソート (Kahn 法) した計算順を返す。揮発性関数を含むセルも検出する。
 * - dirtyCells: 変更されたセルに依存するセルを推移的に集め、計算順で返す。
 *
 * キーは "SHEET!A1" 形式 (deps.ts と同じ規約: シート名は保持、セル参照は大文字化)。
 */
/** 再計算プラン。 */
export interface RecalcPlan {
    /** 依存先が先に来る計算順 ("SHEET!A1" 形式) */
    order: string[];
    /** 循環参照しているセル群 (強連結成分) */
    circular: string[][];
    /** 毎回再計算するセル (RAND/NOW/TODAY/OFFSET/INDIRECT 等を含む式) */
    volatile: string[];
}
/**
 * セル一覧から再計算プランを決定する。
 * 循環セルは order から除外し circular に入れる。揮発性セルは依存関係を守りつつ
 * 可能な限り order の末尾に置く (同じ条件なら入力順)。
 */
export declare function planRecalc(cells: {
    sheet: string;
    ref: string;
    formula: string;
}[]): RecalcPlan;
/**
 * changed のセルに依存するセルを推移的に集め、order の順で返す。
 * changed 自身は (別の changed に依存していない限り) 再計算対象には含めない。
 */
export declare function dirtyCells(plan: RecalcPlan, changed: string[]): string[];
