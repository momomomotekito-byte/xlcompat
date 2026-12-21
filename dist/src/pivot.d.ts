/**
 * ピボット集計。
 *
 * - `computePivot`: 2 次元の値表 (1 行目がフィールド名) を、行/列/値フィールドの
 *   指定に従って集計する。
 * - `parsePivotTable`: xl/pivotTables/pivotTableN.xml を best-effort で読み、
 *   PivotDefinition に変換する。
 *
 * 既存の value.ts / xlsx.ts の API だけを利用し、外部依存は持たない。
 */
import type { ExcelValue } from './value.ts';
/** ピボットフィールドの配置。 */
export type PivotArea = 'row' | 'column' | 'page' | 'data' | 'hidden';
/** 値フィールドの集計方法。 */
export type PivotAggregate = 'sum' | 'count' | 'counta' | 'average' | 'min' | 'max' | 'stdev' | 'var';
export interface PivotField {
    sourceIndex: number;
    name: string;
    area: PivotArea;
    function?: PivotAggregate;
    /** 空の項目も表示するか。false のとき行/列の空項目を隠す。 */
    showAll?: boolean;
    /** 行/列フィールドの並び順。 */
    sort?: 'asc' | 'desc';
    /**
     * ラベルフィルタ。行/列フィールドの値を文字列化し、
     * この文字列を含む (大文字小文字を無視) 項目だけを残す。
     */
    labelFilter?: string;
}
export interface PivotDefinition {
    fields: PivotField[];
}
export interface PivotResult {
    header: ExcelValue[];
    rows: ExcelValue[][];
}
/** computePivot の追加オプション。 */
export interface PivotOptions {
    /**
     * true のとき合計行・合計列を付ける。
     * - 合計列は列フィールドがある場合のみ
     * - 合計行は行フィールドがある場合のみ
     * 既定は false (合計を付けない)。
     */
    grandTotals?: boolean;
    /**
     * page フィールドの選択値 (フィールド名 -> 値)。
     * 指定した page フィールドが選択値と一致する行だけを集計する。
     */
    pageSelections?: Record<string, ExcelValue>;
}
/**
 * ピボット集計を実行する。
 *
 * `data[0]` はフィールド名の行、`data[1..]` がデータ行。
 * 行フィールドの値の組 (階層) × 列フィールドの値の組ごとに、
 * 値フィールドを集計する。行・列の並び順はデータ中の初出順。
 *
 * `header` は `[行フィールド名..., 列見出し...]`、
 * 各 `rows` 要素は `[行フィールド値..., 集計値...]` で、
 * 列見出しと集計値は「列グループ × 値フィールド」の順に対応する。
 */
export declare function computePivot(data: ExcelValue[][], def: PivotDefinition, options?: PivotOptions): PivotResult;
/**
 * xl/pivotTables/pivotTableN.xml を best-effort で読む。
 *
 * 読み取る要素:
 * - `<pivotTableDefinition>` (ルート、または子孫)
 * - `<pivotFields><pivotField axis="axisRow|axisCol|axisPage" name="...">`
 * - `<rowFields><field x="..."/>` / `<colFields>` / `<pageFields><pageField fld="..."/>`
 * - `<dataFields><dataField name="..." subtotal="sum" fld="..." baseField="..."/>`
 *
 * `baseField` / `baseItem` (値の表示方法) は PivotField に対応先が無いため無視する。
 * XML が壊れている、またはピボット定義が無ければ undefined。
 */
export declare function parsePivotTable(xml: string): PivotDefinition | undefined;
