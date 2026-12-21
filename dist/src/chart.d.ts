/**
 * グラフ定義 (DrawingML chart XML) の読み書き。
 *
 * - parseChart: xl/charts/chartN.xml を ChartDefinition に変換する
 * - renderChart: ChartDefinition から最小限の chart XML を生成する
 * - seriesFromRange: シート名と参照範囲から ChartSeries を組み立てる
 *
 * XML の読み取りには xlsx.ts の parseXml (名前空間を意識しない簡易パーサ) を使う。
 * 要素名は "c:barChart" のように接頭辞付きで現れるため、ローカル名で比較する。
 */
export type ChartType = 'bar' | 'column' | 'line' | 'pie' | 'scatter' | 'area' | 'unknown';
export interface ChartSeries {
    /** 系列名の参照 (例: "Sheet1!$B$1") */
    nameRef: string | null;
    /** 項目 (カテゴリ) の参照 (例: "Sheet1!$A$2:$A$10") */
    categoryRef: string | null;
    /** 値の参照 (例: "Sheet1!$B$2:$B$10") */
    valueRef: string | null;
}
/** 凡例の位置。'none' は凡例を表示しない。 */
export type ChartLegendPosition = 'none' | 'right' | 'bottom' | 'top' | 'left';
/** 軸タイトル。省略された軸はタイトルを持たない。 */
export interface ChartAxisTitles {
    category?: string;
    value?: string;
}
export interface ChartDefinition {
    type: ChartType;
    title: string | null;
    series: ChartSeries[];
    /** 凡例の位置。省略時は凡例なし扱い (後方互換)。 */
    legend?: ChartLegendPosition;
    /** 軸タイトル。省略時は軸タイトルなし。 */
    axisTitles?: ChartAxisTitles;
    /** データラベルを表示するか。true のときだけ <c:dLbls> を出す。 */
    dataLabels?: boolean;
    /** グラフのスタイル番号 (<c:style val="..."/>)。 */
    style?: number;
}
export declare function parseChart(xml: string): ChartDefinition;
/**
 * 最小限の chart XML を生成する。
 *
 * Excel で開ける完全なファイルを目的としないが、
 * parseChart(renderChart(def)) が type/title/series を復元できる形にする。
 * 未知の種類 (unknown) でも系列を失わないよう、系列は plotArea 直下に置く。
 */
export declare function renderChart(def: ChartDefinition): string;
/**
 * シート名と参照文字列から ChartSeries を組み立てる。
 *
 * 参照は絶対参照 ($A$1 など) を想定し、そのまま結合する。
 * 空文字の参照は null になる。
 */
export declare function seriesFromRange(sheetName: string, nameCell: string, categoryRange: string, valueRange: string): ChartSeries;
