/**
 * シートを PDF (A4) に出力する。
 *
 * 生成する PDF の構造:
 *   - ヘッダ  %PDF-1.4
 *   - オブジェクト: Catalog, Pages, Page (複数), Content stream, Font (標準/太字), Info
 *   - xref テーブル + trailer + %%EOF
 * Content stream は flate 圧縮せず生テキストで書く。
 *
 * 制限 (重要):
 *   PDF の標準フォント Helvetica (Type1, /F1) と Helvetica-Bold (/F2) のみを使う。
 *   Helvetica は ASCII (と WinAnsi の一部) しか描けないため、
 *   日本語などの非 ASCII 文字は描画できない。
 *   本実装ではセル文字列中の非 ASCII 文字を '?' に置換して出力する
 *   (クラッシュはしない)。数式・書式は適用済みの表示文字列に対して行う。
 *
 * 対応範囲:
 *   - A4 縦 (既定) / 横 (options.landscape)
 *   - 罫線付きの表 (PDF の path 演算子 `re S` で描画)
 *   - セルの配置 (左/中央/右)、太字、塗りつぶし、罫線の色と太さ
 *   - 数値は formatValue でセルの書式を適用してから描画
 *   - 列幅は Sheet.getColumnWidth があればそれを、なければ内容から算出
 *   - 行数が 1 ページに収まらない場合は改ページ
 *   - 各ページにシート名 (タイトル) と "Page N" (フッター) を描画
 *   - Sheet.getPageSetup() に printArea があればその範囲だけを描画
 *   - /Info 辞書に Title / Producer / CreationDate を出力
 *   - 水平方向の改ページは行わない (列はページ幅に縮小される)
 */
import type { Workbook } from './workbook.ts';
/**
 * シートを A4 の PDF にして返す。
 *
 * @param workbook 対象のワークブック
 * @param options.sheet 出力するシート名 (省略時は先頭シート)
 * @param options.landscape 横向きにする場合 true
 * @throws 指定したシートが存在しない場合
 */
export declare function sheetToPdf(workbook: Workbook, options?: {
    sheet?: string;
    landscape?: boolean;
}): Buffer;
