/**
 * シートを XPS (XML Paper Specification / OpenXPS) に出力する。
 *
 * XPS は OPC (Open Packaging Conventions) コンテナ、つまり ZIP に
 * XML パーツを詰めた形式:
 *
 *   [Content_Types].xml
 *   _rels/.rels
 *   FixedDocumentSequence.fdseq
 *   Documents/1/FixedDocument.fdoc
 *   Documents/1/Pages/1.fpage      (1 ページ目)
 *   Documents/1/Pages/2.fpage      (2 ページ目以降)
 *   Documents/1/_rels/FixedDocument.fdoc.rels
 *
 * 各ページは FixedPage で、Canvas の上にセルごとの Glyphs (文字) と
 * Path (背景・罫線) を並べる。座標系は左上原点・Y 軸下向き (単位は 1/96 インチ)。
 *
 * 対応範囲:
 *   - A4 縦 (既定) / 横 (options.landscape)
 *   - セルの書式: 太字フォント・水平揃え・塗りつぶし色・罫線色
 *   - 列幅 (Sheet.getColumnWidth) の反映
 *   - 印刷範囲 (Sheet.getPageSetup().printArea) があればその範囲だけ
 *   - 各ページ上部にシート名、下部にページ番号 ("2 / 5" 形式) を描画
 *   - 数値は formatValue でセルの書式を適用してから描画
 *   - 行数が 1 ページに収まらない場合は改ページ (水平方向の改ページはしない)
 *   - フォントは埋め込まない: FontUri は参照名だけを書く
 *     (フォント実体のパーツは同梱しない。XPS の構造としては妥当)
 *   - XML の特殊文字はエスケープする
 */
import type { Workbook } from './workbook.ts';
/**
 * シートを XPS にして返す。
 *
 * @param workbook 対象のワークブック
 * @param options.sheet 出力するシート名 (省略時は先頭シート)
 * @param options.landscape 横向きにする場合 true
 * @throws 指定したシートが存在しない場合
 */
export declare function sheetToXps(workbook: Workbook, options?: {
    sheet?: string;
    landscape?: boolean;
}): Buffer;
