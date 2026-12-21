/**
 * シートを日本語対応の PDF (A4) に出力する。
 *
 * 既存の ASCII 版 (src/pdf-export.ts) と同じレイアウト (罫線・改ページ・
 * 数値書式) を使いつつ、TrueType フォントを埋め込んで日本語を描画する。
 *
 * 生成する PDF の構造:
 *   - Catalog / Pages / Page (複数) / Content stream
 *   - Type0 フォント (/F1):
 *       Type0 (/Encoding /Identity-H, /ToUnicode)
 *         -> CIDFontType2 (/CIDToGIDMap /Identity, /W)
 *              -> FontDescriptor (/FontFile2 = 埋め込み TrueType)
 *   - テキストは UTF-16BE の hex 文字列 <....> Tj (グリフ ID を並べる)
 *   - xref テーブル + trailer + %%EOF
 *
 * フォント:
 *   - options.fontPath があればそれを使う (TTF / TTC)。
 *   - 省略時は C:\Windows\Fonts から候補を探す。
 *   - TTC は 'ttcf' ヘッダの先頭フォントオフセットを使い、テーブルを
 *     詰め直して単体 TTF にしてから埋め込む。
 *   - フォントが全く見つからない環境では例外にせず、ASCII 版の
 *     sheetToPdf にフォールバックする。
 *
 * 対応範囲:
 *   - A4 縦 (既定) / 横 (options.landscape)
 *   - 罫線付きの表、行数の多いシートの改ページ (ASCII 版と同じ)
 *   - 数値は formatValue でセルの書式を適用
 *   - cmap の format 4 / 12 (必要なら 0 / 6) を読んで Unicode -> グリフ ID を解決
 *   - /ToUnicode は実際に使ったグリフだけを bfchar で出力
 *   - フォントのサブセット化はしない (全テーブルを埋め込む)
 */
import type { Workbook } from './workbook.ts';
/**
 * シートを日本語対応の A4 PDF にして返す。
 *
 * @param workbook 対象のワークブック
 * @param options.sheet 出力するシート名 (省略時は先頭シート)
 * @param options.fontPath 埋め込む TrueType フォント (TTF / TTC)。省略時は自動探索
 * @param options.landscape 横向きにする場合 true
 * @throws 指定したシートが存在しない場合、明示した fontPath が読めない場合
 */
export declare function sheetToPdfJa(workbook: Workbook, options?: {
    sheet?: string;
    fontPath?: string;
    landscape?: boolean;
}): Buffer;
