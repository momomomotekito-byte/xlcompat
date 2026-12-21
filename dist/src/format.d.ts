/**
 * 数値書式エンジン（Excel 互換の表示文字列生成）。
 *
 *   formatValue(value, formatCode) -> string
 *
 * 対応範囲:
 *  - 数値プレースホルダ 0 # ? / 小数点 / 桁区切り / 末尾カンマのスケーリング
 *  - パーセント % / 指数 (0.00E+00) / 分数 (# ?/?)
 *  - 正;負;ゼロ;テキスト の最大 4 セクション
 *  - リテラル ("$")、\ エスケープ、_ (幅スペース)、* (詰め文字は幅不明のため無視)
 *  - [Red] などの色・[>=100] などの条件は無視（ベストエフォート）
 *  - 日付/時刻 (yyyy yy m mm mmm mmmm d dd ddd dddd h hh m mm s ss AM/PM A/P)
 *  - テキスト書式 @
 *  - General
 *
 * 日付変換は既存の src/functions/date.ts の serialToDate を利用する。
 */
import type { ExcelValue } from './value.ts';
export declare function formatValue(value: ExcelValue, formatCode: string): string;
