/**
 * 文字列関数の補完モジュール (text.ts / text2.ts をさらに拡張する)。
 *
 *  - ASC / JIS(DBCS): 全角・半角の英数字・記号変換
 *  - PHONETIC: フリガナ (ふりがな情報は持てないので簡易実装)
 *  - REGEXTEST / REGEXEXTRACT / REGEXREPLACE: 正規表現関数
 *  - ENCODEURL: URL エンコード
 *  - NUMBERSTRING: 漢数字表記 (Excel 日本語版)
 *  - YEN: 円記号付き書式
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const ASC: FunctionImpl;
export declare const JIS: FunctionImpl;
/** DBCS は JIS の別名。 */
export declare const DBCS: FunctionImpl;
/**
 * PHONETIC: セルのフリガナ。
 * ふりがな情報 (ルビ) は値モデルに持てないため、数値は文字列化し、
 * 文字列 (漢字など) はそのまま返す。空セルは ""。
 */
export declare const PHONETIC: FunctionImpl;
export declare const REGEXTEST: FunctionImpl;
export declare const REGEXEXTRACT: FunctionImpl;
/**
 * REGEXREPLACE(text, pattern, replacement, [occurrence])
 * occurrence: 省略/0=すべて、正=先頭から n 番目、負=末尾から n 番目。
 */
export declare const REGEXREPLACE: FunctionImpl;
/**
 * ENCODEURL: URL エンコード。
 * encodeURIComponent は !'()* を残すが、Excel はこれらも %XX にする。
 */
export declare const ENCODEURL: FunctionImpl;
export declare const NUMBERSTRING: FunctionImpl;
export declare const YEN: FunctionImpl;
export declare const BAHTTEXT: FunctionImpl;
export declare const TEXT3_FUNCTIONS: Record<string, FunctionImpl>;
