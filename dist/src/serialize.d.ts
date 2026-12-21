/**
 * AST (parser.ts の Node) を Excel 数式文字列へ戻すシリアライザ。
 *
 * - 先頭の "=" は付けない（呼び出し側が付ける）。
 * - 演算子の優先順位を考慮し、再パースで同じ AST になる最小限の括弧だけを付ける。
 * - 文字列は "..."、内部の " は "" にエスケープする。
 */
import type { Node } from './parser.ts';
export declare function serializeFormula(node: Node): string;
