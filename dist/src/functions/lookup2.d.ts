/**
 * 検索・参照関数 (第 2 弾): XLOOKUP / XMATCH。
 *
 * lookup_array は 1 次元 (行または列)、return_array は同じ長さの行または列。
 * match_mode: 0=完全一致(既定), -1=完全一致または次に小さい, 1=完全一致または次に大きい, 2=ワイルドカード
 * search_mode: 1=先頭から(既定), -1=末尾から, 2=昇順二分探索, -2=降順二分探索
 */
import { type FunctionImpl } from '../evaluator.ts';
export declare const XLOOKUP: FunctionImpl;
export declare const XMATCH: FunctionImpl;
export declare const LOOKUP2_FUNCTIONS: Record<string, FunctionImpl>;
