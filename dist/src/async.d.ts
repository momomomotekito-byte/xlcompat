/**
 * 非同期 IO の薄いラッパー。
 *
 * パース・評価・シリアライズは同期版の実装をそのまま使い、
 * ファイルの読み書きだけを node:fs/promises で非同期にする。
 */
import type { XlsxWorkbook } from './xlsx.ts';
import type { StreamCell } from './xlsx-stream.ts';
import type { ExcelValue } from './value.ts';
import type { Workbook } from './workbook.ts';
/** xlsx を非同期で読み込む。 */
export declare function readXlsxAsync(path: string): Promise<XlsxWorkbook>;
/** xlsx を非同期で書き出す。 */
export declare function writeXlsxAsync(workbook: Workbook, path: string): Promise<void>;
/**
 * xlsx をストリーミングで読み込む。
 * readXlsxStream 自体は同期実装なので Promise で包むだけ。
 */
export declare function readXlsxStreamAsync(path: string, onCell: (cell: StreamCell) => void): Promise<void>;
/** CSV を非同期で読み込み、ExcelValue の二次元配列を返す。 */
export declare function readCsvAsync(path: string): Promise<ExcelValue[][]>;
/** ExcelValue の二次元配列を CSV として非同期で書き出す。 */
export declare function writeCsvAsync(rows: ExcelValue[][], path: string): Promise<void>;
