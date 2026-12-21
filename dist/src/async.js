/**
 * 非同期 IO の薄いラッパー。
 *
 * パース・評価・シリアライズは同期版の実装をそのまま使い、
 * ファイルの読み書きだけを node:fs/promises で非同期にする。
 */
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname } from 'node:path';
import { readXlsxBuffer } from './xlsx.js';
import { writeXlsxBuffer } from './xlsx-writer.js';
import { readXlsxStream } from './xlsx-stream.js';
import { parseCsv, toCsv } from './csv.js';
/** xlsx を非同期で読み込む。 */
export async function readXlsxAsync(path) {
    const buf = await readFile(path);
    return readXlsxBuffer(buf);
}
/** xlsx を非同期で書き出す。 */
export async function writeXlsxAsync(workbook, path) {
    const buf = writeXlsxBuffer(workbook);
    const dir = dirname(path);
    if (dir !== '' && dir !== '.')
        await mkdir(dir, { recursive: true });
    await writeFile(path, buf);
}
/**
 * xlsx をストリーミングで読み込む。
 * readXlsxStream 自体は同期実装なので Promise で包むだけ。
 */
export async function readXlsxStreamAsync(path, onCell) {
    readXlsxStream(path, onCell);
}
/** CSV を非同期で読み込み、ExcelValue の二次元配列を返す。 */
export async function readCsvAsync(path) {
    const text = await readFile(path, 'utf8');
    return parseCsv(text);
}
/** ExcelValue の二次元配列を CSV として非同期で書き出す。 */
export async function writeCsvAsync(rows, path) {
    await writeFile(path, toCsv(rows), 'utf8');
}
