/**
 * スタイル情報つきの .xlsx 読み込み。
 *
 * readXlsx のセル値・数式と、styles.xml の書式情報を組み合わせる。
 */
import { readFileSync } from 'node:fs';
import { readXlsxBuffer, readZip } from './xlsx.js';
import { parseStyles } from './styles.js';
export function readStyledXlsx(path) {
    const buf = readFileSync(path);
    const parsed = readXlsxBuffer(buf);
    const zip = readZip(buf);
    const stylesXml = zip.get('xl/styles.xml');
    const styles = stylesXml
        ? parseStyles(stylesXml.toString('utf8'))
        : { styles: [], byId: (_id) => undefined };
    return {
        workbook: parsed.workbook,
        styleOf(sheetName, ref) {
            const key = `${sheetName}!${ref.replace(/\$/g, '').toUpperCase()}`;
            const sheet = parsed.workbook.getSheet(sheetName);
            if (!sheet)
                return undefined;
            // Excel は既定スタイル (0) のセルに s 属性を書かない
            const exists = sheet.get(ref) !== null || sheet.getFormula(ref) !== undefined;
            const sid = parsed.styleIds.get(key) ?? (exists ? 0 : undefined);
            return sid === undefined ? undefined : styles.byId(sid);
        },
    };
}
/**
 * .xlsx の styles.xml を直接読み、セルスタイルの表を返す。
 * セルごとのスタイルは readStyledXlsx の styleOf を使う。
 */
export function readStyles(path) {
    const buf = readFileSync(path);
    const zip = readZip(buf);
    const stylesXml = zip.get('xl/styles.xml');
    if (!stylesXml)
        return { styles: [], byId: () => undefined };
    return parseStyles(stylesXml.toString('utf8'));
}
