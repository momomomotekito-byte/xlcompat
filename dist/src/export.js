/**
 * HTML / JSON へのエクスポート。
 *
 * - toHtml: シートを HTML の <table> (または <tr>/<td> のみ) にする
 * - toJson: シートごとに { "Sheet1": { "A1": 1, ... }, ... } の JSON 文字列にする
 *
 * どちらも複数シートを扱える。
 */
import { parseRef } from './sheet.js';
import { toText, XlError } from './value.js';
/** HTML の特殊文字をエスケープする。 */
export function escapeHtml(text) {
    return text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}
/** 値に応じた CSS クラス名。 */
function classOf(value) {
    if (typeof value === 'number')
        return 'num';
    if (typeof value === 'string')
        return 'str';
    if (typeof value === 'boolean')
        return 'bool';
    if (value instanceof XlError)
        return 'err';
    return 'str';
}
/** 出力対象のシートを決める (見つからなければ空)。 */
function selectSheets(workbook, name) {
    if (name !== undefined) {
        const sheet = workbook.getSheet(name);
        return sheet ? [sheet] : [];
    }
    const out = [];
    for (const sheetName of workbook.sheetNames()) {
        const sheet = workbook.getSheet(sheetName);
        if (sheet)
            out.push(sheet);
    }
    return out;
}
/**
 * シートの <tr> 群を作る。
 * 空セルは出力しないが、列位置がずれないよう手前の空きを空の <td></td> で埋める。
 */
function renderRows(sheet) {
    const rows = new Map();
    for (const [ref, value] of sheet.cellEntries()) {
        if (value === null)
            continue;
        const { col, row } = parseRef(ref);
        const list = rows.get(row);
        if (list)
            list.push({ col, value });
        else
            rows.set(row, [{ col, value }]);
    }
    let html = '';
    for (const row of [...rows.keys()].sort((a, b) => a - b)) {
        const cells = rows.get(row).sort((a, b) => a.col - b.col);
        let cursor = 0;
        html += '<tr>';
        for (const cell of cells) {
            // 空セル分は位置合わせのための空 <td> を入れる
            while (cursor < cell.col) {
                html += '<td></td>';
                cursor++;
            }
            html += `<td class="${classOf(cell.value)}">${escapeHtml(toText(cell.value))}</td>`;
            cursor = cell.col + 1;
        }
        html += '</tr>\n';
    }
    return html;
}
/**
 * ワークブックを HTML にする。
 * table が true (既定) なら DOCTYPE / head / body とシート見出し (<h2>) を付け、
 * false なら <tr>/<td> のみを返す。
 */
export function toHtml(workbook, options = {}) {
    const sheets = selectSheets(workbook, options.sheet);
    const table = options.table !== false;
    if (!table) {
        return sheets.map((sheet) => renderRows(sheet)).join('');
    }
    const title = sheets.length === 1 ? sheets[0].name : 'Workbook';
    let html = '<!DOCTYPE html>\n' +
        '<html>\n' +
        '<head>\n' +
        '<meta charset="utf-8">\n' +
        `<title>${escapeHtml(title)}</title>\n` +
        '</head>\n' +
        '<body>\n';
    for (const sheet of sheets) {
        html += `<h2>${escapeHtml(sheet.name)}</h2>\n`;
        html += '<table>\n';
        html += renderRows(sheet);
        html += '</table>\n';
    }
    html += '</body>\n</html>';
    return html;
}
/** JSON に載せる値 (エラーはコード文字列、空セルは呼び出し側で除外)。 */
function jsonValue(value) {
    if (value instanceof XlError)
        return value.code;
    return value;
}
/**
 * ワークブックを JSON 文字列にする。
 * { "Sheet1": { "A1": 1, "B2": "text" }, ... } の形で、空セルは省略する。
 */
export function toJson(workbook, options = {}) {
    const result = {};
    for (const sheet of selectSheets(workbook, options.sheet)) {
        const cells = {};
        for (const [ref, value] of sheet.cellEntries()) {
            if (value === null)
                continue;
            cells[ref] = jsonValue(value);
        }
        result[sheet.name] = cells;
    }
    return JSON.stringify(result, null, options.pretty ? 2 : undefined);
}
