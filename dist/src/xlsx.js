/**
 * 最小限の .xlsx (OOXML) リーダー。
 *
 * - ZIP は Node の zlib (inflateRaw) だけで展開する
 * - XML はこの用途に必要な範囲だけの簡易パーサで読む
 * - 最初のシートのセル値と数式を取り出す
 *
 * 外部依存なし。
 */
import { inflateRawSync } from 'node:zlib';
import { readFileSync } from 'node:fs';
import { Sheet, formatRef } from './sheet.js';
import { Workbook } from './workbook.js';
import { parseErrorLiteral } from './value.js';
import { parseChart } from './chart.js';
import { parsePivotTable } from './pivot.js';
export function readZip(buf) {
    // End of Central Directory (EOCD) を後ろから探す
    let eocd = -1;
    for (let i = buf.length - 22; i >= 0; i--) {
        if (buf.readUInt32LE(i) === 0x06054b50) {
            eocd = i;
            break;
        }
    }
    if (eocd < 0)
        throw new Error('ZIP: EOCD not found');
    const entryCount = buf.readUInt16LE(eocd + 10);
    let off = buf.readUInt32LE(eocd + 16);
    const entries = new Map();
    for (let i = 0; i < entryCount; i++) {
        if (buf.readUInt32LE(off) !== 0x02014b50)
            throw new Error('ZIP: bad central directory');
        const method = buf.readUInt16LE(off + 10);
        const compressedSize = buf.readUInt32LE(off + 20);
        const nameLen = buf.readUInt16LE(off + 28);
        const extraLen = buf.readUInt16LE(off + 30);
        const commentLen = buf.readUInt16LE(off + 32);
        const localOffset = buf.readUInt32LE(off + 42);
        const name = buf.toString('utf8', off + 46, off + 46 + nameLen);
        entries.set(name, { name, method, compressedSize, localOffset });
        off += 46 + nameLen + extraLen + commentLen;
    }
    const out = new Map();
    for (const [name, e] of entries) {
        const lh = e.localOffset;
        if (buf.readUInt32LE(lh) !== 0x04034b50)
            throw new Error('ZIP: bad local header');
        const nameLen = buf.readUInt16LE(lh + 26);
        const extraLen = buf.readUInt16LE(lh + 28);
        const dataStart = lh + 30 + nameLen + extraLen;
        const raw = buf.subarray(dataStart, dataStart + e.compressedSize);
        out.set(name, e.method === 0 ? Buffer.from(raw) : inflateRawSync(raw));
    }
    return out;
}
function decodeEntities(s) {
    return s.replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, (m, e) => {
        switch (e) {
            case 'amp': return '&';
            case 'lt': return '<';
            case 'gt': return '>';
            case 'quot': return '"';
            case 'apos': return "'";
        }
        if (e.startsWith('#x'))
            return String.fromCodePoint(parseInt(e.slice(2), 16));
        if (e.startsWith('#'))
            return String.fromCodePoint(parseInt(e.slice(1), 10));
        return m;
    });
}
export function parseXml(text) {
    let i = 0;
    const n = text.length;
    function skipMisc() {
        for (;;) {
            while (i < n && /\s/.test(text[i]))
                i++;
            if (text.startsWith('<?', i)) {
                const j = text.indexOf('?>', i);
                i = j < 0 ? n : j + 2;
            }
            else if (text.startsWith('<!--', i)) {
                const j = text.indexOf('-->', i);
                i = j < 0 ? n : j + 3;
            }
            else if (text.startsWith('<!', i)) {
                const j = text.indexOf('>', i);
                i = j < 0 ? n : j + 1;
            }
            else {
                return;
            }
        }
    }
    function parseElement() {
        if (text[i] !== '<')
            throw new Error(`XML: expected '<' at ${i}`);
        i++;
        const nameStart = i;
        while (i < n && !/[\s/>]/.test(text[i]))
            i++;
        const name = text.slice(nameStart, i);
        const attrs = {};
        for (;;) {
            while (i < n && /\s/.test(text[i]))
                i++;
            if (text[i] === '/' || text[i] === '>')
                break;
            const attrStart = i;
            while (i < n && !/[\s=]/.test(text[i]))
                i++;
            const attrName = text.slice(attrStart, i);
            while (i < n && /\s/.test(text[i]))
                i++;
            if (text[i] !== '=')
                throw new Error(`XML: expected '=' after attribute ${attrName}`);
            i++;
            while (i < n && /\s/.test(text[i]))
                i++;
            const quote = text[i];
            if (quote !== '"' && quote !== "'")
                throw new Error('XML: expected quote around attribute value');
            i++;
            const valStart = i;
            while (i < n && text[i] !== quote)
                i++;
            attrs[attrName] = decodeEntities(text.slice(valStart, i));
            i++;
        }
        const children = [];
        if (text[i] === '/') {
            i += 2; // '/>'
            return { name, attrs, children };
        }
        i++; // '>'
        for (;;) {
            if (i >= n)
                throw new Error(`XML: unexpected EOF inside <${name}>`);
            if (text.startsWith('</', i)) {
                i += 2;
                const closeStart = i;
                while (i < n && text[i] !== '>')
                    i++;
                const closeName = text.slice(closeStart, i).trim();
                if (closeName !== name)
                    throw new Error(`XML: </${closeName}> does not close <${name}>`);
                i++;
                return { name, attrs, children };
            }
            if (text.startsWith('<!--', i)) {
                const j = text.indexOf('-->', i);
                i = j < 0 ? n : j + 3;
                continue;
            }
            if (text.startsWith('<![CDATA[', i)) {
                const j = text.indexOf(']]>', i);
                children.push(text.slice(i + 9, j));
                i = j + 3;
                continue;
            }
            if (text[i] === '<') {
                children.push(parseElement());
                continue;
            }
            const textStart = i;
            while (i < n && text[i] !== '<')
                i++;
            children.push(decodeEntities(text.slice(textStart, i)));
        }
    }
    skipMisc();
    return parseElement();
}
function childElements(el, name) {
    const out = [];
    for (const c of el.children) {
        if (typeof c !== 'string' && (name === undefined || c.name === name))
            out.push(c);
    }
    return out;
}
function collectElements(el, name) {
    const out = [];
    for (const c of el.children) {
        if (typeof c === 'string')
            continue;
        if (c.name === name)
            out.push(c);
        out.push(...collectElements(c, name));
    }
    return out;
}
function textContent(el) {
    let out = '';
    for (const c of el.children)
        out += typeof c === 'string' ? c : textContent(c);
    return out;
}
/** パーツの関係ファイル (xl/worksheets/sheet1.xml -> xl/worksheets/_rels/sheet1.xml.rels)。 */
function relsPathForPart(part) {
    const slash = part.lastIndexOf('/');
    return `${part.slice(0, slash)}/_rels/${part.slice(slash + 1)}.rels`;
}
/** 関係ファイル内の相対 Target を、ZIP 内の絶対パスへ解決する。 */
function resolvePartPath(sourcePart, target) {
    if (target.startsWith('/'))
        return target.slice(1);
    const slash = sourcePart.lastIndexOf('/');
    const raw = `${sourcePart.slice(0, slash + 1)}${target}`;
    const segments = [];
    for (const segment of raw.split('/')) {
        if (segment === '' || segment === '.')
            continue;
        if (segment === '..')
            segments.pop();
        else
            segments.push(segment);
    }
    return segments.join('/');
}
function countAttr(value, fallback) {
    if (value === undefined)
        return fallback;
    const n = Number(value);
    return Number.isFinite(n) && n >= 0 ? Math.floor(n) : fallback;
}
/** xl/tables/tableN.xml を TableDefinition に変換する。 */
function parseTableXml(xml, sheetName) {
    const root = parseXml(xml);
    const name = root.attrs.name ?? root.attrs.displayName;
    const ref = root.attrs.ref;
    if (!name || !ref)
        return undefined;
    const columns = [];
    const tableColumns = childElements(root, 'tableColumns')[0];
    if (tableColumns) {
        for (const column of childElements(tableColumns, 'tableColumn')) {
            if (column.attrs.name !== undefined)
                columns.push(column.attrs.name);
        }
    }
    return {
        name,
        displayName: root.attrs.displayName ?? name,
        ref,
        headerRowCount: countAttr(root.attrs.headerRowCount, 1),
        totalsRowCount: countAttr(root.attrs.totalsRowCount, 0),
        columns,
        sheet: sheetName,
    };
}
/** シートの関係ファイルからテーブルを読み、Workbook に登録する。 */
function readSheetTables(zip, sheetPart, sheetName, workbook) {
    const relsBuf = zip.get(relsPathForPart(sheetPart));
    if (!relsBuf)
        return;
    const rels = parseXml(relsBuf.toString('utf8'));
    for (const rel of childElements(rels, 'Relationship')) {
        const type = rel.attrs.Type ?? '';
        const target = rel.attrs.Target;
        if (!target || !type.endsWith('/table'))
            continue;
        const tablePart = resolvePartPath(sheetPart, target);
        const tableBuf = zip.get(tablePart);
        if (!tableBuf)
            continue;
        const def = parseTableXml(tableBuf.toString('utf8'), sheetName);
        if (def)
            workbook.addTable(def);
    }
}
/** <si> 内の <r> (部分書式) を RichTextRun に変換する。通常の <t> は 1 run として扱う。 */
function parseSharedStringRuns(si) {
    const runEls = childElements(si, 'r');
    if (runEls.length === 0) {
        const textEls = childElements(si, 't');
        if (textEls.length === 0)
            return undefined;
        return [{ text: textEls.map(textContent).join('') }];
    }
    const runs = [];
    for (const r of runEls) {
        const run = { text: childElements(r, 't').map(textContent).join('') };
        const rPr = childElements(r, 'rPr')[0];
        if (rPr) {
            if (childElements(rPr, 'b').length > 0)
                run.bold = true;
            if (childElements(rPr, 'i').length > 0)
                run.italic = true;
            if (childElements(rPr, 'u').length > 0)
                run.underline = true;
            const sz = childElements(rPr, 'sz')[0];
            if (sz?.attrs.val !== undefined) {
                const size = Number(sz.attrs.val);
                if (Number.isFinite(size))
                    run.size = size;
            }
            const color = childElements(rPr, 'color')[0];
            if (color?.attrs.rgb !== undefined) {
                const rgb = color.attrs.rgb;
                run.color = (rgb.length === 8 ? rgb.slice(2) : rgb).toUpperCase();
            }
            const font = childElements(rPr, 'rFont')[0];
            if (font?.attrs.val !== undefined)
                run.font = font.attrs.val;
        }
        runs.push(run);
    }
    return runs;
}
export function readXlsx(path) {
    return readXlsxBuffer(readFileSync(path));
}
export function readXlsxBuffer(buf) {
    const zip = readZip(buf);
    const workbookXml = zip.get('xl/workbook.xml');
    if (!workbookXml)
        throw new Error('xlsx: xl/workbook.xml not found');
    const sharedXml = zip.get('xl/sharedStrings.xml');
    const relsXml = zip.get('xl/_rels/workbook.xml.rels');
    // sharedStrings
    const shared = [];
    const sharedRuns = [];
    if (sharedXml) {
        const root = parseXml(sharedXml.toString('utf8'));
        for (const si of childElements(root, 'si')) {
            const runs = parseSharedStringRuns(si);
            if (runs !== undefined) {
                shared.push(runs.map((run) => run.text).join(''));
                sharedRuns.push(runs);
            }
            else {
                let s = '';
                for (const t of collectElements(si, 't'))
                    s += textContent(t);
                shared.push(s);
                sharedRuns.push(undefined);
            }
        }
    }
    // ブック全体
    const wbEl = parseXml(workbookXml.toString('utf8'));
    const workbook = new Workbook();
    const wbPr = childElements(wbEl, 'workbookPr')[0];
    if (wbPr && (wbPr.attrs.date1904 === '1' || wbPr.attrs.date1904 === 'true')) {
        workbook.date1904 = true;
    }
    // テーマ (xl/theme/theme1.xml) は文字列のまま保持する。
    const themeBuf = zip.get('xl/theme/theme1.xml');
    if (themeBuf)
        workbook.setTheme(themeBuf.toString('utf8'));
    // アクティブシート (bookViews/workbookView activeTab)
    const bookViews = childElements(wbEl, 'bookViews')[0];
    const workbookView = bookViews === undefined ? undefined : childElements(bookViews, 'workbookView')[0];
    const activeTab = workbookView === undefined ? NaN : Number(workbookView.attrs.activeTab);
    // マクロ (VBA プロジェクト) は .xlsm の xl/vbaProject.bin に入る。
    const vbaBuf = zip.get('xl/vbaProject.bin');
    const vbaProject = vbaBuf === undefined ? undefined : Buffer.from(vbaBuf);
    if (vbaProject !== undefined)
        workbook.setVbaProject(vbaProject);
    // 名前付き範囲
    const printAreaEntries = [];
    const definedNames = childElements(wbEl, 'definedNames')[0];
    if (definedNames) {
        for (const dn of childElements(definedNames, 'definedName')) {
            const name = dn.attrs.name;
            if (!name)
                continue;
            if (name === '_xlnm.Print_Area') {
                const localSheetId = dn.attrs.localSheetId === undefined ? undefined : Number(dn.attrs.localSheetId);
                printAreaEntries.push({
                    ref: textContent(dn),
                    localSheetId: Number.isInteger(localSheetId) ? localSheetId : undefined,
                });
                continue;
            }
            // _xlnm.* は Excel の内部名 (印刷範囲など) なので通常の名前として扱わない。
            if (name.startsWith('_xlnm.'))
                continue;
            const hidden = dn.attrs.hidden === '1' || dn.attrs.hidden === 'true';
            if (!hidden)
                workbook.setName(name, textContent(dn));
        }
    }
    // 関係 (rId -> シートパス)
    const relTargets = new Map();
    if (relsXml) {
        const rels = parseXml(relsXml.toString('utf8'));
        for (const rel of childElements(rels, 'Relationship')) {
            if (rel.attrs.Id && rel.attrs.Target) {
                relTargets.set(rel.attrs.Id, rel.attrs.Target.replace(/^\//, '').replace(/^xl\//, ''));
            }
        }
    }
    const sheetsEl = childElements(wbEl, 'sheets')[0];
    if (!sheetsEl)
        throw new Error('xlsx: no sheets');
    let firstSheet;
    const firstFormulas = new Map();
    const styleIds = new Map();
    for (const sheetEl of childElements(sheetsEl, 'sheet')) {
        const name = sheetEl.attrs.name ?? 'Sheet1';
        const rid = sheetEl.attrs['r:id'] ?? '';
        const target = relTargets.get(rid) ?? 'worksheets/sheet1.xml';
        const sheetXml = zip.get(`xl/${target}`);
        if (!sheetXml)
            continue;
        const sheet = new Sheet(name);
        const sheetRels = readSheetRels(zip, target);
        readSheetXml(sheetXml, sheet, shared, sharedRuns, styleIds, sheetRels);
        readSheetComments(zip, sheetRels, sheet);
        readSheetObjects(zip, sheetRels, workbook, sheet.name);
        if (sheetEl.attrs.state === 'hidden' || sheetEl.attrs.state === 'veryHidden') {
            sheet.setHidden(true);
        }
        workbook.addExistingSheet(sheet);
        readSheetTables(zip, `xl/${target}`, sheet.name, workbook);
        if (!firstSheet) {
            firstSheet = sheet;
            for (const [r, f] of sheet.formulaEntries())
                firstFormulas.set(r, f);
        }
    }
    if (!firstSheet)
        throw new Error('xlsx: no readable sheets');
    const sheetOrder = workbook.sheetNames();
    if (Number.isInteger(activeTab) && activeTab >= 0 && activeTab < sheetOrder.length) {
        workbook.setActiveSheet(sheetOrder[activeTab]);
    }
    // 印刷範囲 (definedName _xlnm.Print_Area) を各シートへ反映する。
    for (const entry of printAreaEntries) {
        let sheetName;
        if (entry.localSheetId !== undefined && sheetOrder[entry.localSheetId] !== undefined) {
            sheetName = sheetOrder[entry.localSheetId];
        }
        else {
            const bang = entry.ref.lastIndexOf('!');
            if (bang >= 0) {
                sheetName = entry.ref
                    .slice(0, bang)
                    .replace(/^'/, '')
                    .replace(/'$/, '')
                    .replace(/''/g, "'");
            }
        }
        const target = sheetName === undefined ? undefined : workbook.getSheet(sheetName);
        if (target === undefined)
            continue;
        const range = entry.ref.slice(entry.ref.lastIndexOf('!') + 1);
        target.setPageSetup({ printArea: range });
    }
    const properties = readDocumentProperties(zip);
    if (Object.keys(properties).length > 0)
        workbook.setProperties(properties);
    // ピボットテーブルはシート rels に載らないことがあるので、パッケージ全体から拾う
    for (const [partName, partData] of zip) {
        if (!/^xl\/pivotTables\/pivotTable\d+\.xml$/.test(partName))
            continue;
        const def = parsePivotTable(partData.toString('utf8'));
        if (def)
            workbook.addPivot(def);
    }
    return { workbook, sheet: firstSheet, formulas: firstFormulas, styleIds, vbaProject };
}
/** docProps/core.xml と docProps/app.xml を読み取る。無ければ空。 */
function readDocumentProperties(zip) {
    const props = {};
    const coreBuf = zip.get('docProps/core.xml');
    if (coreBuf) {
        const root = parseXml(coreBuf.toString('utf8'));
        for (const el of childElements(root)) {
            const local = el.name.includes(':') ? el.name.slice(el.name.indexOf(':') + 1) : el.name;
            const value = textContent(el);
            switch (local) {
                case 'title':
                    props.title = value;
                    break;
                case 'subject':
                    props.subject = value;
                    break;
                case 'creator':
                    props.creator = value;
                    break;
                case 'keywords':
                    props.keywords = value;
                    break;
                case 'description':
                    props.description = value;
                    break;
                case 'lastModifiedBy':
                    props.lastModifiedBy = value;
                    break;
                case 'category':
                    props.category = value;
                    break;
                case 'created': {
                    const date = new Date(value);
                    if (!Number.isNaN(date.getTime()))
                        props.created = date;
                    break;
                }
                case 'modified': {
                    const date = new Date(value);
                    if (!Number.isNaN(date.getTime()))
                        props.modified = date;
                    break;
                }
            }
        }
    }
    const appBuf = zip.get('docProps/app.xml');
    if (appBuf) {
        const root = parseXml(appBuf.toString('utf8'));
        for (const el of childElements(root)) {
            const local = el.name.includes(':') ? el.name.slice(el.name.indexOf(':') + 1) : el.name;
            const value = textContent(el);
            if (local === 'Company')
                props.company = value;
            else if (local === 'Manager')
                props.manager = value;
        }
    }
    return props;
}
/** 1 シート分の XML を読み、セル値と数式、シートメタデータを Sheet に詰める。 */
function readSheetXml(xml, sheet, shared, sharedRuns, styleIds, rels) {
    const root = parseXml(xml.toString('utf8'));
    // 列幅 (<cols><col min max width>)
    const colsEl = childElements(root, 'cols')[0];
    if (colsEl) {
        for (const col of childElements(colsEl, 'col')) {
            const min = countAttr(col.attrs.min, 1);
            const max = countAttr(col.attrs.max, min);
            const lo = Math.max(1, min);
            const hi = Math.max(lo, max);
            const width = Number(col.attrs.width);
            const hidden = col.attrs.hidden === '1' || col.attrs.hidden === 'true';
            for (let c = lo; c <= hi; c++) {
                if (Number.isFinite(width))
                    sheet.setColumnWidth(c - 1, width);
                if (hidden)
                    sheet.setColumnHidden(c - 1, true);
            }
        }
    }
    const sheetData = childElements(root, 'sheetData')[0];
    if (sheetData) {
        let rowPos = 0;
        for (const row of childElements(sheetData, 'row')) {
            rowPos++;
            const rowNumber = row.attrs.r === undefined ? rowPos : Number(row.attrs.r);
            if (Number.isFinite(rowNumber) && rowNumber >= 1) {
                const ht = Number(row.attrs.ht);
                if (row.attrs.ht !== undefined && row.attrs.ht !== '' && Number.isFinite(ht)) {
                    sheet.setRowHeight(rowNumber - 1, ht);
                }
                if (row.attrs.hidden === '1' || row.attrs.hidden === 'true') {
                    sheet.setRowHidden(rowNumber - 1, true);
                }
                const outline = Number(row.attrs.outlineLevel);
                if (Number.isInteger(outline) && outline > 0) {
                    sheet.setRowOutlineLevel(rowNumber - 1, Math.min(7, outline));
                }
            }
            for (const c of childElements(row, 'c')) {
                const ref = c.attrs.r;
                if (!ref)
                    continue;
                const fEl = childElements(c, 'f')[0];
                const vEl = childElements(c, 'v')[0];
                const t = c.attrs.t;
                if (c.attrs.s !== undefined) {
                    const sid = Number(c.attrs.s);
                    if (Number.isFinite(sid))
                        styleIds.set(`${sheet.name}!${ref.toUpperCase()}`, sid);
                }
                if (fEl)
                    sheet.setFormula(ref, '=' + textContent(fEl));
                let value = null;
                let richRuns;
                if (t === 'inlineStr') {
                    const is = childElements(c, 'is')[0];
                    value = is ? textContent(is) : '';
                }
                else if (vEl) {
                    const raw = textContent(vEl);
                    if (t === 's') {
                        const index = Number(raw);
                        value = shared[index] ?? '';
                        richRuns = sharedRuns[index];
                    }
                    else if (t === 'str')
                        value = raw;
                    else if (t === 'b')
                        value = raw === '1';
                    else if (t === 'e')
                        value = parseErrorLiteral(raw);
                    else
                        value = raw === '' ? null : Number(raw);
                }
                sheet.set(ref, value);
                if (richRuns !== undefined)
                    sheet.setRichText(ref, richRuns);
            }
        }
    }
    // 結合セル (<mergeCells><mergeCell ref="A1:B2"/></mergeCells>)
    const mergeCellsEl = childElements(root, 'mergeCells')[0];
    if (mergeCellsEl) {
        for (const mergeCell of childElements(mergeCellsEl, 'mergeCell')) {
            const ref = mergeCell.attrs.ref;
            if (!ref)
                continue;
            const [from, to] = ref.split(':');
            if (from !== undefined && to !== undefined && from !== '' && to !== '') {
                sheet.addMergedRange(from, to);
            }
        }
    }
    // オートフィルタ (<autoFilter ref="A1:C3"/>)
    const autoFilterEl = childElements(root, 'autoFilter')[0];
    if (autoFilterEl?.attrs.ref !== undefined) {
        sheet.setAutoFilter(autoFilterEl.attrs.ref);
    }
    // タブ色 (<sheetPr><tabColor rgb="FFRRGGBB"/></sheetPr>)
    const sheetPr = childElements(root, 'sheetPr')[0];
    const tabColor = sheetPr === undefined ? undefined : childElements(sheetPr, 'tabColor')[0];
    if (tabColor?.attrs.rgb !== undefined) {
        const rgb = tabColor.attrs.rgb;
        const hex = rgb.length === 8 ? rgb.slice(2) : rgb;
        try {
            sheet.setTabColor(hex);
        }
        catch {
            // 不正な色は無視する。
        }
    }
    // 固定ペイン (<sheetView><pane xSplit ySplit topLeftCell ... state="frozen"/>)
    const sheetViews = childElements(root, 'sheetViews')[0];
    const sheetView = sheetViews === undefined ? undefined : childElements(sheetViews, 'sheetView')[0];
    const pane = sheetView === undefined ? undefined : childElements(sheetView, 'pane')[0];
    if (pane !== undefined) {
        let ref = pane.attrs.topLeftCell;
        if (ref === undefined) {
            const xSplit = Number(pane.attrs.xSplit);
            const ySplit = Number(pane.attrs.ySplit);
            if (Number.isFinite(xSplit) && Number.isFinite(ySplit)) {
                ref = formatRef(Math.max(0, xSplit), Math.max(0, ySplit));
            }
        }
        if (ref !== undefined) {
            try {
                sheet.setFreezePanes(ref);
            }
            catch {
                // 不正な参照は無視する。
            }
        }
    }
    // ページ設定 (<pageSetup orientation paperSize fitToWidth/>)
    const pageSetupEl = childElements(root, 'pageSetup')[0];
    if (pageSetupEl !== undefined) {
        const setup = {};
        const orientation = pageSetupEl.attrs.orientation;
        if (orientation === 'portrait' || orientation === 'landscape')
            setup.orientation = orientation;
        const paperSize = Number(pageSetupEl.attrs.paperSize);
        if (Number.isInteger(paperSize) && paperSize > 0)
            setup.paperSize = paperSize;
        const fitToWidth = Number(pageSetupEl.attrs.fitToWidth);
        if (Number.isInteger(fitToWidth) && fitToWidth >= 0)
            setup.fitToWidth = fitToWidth;
        sheet.setPageSetup(setup);
    }
    // 条件付き書式
    for (const block of childElements(root, 'conditionalFormatting')) {
        const sqref = block.attrs.sqref ?? '';
        for (const rule of childElements(block, 'cfRule')) {
            sheet.addConditionalFormat({
                sqref,
                type: rule.attrs.type ?? '',
                operator: rule.attrs.operator,
                formulas: childElements(rule, 'formula').map((f) => textContent(f)),
                priority: Number(rule.attrs.priority ?? 0),
                dxfId: rule.attrs.dxfId === undefined ? undefined : Number(rule.attrs.dxfId),
            });
        }
    }
    // データ検証
    const dvEl = childElements(root, 'dataValidations')[0];
    if (dvEl) {
        for (const d of childElements(dvEl, 'dataValidation')) {
            const f1 = childElements(d, 'formula1')[0];
            const f2 = childElements(d, 'formula2')[0];
            sheet.addDataValidation({
                sqref: d.attrs.sqref ?? '',
                type: d.attrs.type ?? 'none',
                operator: d.attrs.operator,
                formula1: f1 ? textContent(f1) : undefined,
                formula2: f2 ? textContent(f2) : undefined,
                allowBlank: d.attrs.allowBlank === '1' || d.attrs.allowBlank === 'true',
                error: d.attrs.error,
                prompt: d.attrs.prompt,
            });
        }
    }
    // シート保護
    const protEl = childElements(root, 'sheetProtection')[0];
    if (protEl !== undefined) {
        sheet.setProtection({
            sheet: protEl.attrs.sheet === '1' || protEl.attrs.sheet === 'true',
            passwordHash: protEl.attrs.password,
        });
    }
    // ハイパーリンク
    const linksEl = childElements(root, 'hyperlinks')[0];
    if (linksEl) {
        for (const h of childElements(linksEl, 'hyperlink')) {
            const ref = h.attrs.ref;
            if (!ref)
                continue;
            const rid = h.attrs['r:id'];
            const location = h.attrs.location;
            const target = location !== undefined ? `#${location}` : (rid !== undefined ? (rels.get(rid) ?? '') : '');
            sheet.addHyperlink(h.attrs.display === undefined ? { ref, target } : { ref, target, display: h.attrs.display });
        }
    }
}
/** シートのリレーション (rId -> パッケージ内パス) */
function readSheetRels(zip, sheetTarget) {
    const out = new Map();
    const base = sheetTarget.split('/').pop();
    const relsBuf = zip.get(`xl/worksheets/_rels/${base}.rels`);
    if (!relsBuf)
        return out;
    const root = parseXml(relsBuf.toString('utf8'));
    for (const rel of childElements(root, 'Relationship')) {
        const id = rel.attrs.Id;
        const target = rel.attrs.Target;
        if (!id || !target)
            continue;
        // 外部リンク (URL) はパッケージ内パスとして解決しない
        const isExternal = rel.attrs.TargetMode === 'External' || /^[a-z][a-z0-9+.-]*:\/\//i.test(target);
        out.set(id, isExternal ? target : resolvePart(target));
    }
    return out;
}
/** "xl/worksheets/" を基準に ../ を解決する */
function resolvePart(target, base = ['xl', 'worksheets']) {
    if (target.startsWith('/'))
        return target.slice(1);
    const parts = [...base];
    for (const p of target.split('/')) {
        if (p === '..')
            parts.pop();
        else if (p !== '.' && p !== '')
            parts.push(p);
    }
    return parts.join('/');
}
/** drawing / pivotTable パーツから埋め込みオブジェクトを復元する */
function readSheetObjects(zip, rels, workbook, sheetName) {
    for (const target of rels.values()) {
        const base = target.split('/').pop() ?? '';
        const buf = zip.get(target);
        if (!buf)
            continue;
        if (base.startsWith('pivotTable') && base.endsWith('.xml')) {
            const def = parsePivotTable(buf.toString('utf8'));
            if (def)
                workbook.addPivot(def);
            continue;
        }
        if (base.startsWith('drawing') && base.endsWith('.xml')) {
            readDrawing(zip, target, buf, workbook, sheetName);
        }
    }
}
function readDrawing(zip, drawingPath, buf, workbook, sheetName) {
    const root = parseXml(buf.toString('utf8'));
    // 名前空間プレフィックス (xdr:, a:, c:) を無視してローカル名で照合する
    const kids = (el, local) => {
        if (!el)
            return [];
        const out = [];
        for (const c of el.children) {
            if (typeof c === 'string')
                continue;
            if (c.name === local || c.name.endsWith(':' + local))
                out.push(c);
        }
        return out;
    };
    const descendants = (el, local) => {
        const out = [];
        for (const c of el.children) {
            if (typeof c === 'string')
                continue;
            if (c.name === local || c.name.endsWith(':' + local))
                out.push(c);
            out.push(...descendants(c, local));
        }
        return out;
    };
    // drawing のリレーション (rId -> パス)
    const rels = new Map();
    const baseName = drawingPath.split('/').pop();
    const relBuf = zip.get(`xl/drawings/_rels/${baseName}.rels`);
    if (relBuf) {
        const relRoot = parseXml(relBuf.toString('utf8'));
        for (const rel of kids(relRoot, 'Relationship')) {
            const id = rel.attrs.Id;
            const target = rel.attrs.Target;
            if (id && target)
                rels.set(id, resolvePart(target, ['xl', 'drawings']));
        }
    }
    const num = (anchor, tag) => {
        const el = kids(anchor, tag)[0];
        return el ? Number(textContent(el)) : 0;
    };
    for (const anchor of kids(root, 'twoCellAnchor')) {
        const from = kids(anchor, 'from')[0];
        const to = kids(anchor, 'to')[0];
        const box = {
            fromCol: num(from, 'col'),
            fromRow: num(from, 'row'),
            toCol: num(to, 'col'),
            toRow: num(to, 'row'),
        };
        // 画像
        const pic = kids(anchor, 'pic')[0];
        if (pic) {
            const blip = descendants(pic, 'blip')[0];
            const embed = blip?.attrs['r:embed'];
            const target = embed ? rels.get(embed) : undefined;
            const media = target ? zip.get(target) : undefined;
            if (media && target) {
                const lower = target.toLowerCase();
                const ext = lower.endsWith('.gif') ? 'gif' : lower.endsWith('.jpg') || lower.endsWith('.jpeg') ? 'jpeg' : 'png';
                const image = { data: Buffer.from(media), extension: ext, anchor: box, sheet: sheetName };
                workbook.addImage(image);
            }
            continue;
        }
        // 図形
        const sp = kids(anchor, 'sp')[0];
        if (sp) {
            const text = descendants(sp, 't').map((t) => textContent(t)).join('');
            const shape = { text, anchor: box, sheet: sheetName };
            workbook.addShape(shape);
            continue;
        }
        // グラフ
        const chartEl = descendants(anchor, 'chart')[0];
        const chartRid = chartEl?.attrs['r:id'];
        const chartTarget = chartRid ? rels.get(chartRid) : undefined;
        const chartBuf = chartTarget ? zip.get(chartTarget) : undefined;
        if (chartBuf) {
            const def = parseChart(chartBuf.toString('utf8'));
            if (def)
                workbook.addChart(def);
        }
    }
}
/** xl/commentsN.xml を読み、シートにコメントを復元する */
function readSheetComments(zip, rels, sheet) {
    for (const target of rels.values()) {
        const base = target.split('/').pop() ?? '';
        if (!base.startsWith('comments') || !base.endsWith('.xml'))
            continue;
        const buf = zip.get(target);
        if (!buf)
            continue;
        const root = parseXml(buf.toString('utf8'));
        const authorsEl = childElements(root, 'authors')[0];
        const authors = authorsEl ? childElements(authorsEl, 'author').map((a) => textContent(a)) : [];
        const listEl = childElements(root, 'commentList')[0];
        if (!listEl)
            continue;
        for (const c of childElements(listEl, 'comment')) {
            const ref = c.attrs.ref;
            if (!ref)
                continue;
            const authorId = Number(c.attrs.authorId ?? 0);
            sheet.addComment({ ref, author: authors[authorId] ?? '', text: textContent(c) });
        }
    }
}
