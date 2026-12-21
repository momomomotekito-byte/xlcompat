/**
 * ワークブック (複数シート・名前付き範囲・日付システム)。
 */
import { readFileSync } from 'node:fs';
import { extname } from 'node:path';
import { Sheet } from './sheet.js';
import { isValidTableName } from './table.js';
const IMAGE_EXTENSIONS = ['png', 'jpeg', 'gif'];
/** ファイル拡張子 -> 埋め込み画像形式。 */
const IMAGE_EXTENSION_BY_SUFFIX = {
    '.png': 'png',
    '.jpg': 'jpeg',
    '.jpeg': 'jpeg',
    '.gif': 'gif',
};
function cloneProperties(props) {
    const copy = { ...props };
    if (props.created !== undefined)
        copy.created = new Date(props.created.getTime());
    if (props.modified !== undefined)
        copy.modified = new Date(props.modified.getTime());
    return copy;
}
function isNonNegativeInteger(n) {
    return Number.isInteger(n) && n >= 0;
}
function isValidAnchor(a) {
    return (isNonNegativeInteger(a.fromCol) &&
        isNonNegativeInteger(a.fromRow) &&
        isNonNegativeInteger(a.toCol) &&
        isNonNegativeInteger(a.toRow) &&
        a.toCol >= a.fromCol &&
        a.toRow >= a.fromRow);
}
/** "#ff0000" / "FF0000" を "FF0000" に正規化する (不正なら例外)。 */
function normalizeColor(value, label) {
    const raw = value.replace(/^#/, '');
    if (!/^[0-9a-fA-F]{6}$/.test(raw)) {
        throw new Error(`Invalid ${label}: ${value}`);
    }
    return raw.toUpperCase();
}
export class Workbook {
    sheets = new Map();
    names = new Map();
    externalValues = new Map();
    order = [];
    chartDefs = [];
    pivotDefs = [];
    tableDefs = [];
    imageDefs = [];
    shapeDefs = [];
    vbaProjectData;
    properties = {};
    activeSheetOverride;
    themeXml;
    /** 1904 日付システム (Mac 由来の Excel)。既定は false (1900 システム)。 */
    date1904 = false;
    addSheet(name) {
        const sheet = new Sheet(name);
        this.addExistingSheet(sheet);
        return sheet;
    }
    addExistingSheet(sheet) {
        const key = sheet.name.toUpperCase();
        if (!this.sheets.has(key))
            this.order.push(sheet.name);
        this.sheets.set(key, sheet);
    }
    getSheet(name) {
        return this.sheets.get(name.toUpperCase());
    }
    hasSheet(name) {
        return this.sheets.has(name.toUpperCase());
    }
    sheetNames() {
        return [...this.order];
    }
    get activeSheet() {
        const name = this.activeSheetName;
        return name === undefined ? undefined : this.sheets.get(name.toUpperCase());
    }
    /**
     * アクティブシートを名前で指定する (workbook.xml の activeTab)。
     * 存在しないシート名は例外。
     */
    setActiveSheet(name) {
        const sheet = this.getSheet(name);
        if (sheet === undefined)
            throw new Error(`Unknown sheet: ${name}`);
        this.activeSheetOverride = sheet.name;
    }
    /** アクティブシート名。未指定なら先頭シート。 */
    get activeSheetName() {
        if (this.activeSheetOverride !== undefined && this.hasSheet(this.activeSheetOverride)) {
            return this.activeSheetOverride;
        }
        return this.order[0];
    }
    /** ブックのメタデータを設定する (コピーされる)。 */
    setProperties(props) {
        this.properties = cloneProperties(props);
    }
    /** 設定済みのメタデータ (コピー)。 */
    getProperties() {
        return cloneProperties(this.properties);
    }
    /**
     * テーマ (xl/theme/theme1.xml) を文字列として設定する。
     * 内容は解析せずそのまま保持・書き出しする。undefined で解除。
     */
    setTheme(xml) {
        if (xml === undefined) {
            this.themeXml = undefined;
            return;
        }
        if (typeof xml !== 'string' || xml.length === 0) {
            throw new Error('Theme XML must be a non-empty string');
        }
        this.themeXml = xml;
    }
    /** 設定済みのテーマ XML。未設定なら undefined。 */
    getTheme() {
        return this.themeXml;
    }
    setName(name, ref) {
        this.names.set(name.toUpperCase(), ref);
    }
    getName(name) {
        return this.names.get(name.toUpperCase());
    }
    nameEntries() {
        return [...this.names.entries()];
    }
    /** 外部ブックの値を登録する (外部リンク参照を解決するため)。 */
    setExternalValue(book, sheet, ref, value) {
        this.externalValues.set(`${book}!${sheet}!${ref}`.toUpperCase(), value);
    }
    getExternalValue(book, sheet, ref) {
        const key = `${book}!${sheet ?? ''}!${ref}`.toUpperCase();
        const exact = this.externalValues.get(key);
        if (exact !== undefined)
            return exact;
        // シート名が省略された参照は、ブック内の最初の値を探す
        const prefix = `${book}!`.toUpperCase();
        for (const [k, v] of this.externalValues) {
            if (k.startsWith(prefix) && k.endsWith(`!${ref}`.toUpperCase()))
                return v;
        }
        return undefined;
    }
    /**
     * テーブル (ListObject) 定義を追加する。
     * 名前は Excel のテーブル名規則 (英字始まり・英数字と _) に従う必要がある。
     */
    addTable(def) {
        if (!isValidTableName(def.name)) {
            throw new Error(`Invalid table name: ${def.name}`);
        }
        const key = def.name.toUpperCase();
        if (this.tableDefs.some((table) => table.name.toUpperCase() === key)) {
            throw new Error(`Duplicate table name: ${def.name}`);
        }
        this.tableDefs.push({ ...def, columns: [...def.columns] });
    }
    /** 追加済みのテーブル定義 (コピー)。 */
    get tables() {
        return this.tableDefs.map((table) => ({ ...table, columns: [...table.columns] }));
    }
    /** 名前 (大文字小文字を区別しない) でテーブル定義を引く。 */
    getTable(name) {
        const key = name.toUpperCase();
        const table = this.tableDefs.find((entry) => entry.name.toUpperCase() === key);
        return table === undefined ? undefined : { ...table, columns: [...table.columns] };
    }
    /** グラフ定義を追加する (書き出し時は先頭シートに配置される)。 */
    addChart(def) {
        this.chartDefs.push(def);
    }
    /** 追加済みのグラフ定義 (コピー)。 */
    get charts() {
        return [...this.chartDefs];
    }
    /** ピボットテーブル定義を追加する。 */
    addPivot(def) {
        this.pivotDefs.push(def);
    }
    /** 追加済みのピボット定義 (コピー)。 */
    get pivots() {
        return [...this.pivotDefs];
    }
    /**
     * 画像を追加する。data は元のバイト列のまま埋め込まれる。
     * anchor は 0 始まりの行列で、to は from 以上でなければならない。
     */
    addImage(image) {
        if (!IMAGE_EXTENSIONS.includes(image.extension)) {
            throw new Error(`Unsupported image extension: ${String(image.extension)}`);
        }
        if (!(image.data instanceof Uint8Array) || image.data.length === 0) {
            throw new Error('Image data must be a non-empty Buffer');
        }
        const a = image.anchor;
        if (!isNonNegativeInteger(a.fromCol) ||
            !isNonNegativeInteger(a.fromRow) ||
            !isNonNegativeInteger(a.toCol) ||
            !isNonNegativeInteger(a.toRow) ||
            a.toCol < a.fromCol ||
            a.toRow < a.fromRow) {
            throw new Error('Invalid image anchor');
        }
        this.imageDefs.push({
            data: Buffer.from(image.data),
            extension: image.extension,
            anchor: { ...a },
            sheet: image.sheet,
        });
    }
    /**
     * 画像ファイルを読み込んで追加する。
     * 拡張子 (.png/.jpg/.jpeg/.gif) から形式を判定する。
     */
    addImageFromFile(path, anchor, sheet) {
        const extension = IMAGE_EXTENSION_BY_SUFFIX[extname(path).toLowerCase()];
        if (extension === undefined) {
            throw new Error(`Unsupported image file extension: ${path}`);
        }
        const data = readFileSync(path);
        this.addImage({ data, extension, anchor, sheet });
    }
    /** 追加済みの画像 (コピー)。 */
    get images() {
        return this.imageDefs.map((image) => ({
            data: Buffer.from(image.data),
            extension: image.extension,
            anchor: { ...image.anchor },
            sheet: image.sheet,
        }));
    }
    /**
     * 図形 (四角形 + テキスト) を追加する。
     * anchor は 0 始まりの行列で、to は from 以上でなければならない。
     */
    addShape(shape) {
        if (typeof shape.text !== 'string') {
            throw new Error('Shape text must be a string');
        }
        if (!isValidAnchor(shape.anchor)) {
            throw new Error('Invalid shape anchor');
        }
        this.shapeDefs.push({
            text: shape.text,
            anchor: { ...shape.anchor },
            sheet: shape.sheet,
            fillColor: shape.fillColor === undefined ? undefined : normalizeColor(shape.fillColor, 'shape fill color'),
            lineColor: shape.lineColor === undefined ? undefined : normalizeColor(shape.lineColor, 'shape line color'),
        });
    }
    /** 追加済みの図形 (コピー)。 */
    get shapes() {
        return this.shapeDefs.map((shape) => ({ ...shape, anchor: { ...shape.anchor } }));
    }
    /**
     * VBA プロジェクト (xl/vbaProject.bin) を設定する。
     * 設定すると .xlsm (マクロ有効ブック) として書き出される。undefined で解除。
     */
    setVbaProject(data) {
        if (data === undefined) {
            this.vbaProjectData = undefined;
            return;
        }
        if (!(data instanceof Uint8Array) || data.length === 0) {
            throw new Error('VBA project data must be a non-empty Buffer');
        }
        this.vbaProjectData = Buffer.from(data);
    }
    /** 設定済みの VBA プロジェクト (コピー)。未設定なら undefined。 */
    get vbaProject() {
        return this.vbaProjectData === undefined ? undefined : Buffer.from(this.vbaProjectData);
    }
}
