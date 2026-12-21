/**
 * ワークブック (複数シート・名前付き範囲・日付システム)。
 */
import { Sheet } from './sheet.ts';
import type { ExcelValue } from './value.ts';
import type { ChartDefinition } from './chart.ts';
import type { PivotDefinition } from './pivot.ts';
import type { TableDefinition } from './table.ts';
/** 画像の形式 (拡張子)。 */
export type ImageExtension = 'png' | 'jpeg' | 'gif';
/**
 * 画像の配置 (twoCellAnchor)。行・列は 0 始まりで、
 * from のセル左上から to のセル左上までを占める。
 */
export interface ImageAnchor {
    fromCol: number;
    fromRow: number;
    toCol: number;
    toRow: number;
}
/** ワークブックに埋め込む画像 1 枚。 */
export interface WorkbookImage {
    /** 画像の元バイト列 (再エンコードしない)。 */
    data: Buffer;
    extension: ImageExtension;
    anchor: ImageAnchor;
    /** 配置先シート名。省略時は先頭シート。 */
    sheet?: string;
}
/** 図形の配置 (twoCellAnchor)。行・列は 0 始まり。 */
export interface ShapeAnchor {
    fromCol: number;
    fromRow: number;
    toCol: number;
    toRow: number;
}
/** ワークブックに埋め込む図形 (四角形 + テキスト) 1 つ。 */
export interface WorkbookShape {
    text: string;
    anchor: ShapeAnchor;
    /** 配置先シート名。省略時は先頭シート。 */
    sheet?: string;
    /** 塗りつぶし色 (RRGGBB、# 省略可)。既定は白。 */
    fillColor?: string;
    /** 枠線色 (RRGGBB、# 省略可)。既定は黒。 */
    lineColor?: string;
}
/**
 * ブックのメタデータ (docProps/core.xml と docProps/app.xml)。
 * 未指定の項目は書き出されない。
 */
export interface DocumentProperties {
    title?: string;
    subject?: string;
    creator?: string;
    keywords?: string;
    description?: string;
    lastModifiedBy?: string;
    created?: Date;
    modified?: Date;
    category?: string;
    /** app.xml の Company。 */
    company?: string;
    /** app.xml の Manager。 */
    manager?: string;
}
export declare class Workbook {
    private readonly sheets;
    private readonly names;
    private readonly externalValues;
    private order;
    private readonly chartDefs;
    private readonly pivotDefs;
    private readonly tableDefs;
    private readonly imageDefs;
    private readonly shapeDefs;
    private vbaProjectData;
    private properties;
    private activeSheetOverride;
    private themeXml;
    /** 1904 日付システム (Mac 由来の Excel)。既定は false (1900 システム)。 */
    date1904: boolean;
    addSheet(name: string): Sheet;
    addExistingSheet(sheet: Sheet): void;
    getSheet(name: string): Sheet | undefined;
    hasSheet(name: string): boolean;
    sheetNames(): string[];
    get activeSheet(): Sheet | undefined;
    /**
     * アクティブシートを名前で指定する (workbook.xml の activeTab)。
     * 存在しないシート名は例外。
     */
    setActiveSheet(name: string): void;
    /** アクティブシート名。未指定なら先頭シート。 */
    get activeSheetName(): string | undefined;
    /** ブックのメタデータを設定する (コピーされる)。 */
    setProperties(props: DocumentProperties): void;
    /** 設定済みのメタデータ (コピー)。 */
    getProperties(): DocumentProperties;
    /**
     * テーマ (xl/theme/theme1.xml) を文字列として設定する。
     * 内容は解析せずそのまま保持・書き出しする。undefined で解除。
     */
    setTheme(xml: string | undefined): void;
    /** 設定済みのテーマ XML。未設定なら undefined。 */
    getTheme(): string | undefined;
    setName(name: string, ref: string): void;
    getName(name: string): string | undefined;
    nameEntries(): [string, string][];
    /** 外部ブックの値を登録する (外部リンク参照を解決するため)。 */
    setExternalValue(book: string, sheet: string, ref: string, value: ExcelValue): void;
    getExternalValue(book: string, sheet: string | undefined, ref: string): ExcelValue | undefined;
    /**
     * テーブル (ListObject) 定義を追加する。
     * 名前は Excel のテーブル名規則 (英字始まり・英数字と _) に従う必要がある。
     */
    addTable(def: TableDefinition): void;
    /** 追加済みのテーブル定義 (コピー)。 */
    get tables(): TableDefinition[];
    /** 名前 (大文字小文字を区別しない) でテーブル定義を引く。 */
    getTable(name: string): TableDefinition | undefined;
    /** グラフ定義を追加する (書き出し時は先頭シートに配置される)。 */
    addChart(def: ChartDefinition): void;
    /** 追加済みのグラフ定義 (コピー)。 */
    get charts(): ChartDefinition[];
    /** ピボットテーブル定義を追加する。 */
    addPivot(def: PivotDefinition): void;
    /** 追加済みのピボット定義 (コピー)。 */
    get pivots(): PivotDefinition[];
    /**
     * 画像を追加する。data は元のバイト列のまま埋め込まれる。
     * anchor は 0 始まりの行列で、to は from 以上でなければならない。
     */
    addImage(image: WorkbookImage): void;
    /**
     * 画像ファイルを読み込んで追加する。
     * 拡張子 (.png/.jpg/.jpeg/.gif) から形式を判定する。
     */
    addImageFromFile(path: string, anchor: ImageAnchor, sheet?: string): void;
    /** 追加済みの画像 (コピー)。 */
    get images(): WorkbookImage[];
    /**
     * 図形 (四角形 + テキスト) を追加する。
     * anchor は 0 始まりの行列で、to は from 以上でなければならない。
     */
    addShape(shape: WorkbookShape): void;
    /** 追加済みの図形 (コピー)。 */
    get shapes(): WorkbookShape[];
    /**
     * VBA プロジェクト (xl/vbaProject.bin) を設定する。
     * 設定すると .xlsm (マクロ有効ブック) として書き出される。undefined で解除。
     */
    setVbaProject(data: Buffer | undefined): void;
    /** 設定済みの VBA プロジェクト (コピー)。未設定なら undefined。 */
    get vbaProject(): Buffer | undefined;
}
