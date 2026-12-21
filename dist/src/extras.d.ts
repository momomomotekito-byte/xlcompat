/**
 * シートの付加情報 (条件付き書式・データ検証・保護) の読み取り。
 *
 * worksheet XML の断片を parseXml で読み、必要な要素だけを取り出す。
 * 外部依存なし。
 */
export interface ConditionalFormat {
    sqref: string;
    type: string;
    operator: string | null;
    formulas: string[];
    priority: number;
    dxfId: number | null;
}
export interface DataValidation {
    sqref: string;
    type: string;
    operator: string | null;
    formula1: string | null;
    formula2: string | null;
    allowBlank: boolean;
    error: string | null;
    prompt: string | null;
}
export interface SheetProtection {
    protected: boolean;
    passwordHash: string | null;
    sheet: boolean;
}
export declare function parseConditionalFormats(sheetXml: string): ConditionalFormat[];
export declare function parseDataValidations(sheetXml: string): DataValidation[];
export declare function parseSheetProtection(sheetXml: string): SheetProtection;
