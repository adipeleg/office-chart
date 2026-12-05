import { XmlTool } from "../xmlTool";
export declare class XlsxTool {
    private xmlTool;
    constructor(xmlTool: XmlTool);
    addSheetToWb: (name: string) => Promise<string>;
    createSheet: (id: string) => Promise<any>;
    removeTemplateSheets: () => Promise<void>;
    writeTable: (sheet: any, data: any[][], id: string) => Promise<void>;
    mergeCells(sheet: any, range: string, id: string): Promise<void>;
    private parseMergeRange;
    private clearMergedValues;
    private addRow;
    private addSharedStrings;
    private addSheetToParts;
}
export declare function getColumnName(column: number): string;
export declare function getColumnNumber(name: string): number;
