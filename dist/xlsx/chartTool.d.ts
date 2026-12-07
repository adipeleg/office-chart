import { IData, PowerPointChartOptions } from "./models/data.model";
import { XmlTool } from "../xmlTool";
export declare class ChartTool {
    private xmlTool;
    constructor(xmlTool: XmlTool);
    addChart: (sheet: any, sheetName: string, opt: IData, id: string) => Promise<any>;
    readChartTemplate(type: IData['type']): Promise<any>;
    private getChartNum;
    buildChart: (readChart: any, opt: IData | PowerPointChartOptions, sheetName: string) => any;
    private formatAxis;
    private setTickMarks;
    private getRgbColor;
    private getColumnRange;
    private buildCache;
    private addChartToSheetRel;
    private addChartToSheet;
    private addChartToParts;
}
