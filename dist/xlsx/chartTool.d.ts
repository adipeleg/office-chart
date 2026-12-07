import { ChartType, ExcelChartOptions, PowerPointChartOptions } from "./models/data.model";
import { XmlTool } from "../xmlTool";
export declare class ChartTool {
    private xmlTool;
    constructor(xmlTool: XmlTool);
    addChart: (sheet: any, sheetName: string, opt: ExcelChartOptions, id: string) => Promise<any>;
    readChartTemplate(type: ChartType): Promise<any>;
    private getChartNum;
    buildChart: (readChart: any, opt: ExcelChartOptions | PowerPointChartOptions, sheetName: string) => any;
    private buildSeries;
    private buildGroup;
    private chartValue;
    private solidFill;
    private formatAxis;
    private setTickMarks;
    private getRgbColor;
    private getColumnRange;
    private buildCache;
    private addChartToSheetRel;
    private addChartToSheet;
    private addChartToParts;
}
