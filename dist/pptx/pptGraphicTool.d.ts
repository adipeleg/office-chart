import { ChartTool } from './../xlsx/chartTool';
import { XlsxGenerator } from './../xlsx/xlsxGenerator';
import { PowerPointChartOptions, IPptTableOpt } from './../xlsx/models/data.model';
import { XmlTool } from "../xmlTool";
export declare class PptGraphicTool {
    private xmlTool;
    private xlsxGenerator;
    private chartTool;
    constructor(xmlTool: XmlTool, xlsxGenerator: XlsxGenerator, chartTool: ChartTool);
    writeTable: (id: number, slide: any, data: any[][], opt?: IPptTableOpt) => Promise<void>;
    buildTableFrame(data: ReadonlyArray<ReadonlyArray<string | number>>, opt?: IPptTableOpt, templates?: XmlTool, fit?: boolean): Promise<any>;
    private appendFrame;
    private addRow;
    private addLocationGraphicElements;
    addChart: (slide: any, chartOpt: PowerPointChartOptions, slideId: number) => Promise<void>;
    writeChartParts(chartOpt: PowerPointChartOptions, chartId?: number, templates?: XmlTool): Promise<number>;
    private buildData;
    private buildChart;
    private addContentTypeChart;
    private addSlideChartRel;
    private addChartRef;
    private createXlsxWithTableAndChart;
}
