/// <reference types="node" preserve="true" />
import { IPPTChartData, IPptTableOpt, PptxChartPlaceholderInput } from './../xlsx/models/data.model';
import { ITextModel } from './models/text.model';
export declare class PptxGenetator {
    static fillChartPlaceholders(input: string | Buffer, charts: PptxChartPlaceholderInput): Promise<Buffer>;
    private xmlTool;
    private pptTool;
    private pptGraphicTool;
    createPresentation: () => Promise<void>;
    createSlide: () => Promise<{
        data: any;
        id: number;
        tData: any[];
        addTitle: (text?: string | null, opt?: ITextModel) => Promise<void>;
        addSubTitle: (text?: string | null, opt?: ITextModel) => Promise<void>;
        addText: (text?: string | null, opt?: ITextModel) => Promise<void>;
        addTable: (data: any[][], opt?: IPptTableOpt) => Promise<void>;
        addChart: (opt: IPPTChartData) => Promise<void>;
    }>;
    generate: (file: string, type: "file" | "buffer") => Promise<Buffer>;
}
