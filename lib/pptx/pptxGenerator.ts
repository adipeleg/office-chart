/// <reference types="node" preserve="true" />
import { IPPTChartData, IPptTableOpt, PptxChartPlaceholderInput } from './../xlsx/models/data.model';
import { XlsxGenerator } from './../xlsx/xlsxGenerator';
import { PptTool } from './pptTool';
import { XmlTool } from "../xmlTool";
import { ITextModel } from './models/text.model';
import { PptGraphicTool } from './pptGraphicTool';
import { ChartTool } from '../xlsx/chartTool';

export class PptxGenetator {
    public static async fillChartPlaceholders(
        input: string | Buffer,
        charts: PptxChartPlaceholderInput
    ): Promise<Buffer> {
        const { fillChartPlaceholders }: typeof import('./chartPlaceholders') = require('./chartPlaceholders');
        return fillChartPlaceholders(input, charts);
    }

    private xmlTool: XmlTool = new XmlTool();
    private pptTool: PptTool = new PptTool(this.xmlTool);
    private pptGraphicTool: PptGraphicTool = new PptGraphicTool(this.xmlTool, new XlsxGenerator(), new ChartTool(this.xmlTool));

    public createPresentation = async () => {
        return this.xmlTool.readOriginal('pptx');
    }

    public createSlide = async () => {
        const id = await this.pptTool.addSlidePart();
        const slide = await this.pptTool.createSlide(id);
    
        return {
            data: slide,
            id: id,
            tData: [] as any[],
            addTitle: async (text?: string | null, opt?: ITextModel) => await this.pptTool.addTitle(slide, id, text, opt),
            addSubTitle: async (text?: string | null, opt?: ITextModel) => await this.pptTool.addSubTitle(slide, id, text, opt),
            addText: async (text?: string | null, opt?: ITextModel) => await this.pptTool.addText(slide, id, text, opt),
            addTable: async (data: any[][], opt?: IPptTableOpt) => { return this.pptGraphicTool.writeTable(id, slide, data, opt) },
            addChart: async (opt: IPPTChartData) => await this.pptGraphicTool.addChart(slide, opt, id)
        }
    }

    public generate = async (file: string, type: 'file' | 'buffer'): Promise<Buffer> => {
        await this.pptTool.removeTemplateSlide();
        if (type === 'file') {
            return this.xmlTool.generateFile(file, 'pptx');
        } else {
            return this.xmlTool.generateBuffer();
        }
    }

}
