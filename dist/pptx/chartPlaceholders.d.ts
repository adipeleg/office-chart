import { PowerPointChartPlaceholderInput, PptxTemplateContent } from '../xlsx/models/data.model';
export interface ChartPlaceholderReplacement {
    handle: string;
    count: number;
    slideNumbers: number[];
}
export declare function fillChartPlaceholders(input: string | Buffer, charts: PowerPointChartPlaceholderInput): Promise<{
    buffer: Buffer<ArrayBufferLike>;
    replacements: ChartPlaceholderReplacement[];
}>;
export declare function fillPowerPointTemplate(input: string | Buffer, content: PptxTemplateContent): Promise<{
    buffer: Buffer<ArrayBufferLike>;
    replacements: ChartPlaceholderReplacement[];
}>;
