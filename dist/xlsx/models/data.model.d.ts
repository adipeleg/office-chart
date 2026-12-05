export interface IData {
    type: 'line' | 'bar' | 'pie' | 'scatter';
    title: {
        name: string;
        color?: string;
        size?: number;
    };
    range: string;
    rgbColors?: string[];
    labels?: boolean;
    /** Use the first column of range for categories. With labels, the first row names the series. */
    categoryLabels?: 'row' | 'column';
    axes?: {
        x?: ExcelChartAxisOptions;
        y?: ExcelChartAxisOptions;
    };
    marker?: {
        size?: number;
        shape?: string;
    };
    lineWidth?: number;
}
export interface ExcelChartAxisOptions {
    majorTickMark?: 'none' | 'inside' | 'outside' | 'cross';
    minorTickMark?: 'none' | 'inside' | 'outside' | 'cross';
}
export interface IPPTChartData {
    type: 'line' | 'bar';
    title: {
        name: string;
        color?: string;
        size?: number;
    };
    range?: string;
    data?: any[][] | IPPTChartDataVal[];
    rgbColors?: string[];
    labels?: boolean;
    marker?: {
        size?: number;
        shape?: string;
    };
    lineWidth?: number;
    location?: {
        x?: string;
        y?: string;
        cx?: string;
        cy?: string;
    };
}
export interface IPPTChartDataVal {
    labels: string[];
    name: string;
    values: number[];
}
export type PptxChartPlaceholder = Omit<IPPTChartData, 'location' | 'data' | 'title'> & {
    handle: string;
    title: string | IPPTChartData['title'];
    data: NonNullable<IPPTChartData['data']>;
};
export type PptxChartPlaceholderInput = PptxChartPlaceholder | readonly PptxChartPlaceholder[] | Readonly<Record<string, Omit<IPPTChartData, 'location'>>>;
export interface IPptTableOpt {
    x?: string;
    y?: string;
    cx?: string;
    cy?: string;
    colWidth?: number;
    rowHeight?: number;
}
