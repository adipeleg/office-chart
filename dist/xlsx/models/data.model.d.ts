export type ChartType = 'line' | 'bar' | 'pie' | 'scatter' | 'area' | 'doughnut' | 'combo';
export interface ChartStyleOptions {
    title: {
        name: string;
        color?: string;
        size?: number;
    };
    rgbColors?: string[];
    labels?: boolean;
    axes?: {
        x?: ExcelChartAxisOptions;
        y?: ExcelChartAxisOptions;
    };
    legend?: 'top' | 'bottom' | 'left' | 'right' | 'none';
    marker?: {
        size?: number;
        shape?: string;
    };
    lineWidth?: number;
    /** Color overrides for individual pie or doughnut slices, in category order. */
    sliceColors?: string[];
    /** Show the value for each point independently of series names. */
    dataLabels?: boolean | {
        numberFormat?: string;
    };
    grouping?: 'stacked' | 'percentStacked';
    /** One column or line type per combo series, in source-data order. */
    seriesTypes?: Array<'bar' | 'line'>;
    holeSize?: number;
}
export interface ExcelChartOptions extends ChartStyleOptions {
    type: ChartType;
    range: string;
    /** Use the first column of range for categories. With labels, the first row names the series. */
    categoryLabels?: 'row' | 'column';
    /** Zero-based worksheet coordinates. */
    anchor?: {
        row: number;
        column: number;
    };
}
export interface IData extends ExcelChartOptions {
    type: 'line' | 'bar' | 'pie' | 'scatter';
}
export interface ExcelChartAxisOptions {
    majorTickMark?: 'none' | 'inside' | 'outside' | 'cross';
    minorTickMark?: 'none' | 'inside' | 'outside' | 'cross';
    title?: string;
    numberFormat?: string;
}
export interface PowerPointChartOptions extends ChartStyleOptions {
    type: ChartType;
    range?: string;
    data?: any[][] | IPPTChartDataVal[];
    location?: {
        x?: string;
        y?: string;
        cx?: string;
        cy?: string;
    };
}
export interface IPPTChartData extends PowerPointChartOptions {
    type: 'line' | 'bar';
}
export interface IPPTChartDataVal {
    labels: string[];
    name: string;
    values: number[];
}
type ChartPlaceholder<T extends PowerPointChartOptions> = Omit<T, 'location' | 'data' | 'title'> & {
    handle: string;
    title: string | T['title'];
    data: NonNullable<T['data']>;
};
type ChartPlaceholderInput<T extends PowerPointChartOptions> = ChartPlaceholder<T> | readonly ChartPlaceholder<T>[] | Readonly<Record<string, Omit<T, 'location'>>>;
export type PptxChartPlaceholder = ChartPlaceholder<IPPTChartData>;
export type PptxChartPlaceholderInput = ChartPlaceholderInput<IPPTChartData>;
export type PowerPointChartPlaceholder = ChartPlaceholder<PowerPointChartOptions>;
export type PowerPointChartPlaceholderInput = ChartPlaceholderInput<PowerPointChartOptions>;
export interface IPptTableOpt {
    x?: string;
    y?: string;
    cx?: string;
    cy?: string;
    colWidth?: number;
    rowHeight?: number;
}
export interface PptxTemplateContent {
    charts?: PowerPointChartPlaceholderInput;
    text?: Readonly<Record<string, string>>;
    tables?: Readonly<Record<string, ReadonlyArray<ReadonlyArray<string | number>>>>;
}
export {};
