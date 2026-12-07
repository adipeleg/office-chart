import { ChartTool } from './../xlsx/chartTool';
import { XlsxGenerator } from './../xlsx/xlsxGenerator';
import { getColumnName } from '../xlsx/xlsxTool';
import { PowerPointChartOptions, IPPTChartDataVal, IPptTableOpt } from './../xlsx/models/data.model';
import { XmlTool } from "../xmlTool";

export class PptGraphicTool {
    constructor(private xmlTool: XmlTool,
        private xlsxGenerator: XlsxGenerator,
        private chartTool: ChartTool) { }

    public writeTable = async (id: number, slide: any, data: any[][], opt?: IPptTableOpt) => {
        const frame = await this.buildTableFrame(data, opt);
        this.appendFrame(slide, frame);
        return this.xmlTool.write(`ppt/slides/slide${id}.xml`, slide);
    }

    public async buildTableFrame(data: ReadonlyArray<ReadonlyArray<string | number>>, opt?: IPptTableOpt, templates = this.xmlTool, fit = false) {
        const [header] = data;
        if (!header) throw new Error('A PowerPoint table requires a header row');
        const columnCount = Math.max(1, ...data.map(row => row.length));
        const template = await templates.readXml('ppt/slides/slide2.xml');
        const frame = template['p:sld']['p:cSld']['p:spTree']['p:graphicFrame'];
        const table = frame['a:graphic']['a:graphicData']['a:tbl'];
        const rowTemplate = table['a:tr'][1];
        const colTemplate = rowTemplate['a:tc'][1];
        this.addLocationGraphicElements(template, opt);
        if (opt?.rowHeight) rowTemplate.$.h = opt.rowHeight;
        else if (fit && opt?.cy) rowTemplate.$.h = Math.max(1, Math.floor(Number(opt.cy) / data.length));
        const width = opt?.colWidth ?? (fit && opt?.cx ? Math.max(1, Math.floor(Number(opt.cx) / columnCount)) : 2381250);
        table['a:tr'] = data.map(row => this.addRow(Array.from({ length: columnCount }, (_, column) => row[column] ?? ''),
            JSON.parse(JSON.stringify(rowTemplate)), colTemplate));
        table['a:tblGrid']['a:gridCol'] = Array.from({ length: columnCount }, () => ({ $: { w: width } }));
        return frame;
    }

    private appendFrame(slide: any, frame: any) {
        const tree = slide['p:sld']['p:cSld']['p:spTree'];
        const frames = [].concat(tree['p:graphicFrame'] ?? []);
        const shapes = [].concat(tree['p:sp'] ?? []);
        const ids = [...shapes.map((shape: any) => shape['p:nvSpPr']['p:cNvPr'].$.id),
            ...frames.map((item: any) => item['p:nvGraphicFramePr']['p:cNvPr'].$.id)];
        frame['p:nvGraphicFramePr']['p:cNvPr'].$.id = Math.max(1, ...ids.map(Number)) + 1;
        tree['p:graphicFrame'] = [...frames, frame];
    }

    private addRow(rowData: ReadonlyArray<string | number>, rowTemplate: any, colTemplate: any) {
        const cols: any[] = [];
        rowData.forEach((data, col) => {
            colTemplate['a:txBody']['a:p']['a:r']['a:t'] = data
            cols.push(JSON.parse(JSON.stringify(colTemplate)));
        })

        rowTemplate['a:tc'] = JSON.parse(JSON.stringify(cols));
        return rowTemplate;
    }

    private addLocationGraphicElements = (slide: any, opt?: IPptTableOpt) => {
        const locationElement = slide['p:sld']['p:cSld']['p:spTree']['p:graphicFrame']['p:xfrm'];
        slide['p:sld']['p:cSld']['p:spTree']['p:graphicFrame']['p:xfrm'] = {
            'a:off': {
                $: {
                    x: opt?.x || locationElement['a:off'].$.x,
                    y: opt?.y || locationElement['a:off'].$.y,
                }
            },
            'a:ext': {
                $: {
                    cx: opt?.cx || locationElement['a:ext'].$.cx,
                    cy: opt?.cy || locationElement['a:ext'].$.cy
                }
            }
        }
    }

    public addChart = async (slide: any, chartOpt: PowerPointChartOptions, slideId: number) => {
        const chartId = await this.writeChartParts(chartOpt);

        const slideWithChart = await this.xmlTool.readXml('ppt/slides/slide3.xml');
        const graphicFrame = slideWithChart['p:sld']['p:cSld']['p:spTree']['p:graphicFrame'];
        graphicFrame['a:graphic']['a:graphicData']['c:chart'].$['r:id'] = "rId" + chartId;

        if (chartOpt.location) {
            this.addLocationGraphicElements(slideWithChart, chartOpt.location);
        }

        this.appendFrame(slide, graphicFrame);
        await this.xmlTool.write(`ppt/slides/slide${slideId}.xml`, slide);
        await this.addSlideChartRel(slideId, chartId);
    }

    public async writeChartParts(chartOpt: PowerPointChartOptions, chartId?: number, templates = this.xmlTool) {
        const namedSeries = !!chartOpt.data?.length && !Array.isArray(chartOpt.data[0]);
        const data = this.buildData(chartOpt.data, namedSeries).slice();
        const labels = chartOpt.labels ?? namedSeries;
        const firstColumn = labels || namedSeries ? 'B' : 'A';
        if (data.length < 2 || data[0].length < (firstColumn === 'B' ? 2 : 1)) {
            throw new Error('PowerPoint charts require categories and at least one series of values');
        }
        if (chartOpt.type === 'pie' && data.length !== 2) {
            throw new Error('Pie charts require exactly one series');
        }
        if (chartOpt.type === 'scatter') {
            const offset = firstColumn === 'B' ? 1 : 0;
            const categories = data[0].slice(offset);
            if (categories.some(value => String(value).trim() === '' || !Number.isFinite(Number(value)))) {
                throw new Error('Scatter charts require numeric X values');
            }
            data[0] = [...data[0].slice(0, offset), ...categories.map(Number)];
        }
        const options = {
            ...chartOpt,
            data,
            labels,
            range: `${firstColumn}1:${getColumnName(data[0].length)}${data.length}`
        };

        chartId ??= await this.addContentTypeChart();
        await this.addChartRef(chartId, templates);
        await this.createXlsxWithTableAndChart(data.slice(), chartId);
        await this.buildChart(options, chartId, templates);
        return chartId;
    }

    private buildData = (data: any[][] | IPPTChartDataVal[] | undefined, namedSeries: boolean): any[][] => {
        if (namedSeries) {
            const dataAsTable: any[][] = [];
            (data as IPPTChartDataVal[]).forEach((value: IPPTChartDataVal) => {
                dataAsTable[0] = ['labels', ...value.labels];
                dataAsTable.push([value.name, ...value.values])
            })

            return dataAsTable;
        }

        return (data as any[][]) || [];
    }

    private buildChart = async (chartOpt: PowerPointChartOptions, chartId: number, templates: XmlTool) => {
        const readChart = ['line', 'bar', 'area', 'combo'].includes(chartOpt.type)
            ? await templates.readXml(`ppt/charts/chart${chartOpt.type === 'line' || chartOpt.type === 'area' ? 1 : 2}.xml`)
            : await this.chartTool.readChartTemplate(chartOpt.type);
        readChart['c:chartSpace']['c:externalData'] ??= { $: {}, 'c:autoUpdate': { $: { val: 0 } } };
        const chartData = this.chartTool.buildChart(readChart, chartOpt, 'chart' + chartId);
        chartData['c:chartSpace']['c:externalData'].$['r:id'] = "rId" + chartId;

        await this.xmlTool.write(`ppt/charts/chart${chartId}.xml`, chartData);
    }

    private addContentTypeChart = async (): Promise<number> => {
        const pptParts = await this.xmlTool.readXml('[Content_Types].xml');
        const overrides: Array<{ $: { ContentType: string; PartName: string } }> = pptParts['Types']['Override'];
        const charts = overrides.filter(part => {
            return part.$.ContentType === 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
        })

        const chartsIds = charts.map(chart => {
            return parseInt(chart.$.PartName.split('/ppt/charts/chart')[1].split('.xml')[0], 10);
        })

        const id = Math.max(...chartsIds) + 1;

        pptParts['Types']['Override'].push(
            {
                '$':
                {
                    ContentType:
                        'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
                    PartName: `/ppt/charts/chart${id}.xml`
                }
            }
        )

        await this.xmlTool.write('[Content_Types].xml', pptParts);

        return id;
    }

    private addSlideChartRel = async (slideId: number, chartId: number) => {
        const relPath = `ppt/slides/_rels/slide${slideId}.xml.rels`;
        const slideRels = await this.xmlTool.readXml(relPath);
        const relationships: Array<{ $: { Id: string; Type: string; Target: string } }> =
            [].concat(slideRels.Relationships.Relationship ?? []);
        if (!relationships.some(rel => rel.$.Type.endsWith('/chart'))) {
            const layout = relationships.find(rel => rel.$.Type.endsWith('/slideLayout'));
            const template = await this.xmlTool.readXml('ppt/slides/_rels/slide3.xml.rels');
            if (layout) layout.$.Target = template.Relationships.Relationship[0].$.Target;
        }
        slideRels.Relationships.Relationship = [...relationships, { $: {
            Id: 'rId' + chartId,
            Type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
            Target: `../charts/chart${chartId}.xml`
        } }];
        await this.xmlTool.write(relPath, slideRels);
    }

    private addChartRef = async (id: number, templates: XmlTool) => {
        const chartRel = await templates.readXml('ppt/charts/_rels/chart1.xml.rels');

        chartRel['Relationships']['Relationship'] = {
            '$':
            {
                Id: 'rId' + id,
                Type:
                    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
                Target: `../embeddings/Microsoft_Excel_Sheet${id}.xlsx`
            }
        }
        return this.xmlTool.write(`ppt/charts/_rels/chart${id}.xml.rels`, chartRel);
    }

    private createXlsxWithTableAndChart = async (data: any[][], chartId: number) => {
        await this.xlsxGenerator.createWorkbook();
        const sheet = await this.xlsxGenerator.createWorksheet('chart' + chartId);
        await sheet.addTable(data);
        const bf = await this.xlsxGenerator.generate('', 'buffer');

        this.xmlTool.writeBuffer(`ppt/embeddings/Microsoft_Excel_Sheet${chartId}.xlsx`, bf);
    }

}
