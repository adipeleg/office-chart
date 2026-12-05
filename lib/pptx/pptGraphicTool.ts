import { ChartTool } from './../xlsx/chartTool';
import { XlsxGenerator } from './../xlsx/xlsxGenerator';
import { getColumnName } from '../xlsx/xlsxTool';
import { IPPTChartData, IPPTChartDataVal, IPptTableOpt } from './../xlsx/models/data.model';
import { XmlTool } from "../xmlTool";

export class PptGraphicTool {
    constructor(private xmlTool: XmlTool,
        private xlsxGenerator: XlsxGenerator,
        private chartTool: ChartTool) { }

    public writeTable = async (id: number, slide: any, data: any[][], opt?: IPptTableOpt) => {
        const slideWithTable = await this.xmlTool.readXml('ppt/slides/slide2.xml');

        const rowTemplate = slideWithTable['p:sld']['p:cSld']['p:spTree']['p:graphicFrame']['a:graphic']['a:graphicData']['a:tbl']['a:tr'][1];
        const colTemplate = rowTemplate['a:tc'][1];

        if (opt?.rowHeight) {
            rowTemplate.$.h = opt?.rowHeight;
        }
        const colWidth = opt?.colWidth;
        if (colWidth) {
            const gridColVals = slideWithTable['p:sld']['p:cSld']['p:spTree']['p:graphicFrame']['a:graphic']['a:graphicData']['a:tbl']['a:tblGrid']['a:gridCol'];
            gridColVals.forEach((col: { $: { w: number } }) => {
                col.$.w = colWidth;
            })
        }

        this.addLocationGraphicElements(slideWithTable, opt);

        const header = data.shift();
        if (!header) throw new Error('A PowerPoint table requires a header row');

        const rows: any[] = [];
        rows.push(this.addRow(header, JSON.parse(JSON.stringify(rowTemplate)), colTemplate));

        data.forEach((row, idx) => {
            rows.push(this.addRow(row, JSON.parse(JSON.stringify(rowTemplate)), colTemplate));
        })

        slideWithTable['p:sld']['p:cSld']['p:spTree']['p:graphicFrame']['a:graphic']['a:graphicData']['a:tbl']['a:tr'] = rows;

        slideWithTable['p:sld']['p:cSld']['p:spTree']['p:graphicFrame']['a:graphic']['a:graphicData']['a:tbl']['a:tblGrid']['a:gridCol'] = [];

        for (let i = 0; i < header.length; i++) {
            slideWithTable['p:sld']['p:cSld']['p:spTree']['p:graphicFrame']['a:graphic']['a:graphicData']['a:tbl']['a:tblGrid']['a:gridCol'].push({ '$': { w: '2381250' } })
        }

        slide['p:sld']['p:cSld']['p:spTree']['p:graphicFrame'] = slideWithTable['p:sld']['p:cSld']['p:spTree']['p:graphicFrame'];
        return this.xmlTool.write(`ppt/slides/slide${id}.xml`, slide);
    }

    private addRow(rowData: any[], rowTemplate: any, colTemplate: any) {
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

    public addChart = async (slide: any, chartOpt: IPPTChartData, slideId: number) => {
        const chartId = await this.writeChartParts(chartOpt);

        const slideWithChart = await this.xmlTool.readXml('ppt/slides/slide3.xml');
        const graphicFrame = slideWithChart['p:sld']['p:cSld']['p:spTree']['p:graphicFrame'];
        graphicFrame['a:graphic']['a:graphicData']['c:chart'].$['r:id'] = "rId" + chartId;

        if (chartOpt.location) {
            this.addLocationGraphicElements(slideWithChart, chartOpt.location);
        }

        slide['p:sld']['p:cSld']['p:spTree']['p:graphicFrame'] = graphicFrame;
        await this.xmlTool.write(`ppt/slides/slide${slideId}.xml`, slide);
        await this.addSlideChartRel(slideId, chartId);
    }

    public async writeChartParts(chartOpt: IPPTChartData, chartId?: number, templates = this.xmlTool) {
        const namedSeries = !!chartOpt.data?.length && !Array.isArray(chartOpt.data[0]);
        const data = this.buildData(chartOpt.data, namedSeries);
        const labels = chartOpt.labels ?? namedSeries;
        const firstColumn = labels || namedSeries ? 'B' : 'A';
        if (data.length < 2 || data[0].length < (firstColumn === 'B' ? 2 : 1)) {
            throw new Error('PowerPoint charts require categories and at least one series of values');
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

    private buildChart = async (chartOpt: IPPTChartData, chartId: number, templates: XmlTool) => {
        const readChart = await templates.readXml(`ppt/charts/chart${chartOpt.type === 'line' ? 1 : 2}.xml`);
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
        const slideRels = await this.xmlTool.readXml('ppt/slides/_rels/slide3.xml.rels');

        slideRels['Relationships']['Relationship'][1] = {
            '$':
            {
                Id: 'rId' + chartId,
                Type:
                    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
                Target: `../charts/chart${chartId}.xml`
            }
        }

        await this.xmlTool.write(`ppt/slides/_rels/slide${slideId}.xml.rels`, slideRels);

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
