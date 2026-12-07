import { ExcelChartAxisOptions, IData, PowerPointChartOptions } from "./models/data.model";
import { XmlTool } from "../xmlTool";
import { getColumnName, getColumnNumber } from "./xlsxTool";

type ChartAxis = {
    'c:axPos': { $: { val: string } };
} & Partial<Record<'c:majorTickMark' | 'c:minorTickMark', { $: { val: string } }>>;

export class ChartTool {
    constructor(private xmlTool: XmlTool) { }

    public addChart = async (sheet: any, sheetName: string, opt: IData, id: string) => {
        const readChart = await this.xmlTool.readXml(`xl/charts/chart${this.getChartNum(opt.type)}.xml`);
        this.buildChart(readChart, opt, sheetName);

        if (sheet) {
            const existing = !!sheet.worksheet.drawing;
            const drawingPath = `xl/drawings/drawing${id}.xml`;
            const relationsPath = `xl/drawings/_rels/drawing${id}.xml.rels`;
            const drawing = await this.xmlTool.readXml(existing ? drawingPath : 'xl/drawings/drawing2.xml');
            const relations = await this.xmlTool.readXml(existing ? relationsPath : 'xl/drawings/_rels/drawing2.xml.rels');
            const root = drawing['xdr:wsDr'];
            const anchors = existing ? [].concat(root['xdr:oneCellAnchor']) : [];
            const anchor = JSON.parse(JSON.stringify(anchors[0] ?? root['xdr:oneCellAnchor']));
            const index = anchors.length + 1;
            const chartId = existing ? `${id}_${index}` : id;
            const relationshipId = 'rId' + chartId;
            anchor['xdr:from']['xdr:row'] = opt.anchor?.row ?? (7 + (index - 1) * 22);
            anchor['xdr:from']['xdr:col'] = opt.anchor?.column ?? 3;
            const frame = anchor['xdr:graphicFrame'];
            const properties = frame['xdr:nvGraphicFramePr']['xdr:cNvPr'].$;
            properties.id = index;
            properties.name = 'Chart ' + index;
            frame['a:graphic']['a:graphicData']['c:chart'].$['r:id'] = relationshipId;
            root['xdr:oneCellAnchor'] = [...anchors, anchor];
            const previous = existing ? [].concat(relations.Relationships.Relationship) : [];
            relations.Relationships.Relationship = [...previous, { $: {
                Id: relationshipId,
                Type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
                Target: `../charts/chart${chartId}.xml`
            } }];
            await this.xmlTool.write(drawingPath, drawing);
            await this.xmlTool.write(relationsPath, relations);
            if (!existing) {
                await this.addChartToSheetRel(id);
                await this.addChartToSheet(sheet, id);
            }
            await this.addChartToParts(chartId, existing ? undefined : id);
            return this.xmlTool.write(`xl/charts/chart${chartId}.xml`, readChart);
        }
        return readChart;
    }

    public async readChartTemplate(type: IData['type']) {
        const templates = new XmlTool();
        await templates.readOriginal('xlsx');
        return templates.readXml(`xl/charts/chart${this.getChartNum(type)}.xml`);
    }

    private getChartNum = (type: IData['type']) => {
        switch (type) {
            case 'bar':
                return 1;
            case 'line':
                return 2;
            case 'pie':
                return 3;
            case 'scatter':
                return 4;
        }
    }

    public buildChart = (readChart: any, opt: IData | PowerPointChartOptions, sheetName: string) => {
        const columns = 'categoryLabels' in opt && opt.categoryLabels === 'column'
            ? this.getColumnRange(opt.range, opt.labels)
            : undefined;
        const chartData = 'data' in opt && Object.prototype.hasOwnProperty.call(opt, 'data')
            ? opt.data
            : undefined;
        sheetName = `'${sheetName.replace(/'/g, "''")}'`;
        readChart['c:chartSpace']['c:chart']['c:title']['c:tx']['c:rich']['a:p']['a:r']['a:t'] = opt.title.name;
        const titleColor = this.getRgbColor(opt.title.color);
        if (titleColor) {
            readChart['c:chartSpace']['c:chart']['c:title']['c:tx']['c:rich']['a:p']['a:r']['a:rPr']['a:solidFill']['a:srgbClr'].$.val = titleColor;
        }
        if (opt.title.size) {
            readChart['c:chartSpace']['c:chart']['c:title']['c:tx']['c:rich']['a:p']['a:r']['a:rPr'].$.sz = opt.title.size;
        }

        const chartType = `c:${opt.type}Chart`;

        let rowNum = '';
        let firstRow = 1;
        let lastCol = '';
        let firstCol = '';
        if (columns) {
            rowNum = String(columns.lastColumn - columns.firstColumn + 1);
        } else {
            const range = /^\$?([A-Z]+)\$?([1-9]\d*)?:\$?([A-Z]+)\$?([1-9]\d*)$/i.exec(opt.range ?? '');
            if (!range) {
                throw new Error('range is not right');
            }
            firstCol = range[1].toUpperCase();
            firstRow = Number(range[2] || 1);
            lastCol = range[3].toUpperCase();
            rowNum = range[4];
        }

        const plotArea = readChart['c:chartSpace']['c:chart']['c:plotArea'];
        const chart = readChart['c:chartSpace']['c:chart'];
        if (opt.legend === 'none') delete chart['c:legend'];
        else if (opt.legend) {
            const positions = { top: 't', bottom: 'b', left: 'l', right: 'r' };
            const { 'c:legendPos': previousPosition, 'c:layout': previousLayout, ...legend } = chart['c:legend'] ?? {};
            chart['c:legend'] = { 'c:legendPos': { $: { val: positions[opt.legend] } }, ...legend };
        }
        for (const axisKey of ['c:catAx', 'c:valAx'] as const) {
            const original = plotArea[axisKey];
            if (!original) continue;
            const updateAxis = (axis: ChartAxis) => {
                const position = axis['c:axPos'].$.val;
                const options = position === 'b' || position === 't' ? opt.axes?.x : opt.axes?.y;
                if (options) this.setTickMarks(axis, options);
                return this.formatAxis(axis, options, axisKey === 'c:catAx');
            };
            plotArea[axisKey] = Array.isArray(original) ? original.map(updateAxis) : updateAxis(original);
        }
        if (columns && opt.type === 'line') {
            const { 'c:grouping': grouping, 'c:varyColors': varyColors, ...lineChart } = plotArea[chartType];
            plotArea[chartType] = {
                ...(grouping && { 'c:grouping': grouping }),
                'c:varyColors': { $: { val: 0 } },
                ...lineChart
            };
        }
        const ser = { ...plotArea[chartType]['c:ser'] };
        readChart['c:chartSpace']['c:chart']['c:plotArea'][chartType]['c:ser'] = [];
        // delete readChart['c:chartSpace']['c:chart']['c:plotArea']['c:layout']

        const firstColumnIndex = getColumnNumber(firstCol) - 1;
        const lastColumnIndex = getColumnNumber(lastCol);
        const labelColumn = getColumnName(firstColumnIndex);
        for (let i = firstRow; i < parseInt(rowNum); i++) {
            const seriesRow = chartData?.[i];
            const data = JSON.parse(JSON.stringify(ser));
            const { 'c:idx': idx, 'c:order': order, 'c:tx': tx, ...chartSeries } = data[0] || data;
            const d = { 'c:idx': idx, 'c:order': order, 'c:tx': tx, ...chartSeries };

            d['c:idx'] = { $: { val: i - 1 } };
            d['c:order'] = { $: { val: i - 1 } };

            if (columns) {
                const valueColumn = getColumnName(columns.firstColumn + i);
                const categories = sheetName + `!$${columns.labelColumn}$${columns.firstDataRow}:$${columns.labelColumn}$${columns.lastRow}`;
                const values = sheetName + `!$${valueColumn}$${columns.firstDataRow}:$${valueColumn}$${columns.lastRow}`;
                if (opt.type === 'scatter') {
                    d['c:xVal'] = { 'c:numRef': { 'c:f': categories } };
                    d['c:yVal'] = { 'c:numRef': { 'c:f': values } };
                } else {
                    d['c:cat'] = { 'c:strRef': { 'c:f': categories } };
                    d['c:val'] = { 'c:numRef': { 'c:f': values } };
                }
            } else if (opt.type !== 'scatter') {
                // default use 1 row for x axis
                d['c:cat']['c:strRef']['c:f'] = sheetName + `!$${firstCol}$${firstRow}:$${lastCol}$${firstRow} `;
                d['c:val']['c:numRef']['c:f'] = sheetName + `!$${firstCol}$${(i + 1)}:$${lastCol}$${(i + 1)}`;
                const categoryRow = chartData?.[0];
                if (Array.isArray(categoryRow) && Array.isArray(seriesRow)) {
                    d['c:cat']['c:strRef']['c:strCache'] = this.buildCache(categoryRow.slice(firstColumnIndex, lastColumnIndex));
                    d['c:val']['c:numRef']['c:numCache'] = this.buildCache(seriesRow.slice(firstColumnIndex, lastColumnIndex));
                }
            } else {
                d['c:xVal']['c:numRef']['c:f'] = sheetName + `!$${firstCol}$${firstRow}:$${lastCol}$${firstRow}`;
                d['c:yVal']['c:numRef']['c:f'] = sheetName + `!$${firstCol}$${(i + 1)}:$${lastCol}$${(i + 1)}`;
                if (Array.isArray(chartData?.[0]) && Array.isArray(seriesRow)) {
                    const xValues = chartData[0].slice(firstColumnIndex, lastColumnIndex).map(Number);
                    if (xValues.some(value => !Number.isFinite(value))) throw new Error('Scatter charts require numeric X values');
                    d['c:xVal']['c:numRef']['c:numCache'] = this.buildCache(xValues);
                    d['c:yVal']['c:numRef']['c:numCache'] = this.buildCache(seriesRow.slice(firstColumnIndex, lastColumnIndex));
                }
            }

            const seriesColor = this.getRgbColor(opt.rgbColors?.[i - 1]);
            if (seriesColor && (opt.type === 'line' || opt.type === 'bar')) {
                d['c:spPr']['a:ln']['a:solidFill']['a:srgbClr'].$.val = seriesColor;
                if (d['c:spPr']['a:solidFill']) {
                    d['c:spPr']['a:solidFill'] = {
                        'a:srgbClr': {
                            $: {
                                val: seriesColor
                            }
                        }
                    }
                }

            }

            if (opt.type === 'line') {
                d['c:spPr']['a:ln'].$.w = opt.lineWidth || 30000;
            }
            
            if (d['c:marker'] && opt?.marker && (opt.type === 'line')) {
                d['c:marker']['c:size'].$.val = opt?.marker?.size || '4';
                d['c:marker']['c:symbol'].$.val = opt?.marker?.shape || 'circle';
                delete d['c:marker']['c:spPr']['a:noFill'];
                if (seriesColor) {
                    d['c:marker']['c:spPr']['a:solidFill'] = { 'a:srgbClr': { $: { val: seriesColor } } };
                    d['c:marker']['c:spPr']['a:ln']['a:solidFill']['a:srgbClr'].$.val = seriesColor;
                }
            }

            if (opt.labels && (columns || labelColumn)) {
                d['c:tx'] = {
                    'c:strRef': {
                        'c:f': columns
                            ? sheetName + `!$${getColumnName(columns.firstColumn + i)}$${columns.firstRow}`
                            : sheetName + `!$${labelColumn}$${i + 1}`
                    }
                }

                if (Array.isArray(seriesRow)) {
                    d['c:tx']['c:strRef']['c:strCache'] = {
                        'c:ptCount': { $: { val: 1 } },
                        'c:pt': {
                            $: { idx: 0 },
                            'c:v': seriesRow[0]
                        }
                    };
                }
            } else {
                delete d['c:tx'];
            }

            readChart['c:chartSpace']['c:chart']['c:plotArea'][chartType]['c:ser'].push(d)
        }
        if (plotArea['c:valAx'] && opt.type !== 'scatter' && chart['c:legend']) {
            delete chart['c:legend']['c:layout'];
        }
        return readChart;
    }

    private formatAxis(axis: ChartAxis, options: ExcelChartAxisOptions | undefined, clearTemplateTitle: boolean) {
        const {
            'c:title': title, 'c:numFmt': format, 'c:majorTickMark': major, 'c:minorTickMark': minor, ...rest
        } = axis as ChartAxis & Record<string, any>;
        if (clearTemplateTitle && title?.['c:tx']?.['c:rich']?.['a:p']?.['a:r']?.['a:t']) {
            title['c:tx']['c:rich']['a:p']['a:r']['a:t'] = '';
        }
        const updatedTitle = options?.title === undefined ? title : {
            'c:tx': { 'c:rich': { 'a:bodyPr': {}, 'a:lstStyle': {}, 'a:p': { 'a:r': { 'a:t': options.title } } } },
            'c:overlay': { $: { val: 0 } }
        };
        const updatedFormat = options?.numberFormat === undefined ? format
            : { $: { formatCode: options.numberFormat, sourceLinked: 0 } };
        return Object.fromEntries(Object.entries(rest).flatMap(([key, value]) => key === 'c:axPos'
            ? [[key, value], ...Object.entries({
                'c:majorGridlines': rest['c:majorGridlines'],
                'c:minorGridlines': rest['c:minorGridlines'],
                'c:title': updatedTitle,
                'c:numFmt': updatedFormat,
                'c:majorTickMark': major,
                'c:minorTickMark': minor,
            }).filter(([, entry]) => entry !== undefined)]
            : key === 'c:majorGridlines' || key === 'c:minorGridlines' ? [] : [[key, value]]));
    }

    private setTickMarks(axis: ChartAxis, options: ExcelChartAxisOptions) {
        const values = { none: 'none', inside: 'in', outside: 'out', cross: 'cross' };
        for (const key of ['majorTickMark', 'minorTickMark'] as const) {
            const setting = options[key];
            if (setting === undefined) continue;
            if (!Object.prototype.hasOwnProperty.call(values, setting)) {
                throw new Error(`Invalid chart axis tick mark: ${setting}`);
            }
            axis[`c:${key}`] = { $: { val: values[setting] } };
        }
    }

    private getRgbColor(color?: string): string | undefined {
        return typeof color === 'string' ? /^#?([0-9A-F]{6})$/i.exec(color.trim())?.[1] : undefined;
    }

    private getColumnRange(range: string, labels?: boolean) {
        const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*):\$?([A-Z]{1,3})\$?([1-9]\d*)$/i.exec(range);
        if (!match) {
            throw new Error('Column categories require a range such as A1:C4');
        }
        const [, labelColumn, startRow, endColumn, endRow] = match;
        const firstColumn = getColumnNumber(labelColumn);
        const lastColumn = getColumnNumber(endColumn);
        const firstRow = Number(startRow);
        const lastRow = Number(endRow);
        const firstDataRow = firstRow + (labels ? 1 : 0);
        if (firstColumn >= lastColumn || lastColumn > 16384 || firstDataRow > lastRow || lastRow > 1048576) {
            throw new Error('Column categories require a label column and at least one column and row of values');
        }
        return { labelColumn: labelColumn.toUpperCase(), firstColumn, lastColumn, firstRow, firstDataRow, lastRow };
    }

    private buildCache = (rowData: unknown[]) => ({
        'c:ptCount': { $: { val: String(rowData.length) } },
        'c:pt': Array.from(rowData, (value, index) => ({
            $: { idx: String(index) },
            'c:v': value
        }))
    });

    private addChartToSheetRel = async (id: string) => {
        const draw = await this.xmlTool.readXml('xl/worksheets/_rels/sheet2.xml.rels'); // add new chart to sheet rel

        draw['Relationships']['Relationship'] =
        {
            '$':
            {
                Id: 'rId' + id,
                Type:
                    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
                Target: `../drawings/drawing${id}.xml`
            }
        }

        return this.xmlTool.write(`xl/worksheets/_rels/sheet${id}.xml.rels`, draw);
    }

    private addChartToSheet = async (sheet: { worksheet: { drawing?: { $: { 'r:id': string } } } }, id: string) => {
        sheet['worksheet']['drawing'] = {
            $: {
                'r:id': "rId" + id
            }
        };
        return this.xmlTool.write(`xl/worksheets/sheet${id}.xml`, sheet);
    }

    private addChartToParts = async (chartId: string, drawingId?: string) => {
        const parts = await this.xmlTool.readXml('[Content_Types].xml');

        parts['Types']['Override'].push({
            '$':
            {
                ContentType:
                    'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
                PartName: `/xl/charts/chart${chartId}.xml`
            }
        })
        if (drawingId) parts['Types']['Override'].push({
            '$':
            {
                ContentType: 'application/vnd.openxmlformats-officedocument.drawing+xml',
                PartName: `/xl/drawings/drawing${drawingId}.xml`
            }
        })


        return this.xmlTool.write(`[Content_Types].xml`, parts);
    }

}
