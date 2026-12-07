import { ChartStyleOptions, ChartType, ExcelChartAxisOptions, ExcelChartOptions, PowerPointChartOptions } from "./models/data.model";
import { XmlTool } from "../xmlTool";
import { getColumnName, getColumnNumber } from "./xlsxTool";

type ChartAxis = {
    'c:axPos': { $: { val: string } };
} & Partial<Record<'c:majorTickMark' | 'c:minorTickMark', { $: { val: string } }>>;

export class ChartTool {
    constructor(private xmlTool: XmlTool) { }

    public addChart = async (sheet: any, sheetName: string, opt: ExcelChartOptions, id: string) => {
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

    public async readChartTemplate(type: ChartType) {
        const templates = new XmlTool();
        await templates.readOriginal('xlsx');
        return templates.readXml(`xl/charts/chart${this.getChartNum(type)}.xml`);
    }

    private getChartNum = (type: ChartType) => {
        switch (type) {
            case 'combo':
            case 'bar':
                return 1;
            case 'area':
            case 'line':
                return 2;
            case 'doughnut':
            case 'pie':
                return 3;
            case 'scatter':
                return 4;
        }
    }

    public buildChart = (readChart: any, opt: ExcelChartOptions | PowerPointChartOptions, sheetName: string) => {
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

        const sourceTypes: Partial<Record<ChartType, ChartType>> = { area: 'line', doughnut: 'pie', combo: 'bar' };
        const templateType = sourceTypes[opt.type] ?? opt.type;
        const chartType = `c:${templateType}Chart`;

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
                if (axisKey === 'c:valAx' && position !== 'b' && position !== 't' &&
                    opt.grouping === 'percentStacked' && ['bar', 'line', 'area'].includes(opt.type)) {
                    const valueAxis = axis as ChartAxis & Record<string, any>;
                    delete valueAxis['c:majorUnit'];
                    delete valueAxis['c:minorUnit'];
                    delete valueAxis['c:scaling']['c:max'];
                    delete valueAxis['c:scaling']['c:min'];
                    return this.formatAxis(axis, { numberFormat: '0%', ...options }, false);
                }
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
        const group = plotArea[chartType];
        const templateSeries = [].concat(group['c:ser'])[0];
        const builtSeries: any[] = [];
        const seriesCount = Number(rowNum) - firstRow;
        if (opt.type === 'combo' && (opt.seriesTypes?.length !== seriesCount ||
            !opt.seriesTypes.includes('bar') || !opt.seriesTypes.includes('line') ||
            opt.seriesTypes.some(type => type !== 'bar' && type !== 'line'))) {
            throw new Error('Combo charts require one seriesTypes entry per series, including column (bar) and line');
        }
        if (opt.type === 'doughnut' && opt.holeSize !== undefined &&
            (!Number.isInteger(opt.holeSize) || opt.holeSize < 10 || opt.holeSize > 90)) {
            throw new Error('Doughnut holeSize must be an integer from 10 to 90');
        }

        const firstColumnIndex = getColumnNumber(firstCol) - 1;
        const lastColumnIndex = getColumnNumber(lastCol);
        const labelColumn = getColumnName(firstColumnIndex);
        for (let i = firstRow; i < parseInt(rowNum); i++) {
            const seriesRow = chartData?.[i];
            const data = JSON.parse(JSON.stringify(templateSeries));
            const { 'c:idx': idx, 'c:order': order, 'c:tx': tx, ...chartSeries } = data;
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

            const seriesIndex = i - firstRow;
            const type = opt.type === 'combo' ? opt.seriesTypes![seriesIndex] : opt.type;
            const series = this.buildSeries(d, type, opt, opt.type === 'combo' ? seriesIndex : i - 1);
            builtSeries.push(series);
        }

        group['c:ser'] = builtSeries;
        const chartGroups: Record<string, any> = {};
        if (opt.type === 'combo') {
            chartGroups['c:barChart'] = this.buildGroup(group, 'bar',
                builtSeries.filter((_, index) => opt.seriesTypes![index] === 'bar'), opt);
            chartGroups['c:lineChart'] = this.buildGroup({ 'c:axId': group['c:axId'] }, 'line',
                builtSeries.filter((_, index) => opt.seriesTypes![index] === 'line'), { ...opt, grouping: undefined });
        } else {
            chartGroups[`c:${opt.type}Chart`] = this.buildGroup(group, opt.type, builtSeries, opt);
        }
        chart['c:plotArea'] = Object.fromEntries(Object.entries(plotArea).flatMap(([key, value]) =>
            key === chartType ? Object.entries(chartGroups) : [[key, value]]));
        if (plotArea['c:valAx'] && opt.type !== 'scatter' && chart['c:legend']) {
            delete chart['c:legend']['c:layout'];
        }
        return readChart;
    }

    private buildSeries(series: any, type: ChartType, options: ChartStyleOptions, index: number) {
        const color = this.getRgbColor(options.rgbColors?.[index]);
        if (type === 'line' && options.seriesTypes) {
            delete series['c:invertIfNegative'];
            delete series['c:spPr'];
        }
        if (type === 'area') {
            delete series['c:marker'];
            delete series['c:smooth'];
            delete series['c:dLbls'];
        }
        if (type === 'line' || type === 'scatter' || type === 'area' || type === 'bar') {
            const style = series['c:spPr'] ??= {};
            const line = style['a:ln'] ??= {};
            if (type === 'line' || (type === 'scatter' && options.lineWidth)) {
                line.$ = { ...line.$, w: options.lineWidth || 30000 };
            }
            if (color) {
                if (type === 'area' || type === 'bar' || (type === 'line' && style['a:solidFill'])) {
                    const { 'a:solidFill': fill, 'a:noFill': noFill, 'a:gradFill': gradient,
                        'a:blipFill': picture, 'a:pattFill': pattern, 'a:grpFill': groupFill, ...rest } = style;
                    series['c:spPr'] = { 'a:solidFill': this.solidFill(color), ...rest };
                }
                // Scatter templates start with invisible lines. Width explicitly enables a line.
                if (type !== 'scatter' || options.lineWidth) {
                    delete line['a:noFill'];
                    line['a:solidFill'] = this.solidFill(color);
                }
            }
            if (type === 'scatter' && options.lineWidth && line['a:noFill']) {
                delete line['a:noFill'];
                line['a:solidFill'] = { 'a:schemeClr': { $: { val: 'accent1' } } };
            }
            if ((type === 'line' || type === 'scatter') && (options.marker || (type === 'scatter' && color))) {
                const marker = series['c:marker'];
                const symbol = options.marker
                    ? options.marker.shape ?? 'circle'
                    : marker?.['c:symbol']?.$.val ?? 'circle';
                const size = options.marker
                    ? options.marker.size ?? 4
                    : marker?.['c:size']?.$.val ?? 4;
                const markerStyle = marker?.['c:spPr'] ?? {};
                delete markerStyle['a:noFill'];
                const { 'a:solidFill': fill, 'a:ln': markerLine, ...rest } = markerStyle;
                const { $: lineAttributes, 'a:noFill': noStroke, 'a:solidFill': stroke, ...lineEffects } = markerLine ?? {};
                series['c:marker'] = {
                    'c:symbol': this.chartValue(symbol),
                    'c:size': this.chartValue(size),
                    'c:spPr': {
                        ...(color || fill ? { 'a:solidFill': color ? this.solidFill(color) : fill } : {}),
                        ...(markerLine || color ? { 'a:ln': color
                            ? { ...(lineAttributes && { $: lineAttributes }), 'a:solidFill': this.solidFill(color), ...lineEffects }
                            : markerLine } : {}),
                        ...rest
                    }
                };
            }
        }

        const points = options.sliceColors;
        if ((type === 'pie' || type === 'doughnut') && points?.length) {
            series['c:dPt'] = points.flatMap((entry, point) => {
                const fill = this.getRgbColor(entry);
                return fill ? [{ 'c:idx': this.chartValue(point), 'c:spPr': { 'a:solidFill': this.solidFill(fill) } }] : [];
            });
        }
        if (options.dataLabels !== undefined) delete series['c:dLbls'];

        // Keep optional elements in the order required by DrawingML.
        const fields = ['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'marker', 'dPt', 'dLbls',
            'trendline', 'errBars', 'cat', 'val', 'xVal', 'yVal', 'smooth', 'extLst'];
        return Object.fromEntries(fields.flatMap(field => {
            const key = `c:${field}`;
            return series[key] === undefined ? [] : [[key, series[key]]];
        }));
    }

    private buildGroup(template: any, type: ChartType, series: any[], options: ChartStyleOptions) {
        const labels = options.dataLabels;
        const dataLabels = labels === undefined ? template['c:dLbls'] : {
            ...(typeof labels === 'object' && labels.numberFormat ? {
                'c:numFmt': { $: { formatCode: labels.numberFormat, sourceLinked: 0 } }
            } : {}),
            'c:showLegendKey': this.chartValue(0),
            'c:showVal': this.chartValue(labels === false ? 0 : 1),
            'c:showCatName': this.chartValue(0),
            'c:showSerName': this.chartValue(0),
            'c:showPercent': this.chartValue(0),
            'c:showBubbleSize': this.chartValue(0)
        };
        const content = { 'c:ser': series, ...(dataLabels && { 'c:dLbls': dataLabels }) };
        const grouping = options.grouping && this.chartValue(options.grouping);
        if (type === 'doughnut') return {
            'c:varyColors': template['c:varyColors'],
            ...content,
            'c:firstSliceAng': template['c:firstSliceAng'],
            'c:holeSize': this.chartValue(options.holeSize ?? 50)
        };
        if (type === 'area') return {
            'c:grouping': grouping || this.chartValue('standard'),
            ...content,
            'c:axId': template['c:axId']
        };
        if (type === 'bar' && grouping) return {
            'c:barDir': template['c:barDir'],
            'c:grouping': grouping,
            'c:varyColors': this.chartValue(0),
            ...content,
            'c:gapWidth': template['c:gapWidth'],
            'c:overlap': this.chartValue(100),
            'c:axId': template['c:axId']
        };
        if (type === 'line' && (grouping || options.seriesTypes)) return {
            'c:grouping': grouping || this.chartValue('standard'),
            'c:varyColors': this.chartValue(0),
            ...content,
            ...(options.marker && { 'c:marker': this.chartValue(1) }),
            'c:axId': template['c:axId']
        };
        return Object.fromEntries(Object.entries(template).flatMap(([key, value]) =>
            key === 'c:ser' ? Object.entries(content) : key === 'c:dLbls' ? [] : [[key, value]]));
    }

    private chartValue(value: string | number) {
        return { $: { val: value } };
    }

    private solidFill(color: string) {
        return { 'a:srgbClr': this.chartValue(color) };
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
