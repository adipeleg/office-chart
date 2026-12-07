import { IPPTChartData, IPPTChartDataVal } from './../../xlsx/models/data.model';
import { PptxGenetator } from './../pptxGenerator';
import JSZip from 'jszip';
import { parseStringPromise } from 'xml2js';
describe('create pptx', () => {
    it('keeps legacy chart types, subtitle-based text width and table row sizing', async () => {
        const chartTypes: Record<IPPTChartData['type'], string> = { bar: 'column', line: 'line' };
        expect(Object.keys(chartTypes)).toEqual(['bar', 'line']);

        const deck = new PptxGenetator();
        await deck.createPresentation();
        const slide = await deck.createSlide();
        await slide.addSubTitle('Subtitle', { x: '43210', cx: '8765432' });
        await slide.addText('Body');
        await slide.addTable([['A', 'B'], [1]], { cy: '1234567', rowHeight: 450000 });
        const zip = await JSZip.loadAsync(await deck.generate('', 'buffer'));
        const xml = await zip.file(`ppt/slides/slide${slide.id}.xml`)!.async('string');
        expect(xml.match(/x="43210"/g)).toHaveLength(2);
        expect(xml.match(/cx="8765432"/g)).toHaveLength(2);
        expect(xml.match(/<a:tr h="450000">/g)).toHaveLength(2);
    });

    it('replaces text placeholders with editable charts while preserving the original deck', async () => {
        const deck = new PptxGenetator();
        await deck.createPresentation();
        const slide = await deck.createSlide();
        await slide.addTitle('{{sales}}', { x: '1000', y: '2000', cx: '3000000', cy: '2000000' });
        await slide.addSubTitle('{{costs}}');
        const data = [{ name: 'North', labels: ['Jan', 'Feb'], values: [4, 8] }];
        await slide.addChart({ type: 'line', title: { name: 'Existing chart' }, data });
        const untouched = await deck.createSlide();
        await untouched.addTitle('sales');
        await untouched.addSubTitle('{{no-data}}');

        const source = await JSZip.loadAsync(await deck.generate('', 'buffer'));
        const editedPath = `ppt/slides/slide${slide.id}.xml`;
        const untouchedPath = `ppt/slides/slide${untouched.id}.xml`;
        const original = await source.file(editedPath)!.async('string');
        source.file(editedPath, original.replace('{{sales}}</a:t>', '{{sa</a:t></a:r><a:r><a:t>les}}</a:t>'));
        const input = await source.generateAsync({ type: 'nodebuffer' });

        const output = await PptxGenetator.fillChartPlaceholders(input, [
            { handle: 'sales', type: 'bar', title: 'Sales', data },
            { handle: 'costs', type: 'line', title: { name: 'Costs' }, data }
        ]);
        const result = await JSZip.loadAsync(output, { checkCRC32: true });
        const edited = await result.file(editedPath)!.async('string');
        expect(edited.match(/<p:graphicFrame>/g)).toHaveLength(3);
        expect(edited).not.toContain('{{');
        expect(edited).toMatch(/<a:off[^>]*x="1000"[^>]*y="2000"/);
        expect(edited).toMatch(/<a:ext[^>]*cx="3000000"[^>]*cy="2000000"/);
        expect(await result.file(untouchedPath)!.async('string')).toBe(await source.file(untouchedPath)!.async('string'));
        expect(await result.file('ppt/charts/chart3.xml')!.async('string')).toBe(await source.file('ppt/charts/chart3.xml')!.async('string'));
        const rels = await result.file(`ppt/slides/_rels/slide${slide.id}.xml.rels`)!.async('string');
        for (const id of [4, 5]) {
            expect(edited).toContain(`r:id="rIdChart${id}"`);
            expect(rels).toContain(`Target="../charts/chart${id}.xml"`);
            expect(result.file(`ppt/embeddings/Microsoft_Excel_Sheet${id}.xlsx`)).not.toBeNull();
        }
        const single = await PptxGenetator.fillChartPlaceholders(input, {
            handle: 'sales', type: 'bar', title: 'Sales', data
        });
        const keyed = await PptxGenetator.fillChartPlaceholders(input, {
            sales: { type: 'bar', title: { name: 'Sales' }, data }
        });
        const singleZip = await JSZip.loadAsync(single);
        const keyedZip = await JSZip.loadAsync(keyed);
        expect(await singleZip.file(editedPath)!.async('string')).toBe(await keyedZip.file(editedPath)!.async('string'));
        const generatedChart = await singleZip.file('ppt/charts/chart4.xml')!.async('string');
        expect(generatedChart).toContain('<a:t>Sales</a:t>');
        await expect(PptxGenetator.fillChartPlaceholders(input, {
            missing: { type: 'line', title: { name: 'Missing' }, data }
        })).rejects.toThrow('Chart placeholders not found: missing');
    });

    it('keeps named series and aligns chart formulas and caches with the embedded workbook', async () => {
        const gen = new PptxGenetator();
        await gen.createPresentation();
        const named = await gen.createSlide();
        const data = [{ name: 'Sales', labels: ['Jan', 'Feb'], values: [0, -2.5] }];
        await named.addChart({ type: 'line', title: { name: 'Named' }, data });

        const wide = await gen.createSlide();
        await wide.addChart({
            type: 'bar',
            title: { name: 'Wide' },
            data: [
                Array.from({ length: 28 }, (_, index) => `Week ${index + 1}`),
                Array.from({ length: 28 }, (_, index) => index)
            ],
            labels: false
        });

        const zip = await JSZip.loadAsync(await gen.generate('', 'buffer'));
        const namedChart = await zip.file('ppt/charts/chart3.xml')!.async('string');
        const wideChart = await zip.file('ppt/charts/chart4.xml')!.async('string');
        const readSeries = async (xml: string, type: string) => {
            const chart = await parseStringPromise(xml, { explicitArray: false });
            return chart['c:chartSpace']['c:chart']['c:plotArea'][type]['c:ser'];
        };
        const namedSeries = await readSeries(namedChart, 'c:lineChart');
        const wideSeries = await readSeries(wideChart, 'c:barChart');
        expect(namedSeries['c:tx']['c:strRef']['c:strCache']['c:pt']['c:v']).toBe('Sales');
        expect(namedSeries['c:val']['c:numRef']['c:f']).toBe("'chart3'!$B$2:$C$2");
        expect(namedSeries['c:val']['c:numRef']['c:numCache']['c:pt'].map((point: { 'c:v': string }) => point['c:v'])).toEqual(['0', '-2.5']);
        expect(wideSeries['c:val']['c:numRef']['c:f']).toBe("'chart4'!$A$2:$AB$2");
        expect(wideSeries['c:val']['c:numRef']['c:numCache']['c:pt'].map((point: { 'c:v': string }) => Number(point['c:v'])))
            .toEqual(Array.from({ length: 28 }, (_, index) => index));
        const embedded = await JSZip.loadAsync(await zip.file('ppt/embeddings/Microsoft_Excel_Sheet4.xlsx')!.async('nodebuffer'));
        const worksheet = await embedded.file('xl/worksheets/sheet9.xml')!.async('string');
        expect(worksheet).toMatch(/r="AB2"[^>]*>\s*<v>27<\/v>/);
    });

    it('create pptx with text', async () => {
        const gen = new PptxGenetator();
        await gen.createPresentation();
        const slide = await gen.createSlide();
        slide.addTitle('this is title', {
            x: '0',
            y: '0',
            cx: '4000000',
            cy: '600000',
            color: 'FF0000',
            size: 4000
        });
        slide.addSubTitle('this is subtitle');
        slide.addText('this is text', {
            color: 'FF0000'
        });

        slide.addText('this is text 2', {
            x: '0',
            y: '0',
            size: 5000
        });

        slide.addText('this is text 3', {
            x: '0',
            y: '0',
            color: 'FF0000'
        });

        slide.addText('this is text 4', {
            x: '0',
            y: '0'
        });
        const slide2 = await gen.createSlide();
        await slide2.addTable(getShotData(), {
            x: '1000',
            y: '1000',
            colWidth: 1081250,
            rowHeight: 1059279
        });
        const slide3 = await gen.createSlide();
        await slide3.addTable(getShotData2());
        const slide4 = await gen.createSlide();
        await slide4.addTable(complexData());
        const slide5 = await gen.createSlide();
        const opt: IPPTChartData = {
            title: {
                name: 'testChart line',
                color: '8ab4f8',
                size: 3000
            },
            type: 'line',
            data: getShotData(),
            rgbColors: ['8ab4f8', 'ff7769'],
            labels: false,
            marker: {
                shape: 'circle',
                size: 4
            },
            lineWidth: 20000,
            location: {
                x: '1000',
                y: '1000'
            }
        }
        await slide5.addChart(opt);
        await slide5.addTitle('line chart', {
            x: '0',
            y: '0',
        });
        await slide5.addSubTitle(null);
        const slide6 = await gen.createSlide();
        opt.data = getShotDataLabels();
        opt.labels = true;
        opt.title.name = 'with labels';
        slide6.addTitle(null);
        slide6.addSubTitle(null);
        await slide6.addChart(opt);
        await slide6.addTitle(null);
        await slide6.addSubTitle(null);

        const slide7 = await gen.createSlide();
        opt.data = getShotDataLabels();
        opt.labels = true;
        opt.type = 'bar';
        opt.title.name = 'bar with labels';
        await slide7.addChart(opt);
        await slide7.addTitle(null);
        await slide7.addSubTitle(null);

        const slide8 = await gen.createSlide();
        opt.data = getDataIPPTChartDataVal();
        opt.type = 'line';
        opt.title.name = 'line with labels - new format';
        await slide8.addChart(opt);
        await slide8.addTitle(null);
        await slide8.addSubTitle(null);
        const slide9 = await gen.createSlide();
        opt.data = getDataIPPTChartDataVal();
        opt.type = 'line';
        opt.title.name = 'line with labels - new format';
        await slide9.addChart(addNewData());
        await slide9.addTitle(null);
        await slide9.addSubTitle(null);
        await gen.generate(__dirname + '/test11', 'file');
    })
})

const getShotData = () => {
    return [['', 'b', 'c', 'd', 'e'], [1, 2, 30, 40, 5], [4, 5, -600, 70, 800], [4, 5, -5500, 70, 20]];
}


const getShotDataLabels = () => {
    return [['', 'b', 'c', 'd', 'e'], ['label1', 2, 3, 4, 5], ['label2', 5, 6, 7, 8], ['label3', 4, 6, 8, 10]];
}

const getShotData2 = () => {
    return [[1, 2, 3, 4], [5, 6, 7, 8], [9, 10, 11, 12]];
}

const getShotData3 = () => {
    return [[1, 2], [5, 6], [9, 10]];
}

const getDataIPPTChartDataVal = (): IPPTChartDataVal[] => {
    return [
        {
            name: 'lab1 test',
            values: [1, 2, 3, 4, 5],
            labels: ['h', 'b', 'c', 'd', 'e']
        }, {
            name: 'lab2 test',
            values: [4, 5, 6, 7, 8],
            labels: ['h', 'b', 'c', 'd', 'e']
        }, {
            name: 'lab3 test',
            values: [9, 1, 2, 4, -10],
            labels: ['h', 'b', 'c', 'd', 'e']
        }, {
            name: 'lab4 test',
            values: [9, 1, 2, 4, 10],
            labels: ['h', 'b', 'c', 'd', 'e']
        }, {
            name: 'lab5 test',
            values: [9, 1, 2, -4, 10],
            labels: ['h', 'b', 'c', 'd', 'e']
        }
    ]
}

const addNewData = (): IPPTChartData => {
    return {
        title: { name: 'c over time' },
        type: 'line',
        labels: true,
        marker: {
            size: 4,
            shape: 'circle'
        },
        data: [{
            name: 'c1_long_long_long',
            labels: ['May', 'Aug', 'Nov'],
            values: [17362, 28283, 12842]
        }, {
            name: 'c2_long_long_long long_longlong_longlong_long',
            labels: ['May', 'Aug', 'Nov'],
            values: [-29.548774549586106, -72.19879488464903, -33.88251042578386]
        }, {
            name: 'c3_long_long_long',
            labels: ['May', 'Aug', 'Nov'],
            values: [17362, -282830, 12842]
        }, {
            name: 'c4_long_long_long',
            labels: ['May', 'Aug', 'Nov'],
            values: [173620, 28283, 12842]
        }]
    }
}

const complexData = () => {
    return [
        [
            't1',
            't2',
            't3',
            't4',
            't5',
            't6',
            't7'
        ],
        [
            'd1',
            1402,
            5042,
            -33.2332,
            '2021-10-01',
            '2021-07-01',
            '2021-10-01 Vs 2021-07-01'
        ],
        [
            'd1',
            1544,
            1900,
            -1.2395293,
            '2021-04-01',
            '2021-01-01',
            '2021-04-01 Vs 2021-01-01'
        ],
        [
            'd1',
            3456,
            12345,
            -34.34632423,
            '2021-07-01',
            '2021-04-01',
            '2021-07-01 Vs 2021-04-01'
        ],
        [
            'd2',
            10521,
            15963,
            -34.09133621499718,
            '2021-10-01',
            '2021-07-01',
            '2021-10-01 Vs 2021-07-01'
        ],
        [
            'd2',
            14879,
            21763,
            -31.631668428065982,
            '2021-04-01',
            '2021-01-01',
            '2021-04-01 Vs 2021-01-01'
        ],
        [
            'd2',
            23383,
            84289,
            -72.25853907390051,
            '2021-07-01',
            '2021-04-01',
            '2021-07-01 Vs 2021-04-01'
        ],
        [
            'd3',
            807,
            1172,
            -31.14334470989761,
            '2021-04-01',
            '2021-01-01',
            '2021-04-01 Vs 2021-01-01'
        ],
        [
            'd3',
            1040,
            1095,
            -5.0228310502283104,
            '2021-10-01',
            '2021-07-01',
            '2021-10-01 Vs 2021-07-01'
        ],
        [
            'd3',
            1579,
            4476,
            -64.72296693476318,
            '2021-07-01',
            '2021-04-01',
            '2021-07-01 Vs 2021-04-01'
        ]
    ]
}
