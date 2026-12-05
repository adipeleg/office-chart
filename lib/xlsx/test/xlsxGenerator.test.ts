import { IData } from '../models/data.model';
import { XlsxGenerator } from './../xlsxGenerator';
import JSZip from 'jszip';
describe('check xlsxGenerator', () => {
    it.each(['bar', 'line', 'scatter'] as const)('sets tick marks on both axes of a %s chart', async type => {
        const gen = new XlsxGenerator();
        await gen.createWorkbook();
        const sheet = await gen.createWorksheet('Ticks');
        await sheet.addTable([[1, 2, 3], [4, 8, 12], [5, 6, 9]]);
        await sheet.addChart({
            title: { name: 'Tick marks' },
            type,
            range: 'A1:C3',
            axes: {
                x: { majorTickMark: 'outside' },
                y: { majorTickMark: 'cross', minorTickMark: 'inside' }
            }
        });

        const zip = await JSZip.loadAsync(await gen.generate('', 'buffer'));
        const chart = await zip.file(`xl/charts/chart${sheet.id}.xml`)!.async('string');
        for (const [position, major, minor] of [['b', 'out', 'none'], ['l', 'cross', 'in']]) {
            const axis = chart.match(new RegExp(`<c:axPos val="${position}"/>[\\s\\S]*?</c:(?:catAx|valAx)>`))?.[0];
            expect(axis).toContain(`<c:majorTickMark val="${major}"/>`);
            expect(axis).toContain(`<c:minorTickMark val="${minor}"/>`);
        }
    });

    it('merges cells before and after table and chart generation', async () => {
        const gen = new XlsxGenerator();
        await gen.createWorkbook();
        const sheet = await gen.createWorksheet('Summary');
        await sheet.mergeCells('$a$1:$c$1');
        await sheet.addTable([
            ['Report', 'Remove this value', ''],
            ['Region', 'Jan', 'Feb'],
            ['North', 12, 18],
            ['South', 9, 14],
            ['Totals', 21, 32]
        ]);
        await sheet.addChart({
            title: { name: 'Monthly sales' }, type: 'bar', range: 'B2:C4', labels: true
        });
        await sheet.mergeCells('A5:A6');
        await sheet.mergeCells('A1:C1');
        await expect(sheet.mergeCells('B1:B2')).rejects.toThrow('overlaps A1:C1');
        await expect(sheet.mergeCells('XFD1:XFE1')).rejects.toThrow('Invalid merge range');

        const zip = await JSZip.loadAsync(await gen.generate('', 'buffer'));
        const worksheet = await zip.file(`xl/worksheets/sheet${sheet.id}.xml`)!.async('string');
        expect(worksheet).toContain('<mergeCells count="2">');
        expect(worksheet).toContain('<mergeCell ref="A1:C1"/>');
        expect(worksheet).toContain('<mergeCell ref="A5:A6"/>');
        expect(worksheet).toMatch(/r="A1"[^>]*>\s*<v>Report<\/v>/);
        expect(worksheet).toMatch(/<c r="B1"[^>]*\/>/);
        expect(worksheet).toMatch(/<\/sheetData>\s*<mergeCells[\s\S]*<\/mergeCells>\s*<drawing /);
        expect(worksheet).toContain('<v>18</v>');
        expect(zip.file(`xl/charts/chart${sheet.id}.xml`)).not.toBeNull();
    });

    it('plots only the requested rows and writes bar series labels before the values', async () => {
        const gen = new XlsxGenerator();
        await gen.createWorkbook();
        const sheet = await gen.createWorksheet('Offset');
        await sheet.addTable([
            ...Array.from({ length: 11 }, () => ['', 0, 0]),
            ['Metric', 'Jan', 'Feb'],
            ['Sales', 2, 4],
            ['Costs', 1, 3]
        ]);
        await sheet.addChart({
            title: { name: 'Offset' },
            type: 'bar',
            range: 'B12:C14',
            labels: true
        });

        const zip = await JSZip.loadAsync(await gen.generate('', 'buffer'));
        const chart = await zip.file(`xl/charts/chart${sheet.id}.xml`)!.async('string');
        expect(chart.match(/<c:ser>/g)).toHaveLength(2);
        expect(chart).toContain("'Offset'!$B$12:$C$12");
        expect(chart).toContain("'Offset'!$B$14:$C$14");
        expect(chart).toMatch(/<c:ser>\s*<c:idx[^>]*\/>\s*<c:order[^>]*\/>\s*<c:tx>/);
    });

    it('writes valid chart properties for the column A range reported in issue #8', async () => {
        const gen = new XlsxGenerator();
        await gen.createWorkbook();
        const sheet = await gen.createWorksheet('Graphs');
        await sheet.addTable([
            Array.from({ length: 21 }, (_, index) => `Header ${index}`),
            ['Product', 'Molecule', ...Array(21).fill(1)],
            ['Product 2', 'Molecule 2', ...Array(21).fill(2)]
        ]);
        await sheet.addChart({
            title: { name: 'Graphs', color: 'blue' },
            type: 'line',
            range: 'A1:U3',
            labels: true,
            rgbColors: ['#8ab4f8', 'invalid']
        });

        const zip = await JSZip.loadAsync(await gen.generate('', 'buffer'));
        const chart = await zip.file(`xl/charts/chart${sheet.id}.xml`)!.async('string');
        const drawingRelationships = await zip.file(`xl/drawings/_rels/drawing${sheet.id}.xml.rels`)!.async('string');
        expect(drawingRelationships).toContain(`Target="../charts/chart${sheet.id}.xml"`);
        expect(chart).toContain("'Graphs'!$A$2:$U$2");
        expect(chart).toContain('val="8ab4f8"');
        expect(chart).not.toMatch(/\$@|val="(?:blue|invalid)"|<c:(?:major|minor)Unit\b/);
    });

    it('uses the first column as categories and preserves row-based formulas for existing callers', async () => {
        const gen = new XlsxGenerator();
        await gen.createWorkbook();
        const columns = await gen.createWorksheet("Column's data");
        const rows = await gen.createWorksheet('Rows');
        const data = [
            ['Month', 'Sales', 'Costs'],
            ['Jan', 2, 3],
            ['Feb', 5, 6]
        ];
        await columns.addTable(data.slice());
        await rows.addTable(data.slice());
        await columns.addChart({
            title: { name: 'Columns' },
            type: 'line',
            range: 'A1:C3',
            labels: true,
            categoryLabels: 'column'
        });
        await rows.addChart({
            title: { name: 'Rows' },
            type: 'line',
            range: 'B1:C3',
            labels: true
        });

        const zip = await JSZip.loadAsync(await gen.generate('', 'buffer'));
        const columnChart = await zip.file(`xl/charts/chart${columns.id}.xml`)!.async('string');
        const rowChart = await zip.file(`xl/charts/chart${rows.id}.xml`)!.async('string');
        expect(columnChart).toContain("'Column''s data'!$A$2:$A$3");
        expect(columnChart).toContain("'Column''s data'!$B$2:$B$3");
        expect(columnChart).toContain("'Column''s data'!$C$2:$C$3");
        expect(columnChart).toContain("'Column''s data'!$B$1</c:f>");
        expect(columnChart).toContain("'Column''s data'!$C$1</c:f>");
        expect(columnChart).toMatch(/<c:varyColors val="0"\/>\s*<c:ser>/);
        expect(rowChart).not.toContain('<c:varyColors');
        expect(rowChart).toContain("'Rows'!$B$1:$C$1");
        expect(rowChart).toContain("'Rows'!$B$2:$C$2");
        expect(rowChart).toContain("'Rows'!$A$2</c:f>");
    });

    it('uses numeric X values and valid worksheet addresses across column Z', async () => {
        const gen = new XlsxGenerator();
        await gen.createWorkbook();
        const sheet = await gen.createWorksheet('Points');
        const row = (x: number, y: number) => [...Array(25).fill(0), x, y];
        await sheet.addTable(Array.from({ length: 13 }, (_, index) => row(index, index * 2)));
        await sheet.addChart({
            title: { name: 'Points' },
            type: 'scatter',
            range: '$Z$12:$AA$13',
            categoryLabels: 'column'
        });

        const zip = await JSZip.loadAsync(await gen.generate('', 'buffer'));
        const chart = await zip.file(`xl/charts/chart${sheet.id}.xml`)!.async('string');
        const worksheet = await zip.file(`xl/worksheets/sheet${sheet.id}.xml`)!.async('string');
        expect(chart).toMatch(/<c:xVal>\s*<c:numRef>\s*<c:f>'Points'!\$Z\$12:\$Z\$13<\/c:f>/);
        expect(chart).toMatch(/<c:yVal>\s*<c:numRef>\s*<c:f>'Points'!\$AA\$12:\$AA\$13<\/c:f>/);
        expect(worksheet).toContain('r="Z12"');
        expect(worksheet).toContain('r="AA13"');
    });

    it('test create xlsx with multi sheets and charts', async () => {
        const gen = new XlsxGenerator();
        await gen.createWorkbook();
        const sheet1 = await gen.createWorksheet("sheet1");
        const sheet2 = await gen.createWorksheet("sheetWithChart2");
        await sheet2.addTable(getShotData());
        const opt: IData = {
            title: {
                name: 'testChart line',
                color: '8ab4f8',
                size: 3000
            },
            range: 'B1:D4',
            type: 'line',
            rgbColors: ['8ab4f8', 'ff7769'],
            labels: true,
            marker: {
                size: 4,
                shape: 'square'
            },
            lineWidth: 20000
        }
        await sheet2.addChart(opt)
        const sheet3 = await gen.createWorksheet("sheet3");

        await sheet3.addTable(getLongData());
        const opt2: IData = {
            title: {
                name: 'testChart bar',
                color: '2d2e30'
            },
            range: 'A1:B4',
            type: 'bar',
            rgbColors: ['8ab4f8', 'ff7769', '1d9f08']

        }
        await sheet3.addChart(opt2)
        const sheet4 = await gen.createWorksheet("sheet4");
        await sheet4.addTable(getShotData());
        const optPie: IData = {
            title: {
                name: 'testChart pie',
                color: '8ab4f8',
                size: 3000
            },
            range: 'B1:D3',
            type: 'pie',
            rgbColors: ['8ab4f8', 'ff7769'],
            labels: true,
            marker: {
                size: 4,
                shape: 'square'
            }
        }
        await sheet4.addChart(optPie);

        const sheet5 = await gen.createWorksheet("sheet5");
        await sheet5.addTable(getShotData());
        const optScatter: IData = {
            title: {
                name: 'testChart scatter',
                color: '8ab4f8',
                size: 3000
            },
            range: 'B1:D3',
            type: 'scatter',
            rgbColors: ['8ab4f8', 'ff7769'],
            labels: true,
            marker: {
                size: 4,
                shape: 'square'
            }
        }
        await sheet5.addChart(optScatter);
        await gen.generate(__dirname + '/test10', 'file');
        // const buffer = await gen.generate(__dirname + '/test9', 'file');
        // console.log(buffer);
    })
})

const getLongData = () => {
    const data: any[][] = [];//[['h1', 'h2', 'h3']];
    for (let i = 0; i < 1000; i++) {
        data.push([i, i + 1, i + 2000])
    }
    return data;
}
const getShotData = () => {
    return [['h', 'b', 'c', 'd'], ['tot', 2, -300, 4], ['sos', 5, 6000, 7], ['bos', 2, 1000, 10]];
    // return [[1, 2, 3, 4], [5, 6, 7, 8], [9, 10, 11, 12]];
}
