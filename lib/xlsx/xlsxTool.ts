import { XmlTool } from "../xmlTool";

type MergeRange = {
    ref: string;
    firstColumn: number;
    firstRow: number;
    lastColumn: number;
    lastRow: number;
};

export class XlsxTool {
    constructor(private xmlTool: XmlTool) { }

    public addSheetToWb = async (name: string) => {
        const wb = await this.xmlTool.readXml('xl/workbook.xml');
        let count: string;

        if (!Array.isArray(wb.workbook.sheets.sheet)) {
            count = '5';
            wb.workbook.sheets = {
                sheet: [
                    { '$': wb.workbook.sheets.sheet.$ },
                    { '$': { state: 'visible', name: 'Sheet2', sheetId: '2', 'r:id': 'rId' + count } }
                ]
            }

        } else {
            count = wb.workbook.sheets.sheet.length + 4;
            wb.workbook.sheets.sheet.push({
                '$': { state: 'visible', name: name, sheetId: count, 'r:id': 'rId' + count }
            });
        }
        await this.addSheetToParts(count);
        this.xmlTool.write('xl/workbook.xml', wb);
        return count;
    }

    public createSheet = async (id: string) => {
        const resSheet = await this.xmlTool.readXml('xl/worksheets/sheet1.xml');

        delete resSheet.worksheet.drawing

        const WbRel = await this.xmlTool.readXml('xl/_rels/workbook.xml.rels');
        WbRel.Relationships.Relationship.push({
            '$':
            {
                Id: 'rId' + id,
                Type:
                    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
                Target: `worksheets/sheet${id}.xml`
            }
        })


        this.xmlTool.write(`xl/worksheets/sheet${id}.xml`, resSheet);
        this.xmlTool.write('xl/_rels/workbook.xml.rels', WbRel);
        return resSheet;
    }

    public removeTemplateSheets = async () => {
        const wb = await this.xmlTool.readXml('xl/workbook.xml');

        wb.workbook.sheets.sheet = wb.workbook.sheets.sheet.filter((it: { $: { name: string } }) => {
            return 'SheetTemplate' !== it.$.name.toString() &&
                'barTemplate' !== it.$.name.toString() &&
                'lineTemplate' !== it.$.name.toString() &&
                'pieTemplate' !== it.$.name.toString() &&
                'scatterTemplate' !== it.$.name.toString();
        })

        return this.xmlTool.write('xl/workbook.xml', wb);
    }

    public writeTable = async (sheet: any, data: any[][], id: string) => {
        const sheetWithTable = await this.xmlTool.readXml('xl/worksheets/sheet2.xml');
        const rowTemplate = sheetWithTable.worksheet.sheetData.row[0];
        const header = data.shift();
        if (!header) throw new Error('A worksheet table requires a header row');

        const rows: any[] = [];
        rows.push(this.addRow(header, JSON.parse(JSON.stringify(rowTemplate)), 1));
        data.forEach((data, idx) => {
            rows.push(this.addRow(data, JSON.parse(JSON.stringify(rowTemplate)), idx + 2));
        })
        sheet.worksheet.sheetData = { row: rows };
        for (const merge of sheet.worksheet.mergeCells?.mergeCell || []) {
            this.clearMergedValues(rows, this.parseMergeRange(merge.$.ref));
        }

        await this.addSharedStrings(data);

        return this.xmlTool.write(`xl/worksheets/sheet${id}.xml`, sheet);
    }

    public async mergeCells(sheet: any, range: string, id: string): Promise<void> {
        const merge = this.parseMergeRange(range);
        const worksheet = sheet.worksheet;
        const existing = worksheet.mergeCells?.mergeCell || [];
        for (const entry of existing) {
            if (entry.$.ref === merge.ref) return;
            const other = this.parseMergeRange(entry.$.ref);
            if (merge.firstColumn <= other.lastColumn && other.firstColumn <= merge.lastColumn &&
                merge.firstRow <= other.lastRow && other.firstRow <= merge.lastRow) {
                throw new Error(`Merge range ${merge.ref} overlaps ${other.ref}`);
            }
        }

        const entries = [...existing, { $: { ref: merge.ref } }];
        // After sheetData and before drawing, regardless of which operation ran first.
        const { drawing, ...parts } = worksheet;
        sheet.worksheet = { ...parts, mergeCells: { $: { count: entries.length }, mergeCell: entries } };
        if (drawing) sheet.worksheet.drawing = drawing;
        this.clearMergedValues(worksheet.sheetData?.row || [], merge);
        await this.xmlTool.write(`xl/worksheets/sheet${id}.xml`, sheet);
    }

    private parseMergeRange(range: string): MergeRange {
        const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*):\$?([A-Z]{1,3})\$?([1-9]\d*)$/i.exec(range.trim());
        if (!match) throw new Error(`Invalid merge range: ${range}`);
        const [, startColumn, startRow, endColumn, endRow] = match;
        const firstColumn = getColumnNumber(startColumn);
        const lastColumn = getColumnNumber(endColumn);
        const firstRow = Number(startRow);
        const lastRow = Number(endRow);
        if (firstColumn > lastColumn || firstRow > lastRow || lastColumn > 16384 || lastRow > 1048576 ||
            (firstColumn === lastColumn && firstRow === lastRow)) {
            throw new Error(`Invalid merge range: ${range}`);
        }
        return { ref: `${startColumn.toUpperCase()}${firstRow}:${endColumn.toUpperCase()}${lastRow}`,
            firstColumn, firstRow, lastColumn, lastRow };
    }

    private clearMergedValues(rows: any[], merge: MergeRange) {
        for (const row of rows) {
            const rowNumber = Number(row.$.r);
            if (rowNumber < merge.firstRow || rowNumber > merge.lastRow) continue;
            for (const cell of row.c) {
                const column = getColumnNumber(cell.$.r.replace(/\d+$/, ''));
                if (column < merge.firstColumn || column > merge.lastColumn ||
                    (rowNumber === merge.firstRow && column === merge.firstColumn)) continue;
                delete cell.v;
                delete cell.$.t;
            }
        }
    }

    private addRow(rowData: any[], rowTemplate: any, index: number) {
        rowTemplate.$.r = index;
        const cols: any[] = [];
        rowData.forEach((data, col) => {
            const type = typeof data === 'string' ? 's' : '';
            const c: { $: { r: string; s: string; t?: string }; v: unknown } = { '$': { r: getColumnName(col + 1) + index, s: '1' }, v: data }
            if (type === 's') {
                c.$['t'] = 'str';
            }
            cols.push(c)
        })

        rowTemplate.c = cols;
        return rowTemplate;
    }

    private addSharedStrings = async (data: any[][]) => {
        const str = await this.xmlTool.readXml('xl/sharedStrings.xml');
        data.forEach(row => {
            row.forEach(element => {
                if (typeof element === 'string') {
                    const inside = str['sst']['si'].find((it: { t?: string }) => {
                        return it.t === element;
                    })
                    if (!inside) {
                        str['sst']['si'].push({
                            t: element
                        })
                        str['sst'].$.uniqueCount++;
                    }
                }
            })
        })

        await this.xmlTool.write('xl/sharedStrings.xml', str);
    }

    private addSheetToParts = async (id: string) => {
        const parts = await this.xmlTool.readXml('[Content_Types].xml');

        parts['Types']['Override'].push({
            '$':
            {
                ContentType:
                    'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
                PartName: `/xl/worksheets/sheet${id}.xml`
            }
        })

        return this.xmlTool.write(`[Content_Types].xml`, parts);
    }

}

export function getColumnName(column: number): string {
    let name = '';
    while (column > 0) {
        column--;
        name = String.fromCharCode(65 + column % 26) + name;
        column = Math.floor(column / 26);
    }
    return name;
}

export function getColumnNumber(name: string): number {
    return Array.from(name.toUpperCase())
        .reduce((number, letter) => number * 26 + letter.charCodeAt(0) - 64, 0);
}
