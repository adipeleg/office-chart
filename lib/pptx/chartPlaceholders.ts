import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { Builder } from 'xml2js';
import { promises as fs } from 'fs';
import { posix as path } from 'path';
import { XmlTool } from '../xmlTool';
import { ChartTool } from '../xlsx/chartTool';
import { PowerPointChartOptions, PowerPointChartPlaceholder, PowerPointChartPlaceholderInput, PptxTemplateContent } from '../xlsx/models/data.model';
import { XlsxGenerator } from '../xlsx/xlsxGenerator';
import { PptGraphicTool } from './pptGraphicTool';

const presentationNs = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const chartNs = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const officeRelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRelNs = 'http://schemas.openxmlformats.org/package/2006/relationships';
const contentTypesNs = 'http://schemas.openxmlformats.org/package/2006/content-types';

function chartTargets(charts: PowerPointChartPlaceholderInput): Map<string, Omit<PowerPointChartOptions, 'location'>> {
    const definitions: readonly PowerPointChartPlaceholder[] | undefined = Array.isArray(charts)
        ? charts
        : 'handle' in charts && typeof charts.handle === 'string' ? [charts as PowerPointChartPlaceholder] : undefined;
    if (!definitions) return new Map(Object.entries(charts));

    const targets = new Map<string, Omit<PowerPointChartOptions, 'location'>>();
    for (const { handle, title, ...options } of definitions) {
        const key = handle.trim();
        if (!key || /[{}]/.test(key)) throw new Error('Chart handles must be nonempty text without braces');
        if (targets.has(key)) throw new Error(`Duplicate chart handle: ${key}`);
        targets.set(key, { ...options, title: typeof title === 'string' ? { name: title } : title });
    }
    return targets;
}

function children(parent: Element, namespace: string, name: string): Element[] {
    return Array.from(parent.childNodes).filter((node): node is Element => {
        return node.nodeType === 1 && (node as Element).namespaceURI === namespace &&
            (node as Element).localName === name;
    });
}

function append(parent: Element, namespace: string, name: string, attrs: Record<string, string> = {}) {
    const element = parent.ownerDocument.createElementNS(namespace, name);
    for (const [key, value] of Object.entries(attrs)) element.setAttribute(key, value);
    parent.appendChild(element);
    return element;
}

function markerName(shape: Element) {
    const body = children(shape, presentationNs, 'txBody')[0];
    const paragraphs = body ? children(body, drawingNs, 'p') : [];
    if (paragraphs.length !== 1) return undefined;
    const text = Array.from(paragraphs[0].getElementsByTagNameNS(drawingNs, 't'))
        .map(run => run.textContent).join('').trim();
    return /^\{\{\s*([^{}]+?)\s*\}\}$/.exec(text)?.[1];
}

function markerFrame(shape: Element, name: string, kind: 'Chart' | 'Table') {
    const id = shape.getElementsByTagNameNS(presentationNs, 'cNvPr').item(0)?.getAttribute('id');
    const transform = shape.getElementsByTagNameNS(drawingNs, 'xfrm').item(0);
    const offset = transform?.getElementsByTagNameNS(drawingNs, 'off').item(0);
    const size = transform?.getElementsByTagNameNS(drawingNs, 'ext').item(0);
    const x = offset?.getAttribute('x');
    const y = offset?.getAttribute('y');
    const cx = size?.getAttribute('cx');
    const cy = size?.getAttribute('cy');
    if (!id || !x || !y || !cx || !cy || !/^-?\d+$/.test(x) || !/^-?\d+$/.test(y) ||
        !/^[1-9]\d*$/.test(cx) || !/^[1-9]\d*$/.test(cy)) {
        throw new Error(`${kind} placeholder "{{${name}}}" needs an explicitly positioned text box with a nonzero size`);
    }

    const frame = shape.ownerDocument.createElementNS(presentationNs, 'p:graphicFrame');
    const properties = append(frame, presentationNs, 'p:nvGraphicFramePr');
    append(properties, presentationNs, 'p:cNvPr', { id, name });
    append(properties, presentationNs, 'p:cNvGraphicFramePr');
    append(properties, presentationNs, 'p:nvPr');
    const position = append(frame, presentationNs, 'p:xfrm');
    append(position, drawingNs, 'a:off', { x, y });
    append(position, drawingNs, 'a:ext', { cx, cy });
    return { frame, position: { x, y, cx, cy } };
}

function replaceText(shape: Element, value: string) {
    const paragraph = shape.getElementsByTagNameNS(drawingNs, 'p').item(0)!;
    const runs = Array.from(paragraph.getElementsByTagNameNS(drawingNs, 't'));
    runs[0].textContent = value;
    for (const run of runs.slice(1)) run.textContent = '';
}

export interface ChartPlaceholderReplacement {
    handle: string;
    count: number;
    slideNumbers: number[];
}

export async function fillChartPlaceholders(input: string | Buffer, charts: PowerPointChartPlaceholderInput) {
    return fillPowerPointTemplate(input, { charts });
}

export async function fillPowerPointTemplate(input: string | Buffer, content: PptxTemplateContent) {
    type Target = { kind: 'chart'; options: Omit<PowerPointChartOptions, 'location'> }
        | { kind: 'text'; value: string }
        | { kind: 'table'; rows: ReadonlyArray<ReadonlyArray<string | number>> };
    const targets = new Map<string, Target>();
    const addTarget = (handle: string, value: Target) => {
        const name = handle.trim();
        if (!name || /[{}]/.test(name)) throw new Error('Placeholder handles must be nonempty text without braces');
        if (targets.has(name)) throw new Error(`Duplicate placeholder handle: ${name}`);
        targets.set(name, value);
    };
    if (content.charts) {
        for (const [handle, options] of chartTargets(content.charts)) addTarget(handle, { kind: 'chart', options });
    }
    for (const [handle, value] of Object.entries(content.text ?? {})) addTarget(handle, { kind: 'text', value });
    for (const [handle, rows] of Object.entries(content.tables ?? {})) addTarget(handle, { kind: 'table', rows });
    const xml = new XmlTool();
    const zip = xml.getZip();
    await zip.loadAsync(typeof input === 'string' ? await fs.readFile(input) : input);

    const parser = new DOMParser({
        errorHandler: {
            error: (message: string) => { throw new Error(message); },
            fatalError: (message: string) => { throw new Error(message); }
        }
    });
    const serializer = new XMLSerializer();
    const serialize = (document: Document) => serializer.serializeToString(
        document, false, undefined, { requireWellFormed: true }
    );
    const read = async (part: string): Promise<Document> => {
        const file = zip.file(part);
        if (!file) throw new Error(`PowerPoint package is missing ${part}`);
        const document = parser.parseFromString(await file.async('string'), 'application/xml');
        // xmldom 0.8 represents the XML declaration as a processing instruction.
        // The modified part is written as UTF-8, which does not need a declaration.
        if (document.firstChild?.nodeType === 7 && document.firstChild.nodeName === 'xml') {
            document.removeChild(document.firstChild);
        }
        return document;
    };

    const presentationPart = 'ppt/presentation.xml';
    const presentation = await read(presentationPart);
    if (presentation.documentElement.namespaceURI !== presentationNs) {
        throw new Error('Chart placeholders require a standard .pptx presentation');
    }
    const slideRels = await read('ppt/_rels/presentation.xml.rels');
    const slideParts = new Map(children(slideRels.documentElement, packageRelNs, 'Relationship')
        .filter(rel => rel.getAttribute('Type') === `${officeRelNs}/slide`)
        .map(rel => [rel.getAttribute('Id'), rel.getAttribute('Target')]));
    const remaining = new Set(targets.keys());
    const matches = [];
    const slides = Array.from(presentation.getElementsByTagNameNS(presentationNs, 'sldId'));
    for (const [index, slide] of slides.entries()) {
        const target = slideParts.get(slide.getAttributeNS(officeRelNs, 'id'));
        if (!target) throw new Error('PowerPoint package is missing a slide relationship');
        const part = target.startsWith('/') ? target.slice(1) : path.join(path.dirname(presentationPart), target);
        const document = await read(part);
        const tree = document.getElementsByTagNameNS(presentationNs, 'spTree').item(0);
        if (!tree) continue;
        const shapes = children(tree, presentationNs, 'sp');
        const placeholders = [];
        for (const shape of shapes) {
            const name = markerName(shape);
            const target = name === undefined ? undefined : targets.get(name);
            if (name === undefined || !target) continue;
            placeholders.push({ shape, name, target, tree });
            remaining.delete(name);
        }
        if (placeholders.length) matches.push({ part, document, placeholders, slideNumber: index + 1 });
    }

    if (remaining.size) {
        const chartOnly = Array.from(targets.values()).every(target => target.kind === 'chart');
        throw new Error(`${chartOnly ? 'Chart placeholders' : 'Placeholders'} not found: ${Array.from(remaining).join(', ')}`);
    }
    const replacements = new Map<string, ChartPlaceholderReplacement>();
    if (!matches.length) return { buffer: await xml.generateBuffer(), replacements: [] };

    const typesPart = '[Content_Types].xml';
    const types = await read(typesPart);
    const registeredParts = new Set(children(types.documentElement, contentTypesNs, 'Override')
        .map(override => override.getAttribute('PartName')));
    const templates = new XmlTool();
    await templates.readOriginal('pptx');
    const graphics = new PptGraphicTool(xml, new XlsxGenerator(), new ChartTool(xml));
    let chartId = 0;
    for (const { part, document, placeholders, slideNumber } of matches) {
        const relPart = path.join(path.dirname(part), '_rels', path.basename(part) + '.rels');
        const relationships = zip.file(relPart)
            ? await read(relPart)
            : parser.parseFromString(`<Relationships xmlns="${packageRelNs}"/>`, 'application/xml');
        const relationshipIds = new Set(children(relationships.documentElement, packageRelNs, 'Relationship')
            .map(rel => rel.getAttribute('Id')));
        for (const { shape, name, target, tree } of placeholders) {
            if (target.kind === 'text') {
                replaceText(shape, target.value);
            } else if (target.kind === 'table') {
                const { frame, position } = markerFrame(shape, name, 'Table');
                const table = await graphics.buildTableFrame(target.rows, position, templates, true);
                const builder = new Builder({ headless: true });
                const markup = builder.buildObject({
                    'a:graphic': { $: { 'xmlns:a': drawingNs }, ...table['a:graphic'] }
                });
                const graphic = parser.parseFromString(markup, 'application/xml').documentElement;
                frame.appendChild(document.importNode(graphic, true));
                tree.replaceChild(frame, shape);
            } else {
                let chartPart: string;
                let embeddingPart: string;
                let relationshipId: string;
                do {
                    chartId++;
                    chartPart = `ppt/charts/chart${chartId}.xml`;
                    embeddingPart = `ppt/embeddings/Microsoft_Excel_Sheet${chartId}.xlsx`;
                    relationshipId = `rIdChart${chartId}`;
                } while (zip.file(chartPart) || zip.file(embeddingPart) ||
                    zip.file(`ppt/charts/_rels/chart${chartId}.xml.rels`) ||
                    registeredParts.has('/' + chartPart) || registeredParts.has('/' + embeddingPart) ||
                    relationshipIds.has(relationshipId));
                const { frame } = markerFrame(shape, name, 'Chart');
                const graphic = append(frame, drawingNs, 'a:graphic');
                const data = append(graphic, drawingNs, 'a:graphicData', { uri: chartNs });
                append(data, chartNs, 'c:chart').setAttributeNS(officeRelNs, 'r:id', relationshipId);
                await graphics.writeChartParts(target.options, chartId, templates);
                append(types.documentElement, contentTypesNs, 'Override', {
                    PartName: '/' + chartPart,
                    ContentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
                });
                append(types.documentElement, contentTypesNs, 'Override', {
                    PartName: '/' + embeddingPart,
                    ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                });
                append(relationships.documentElement, packageRelNs, 'Relationship', {
                    Id: relationshipId,
                    Type: `${officeRelNs}/chart`,
                    Target: path.relative(path.dirname(part), chartPart)
                });
                tree.replaceChild(frame, shape);
            }
            let replacement = replacements.get(name);
            if (!replacement) {
                replacement = { handle: name, count: 0, slideNumbers: [] };
                replacements.set(name, replacement);
            }
            replacement.count++;
            if (!replacement.slideNumbers.includes(slideNumber)) replacement.slideNumbers.push(slideNumber);
        }
        zip.file(part, serialize(document));
        if (placeholders.some(({ target }) => target.kind === 'chart')) zip.file(relPart, serialize(relationships));
    }
    if (chartId) zip.file(typesPart, serialize(types));
    return { buffer: await xml.generateBuffer(), replacements: Array.from(replacements.values()) };
}
