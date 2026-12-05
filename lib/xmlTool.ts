/// <reference types="node" preserve="true" />
import xml2js from 'xml2js';
import JSZip from "jszip";
import fs from 'fs';

export class XmlTool {
    private zip: JSZip;
    private parser: xml2js.Parser;
    private builder: xml2js.Builder;
    private parts: any;

    constructor() {
        this.zip = new JSZip();
        this.parser = new xml2js.Parser({ explicitArray: false });
        this.builder = new xml2js.Builder();
    }

    public getZip = (): JSZip => {
        return this.zip;
    }

    public readOriginal = async (type: 'xlsx' | 'pptx') => {
        let path = __dirname + `/${type}/templates/template.${type}`;

        await new Promise((resolve, reject) => fs.readFile(path, async (err, data) => {
            if (err) {
                console.error(`Template ${path} not read: ${err}`);
                reject(err);
                return;
            };
            return await this.zip.loadAsync(data).then(d => {
                resolve(d);
            })
        }));
    }

    private getPart(file: string): JSZip.JSZipObject {
        const part = this.zip.file(file);
        if (!part) throw new Error(`Office package is missing ${file}`);
        return part;
    }

    public readXml = async (file: string) => {
        return this.getPart(file).async('string').then(data => {
            return this.parser.parseStringPromise(data);
        })
    }

    public readXml2 = async (file: string) => {
        return this.getPart(file).async('arraybuffer').then(data => {
            return this.parser.parseStringPromise(data);
        })
    }

    public write = async (filename: string, data: any) => {
        var xml = this.builder.buildObject(data);
        this.zip.file(filename, Buffer.from(xml), { base64: true });
    }

    public writeBuffer = async (filename: string, data: Buffer) => {
        // var xml = this.builder.buildObject(data);
        this.zip.file(filename, data, { base64: true });
    }

    public writeStr = async (filename: string, data: string) => {
        // var xml = this.builder.buildObject(data);
        this.zip.file(filename, Buffer.from(data), { base64: true });
    }


    public generateBuffer = async (): Promise<Buffer> => {
        return this.zip.generateAsync({ type: 'nodebuffer' });
    }

    public generateFile = async (name: string, type: 'xlsx' | 'pptx'): Promise<Buffer> => {
        const buf = await this.generateBuffer();
        fs.writeFileSync(name + '.' + type, buf);
        return buf;
    }
}
