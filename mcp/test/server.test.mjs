import assert from "node:assert/strict";
import { mkdtemp, readFile, realpath, rm, symlink } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";
import { Client } from "@modelcontextprotocol/client";
import { StdioClientTransport } from "@modelcontextprotocol/client/stdio";
import JSZip from "jszip";
import { PptxGenetator } from "office-chart";

test("the stdio tool fills two charts, validates data, and respects the workspace", async t => {
  const temp = await mkdtemp(join(tmpdir(), "office-chart-mcp-"));
  t.after(() => rm(temp, { recursive: true, force: true }));
  const workspace = await realpath(temp);
  const presentation = new PptxGenetator();
  await presentation.createPresentation();
  const slide = await presentation.createSlide();
  await slide.addTitle("{{sales}}", { x: "1000", y: "1000", cx: "4000000", cy: "3000000" });
  await slide.addSubTitle("{{costs}}", { x: "4500000", y: "1000", cx: "4000000", cy: "3000000" });
  await presentation.generate(join(workspace, "template"), "file");
  const input = join(workspace, "template.pptx");
  const original = await readFile(input);

  const client = new Client({ name: "office-chart-mcp-test", version: "1.0.0" });
  t.after(() => client.close());
  await client.connect(new StdioClientTransport({
    command: process.execPath,
    args: [fileURLToPath(new URL("../server.mjs", import.meta.url)), "--workspace", workspace],
  }));
  const { tools } = await client.listTools();
  assert.deepEqual(tools.map(tool => tool.name).sort(), [
    "create_excel_workbook", "create_powerpoint", "fill_powerpoint_charts",
  ]);

  const options = {
    templatePath: "template.pptx",
    outputPath: "report.pptx",
    charts: [
      { handle: "sales", type: "bar", title: "Sales", data: [{ name: "North", labels: ["Jan", "Feb"], values: [12, 18] }] },
      { handle: "costs", type: "line", title: "Costs", labels: true, data: [["", "Jan", "Feb"], ["North", 6, 8]] },
    ],
  };
  const call = (overrides = {}) => client.callTool({
    name: "fill_powerpoint_charts",
    arguments: { ...options, ...overrides },
  });
  const result = await call();
  assert.equal(result.isError, undefined, JSON.stringify(result));
  assert.equal(result.structuredContent.outputPath, join(workspace, "report.pptx"));
  assert.deepEqual(await readFile(input), original);

  const output = await readFile(result.structuredContent.outputPath);
  const zip = await JSZip.loadAsync(output, { checkCRC32: true });
  const xml = await zip.file(`ppt/slides/slide${slide.id}.xml`).async("string");
  assert.equal((xml.match(/<c:chart\s/g) || []).length, 2);
  assert.doesNotMatch(xml, /\{\{(?:sales|costs)\}\}/);
  const sales = await zip.file("ppt/charts/chart3.xml").async("string");
  const costs = await zip.file("ppt/charts/chart4.xml").async("string");
  assert.match(sales, /<c:barChart>/);
  assert.match(sales, /<c:v>18<\/c:v>/);
  assert.match(costs, /<c:lineChart>/);
  assert.match(costs, /<c:v>8<\/c:v>/);

  const duplicate = await call();
  assert.equal(duplicate.isError, true);
  assert.match(duplicate.content[0].text, /already exists/i);
  assert.deepEqual(await readFile(result.structuredContent.outputPath), output);

  await symlink(dirname(workspace), join(workspace, "outside"), "dir");
  for (const outputPath of ["../outside.pptx", "outside/escaped.pptx"]) {
    const escaped = await call({ outputPath });
    assert.equal(escaped.isError, true);
    assert.match(escaped.content[0].text, /inside the configured workspace/i);
  }
  const invalid = await call({
    outputPath: "invalid.pptx",
    charts: [{ handle: "sales", type: "bar", title: "Wrong", data: [{ name: "North", labels: ["Jan", "Feb"], values: [1] }] }],
  });
  assert.equal(invalid.isError, true);
  await assert.rejects(readFile(join(workspace, "invalid.pptx")), { code: "ENOENT" });

  const create = async (name, args) => {
    const result = await client.callTool({ name, arguments: args });
    assert.equal(result.isError, undefined, JSON.stringify(result));
    const buffer = await readFile(result.structuredContent.outputPath);
    return JSZip.loadAsync(buffer, { checkCRC32: true });
  };
  const excel = await create("create_excel_workbook", {
    outputPath: "sales.xlsx",
    worksheets: [
      {
        name: "Sales",
        rows: [["Quarterly report", "", ""], ["Region", "Jan", "Feb"], ["North", 12, 18], ["South", 9, 14]],
        merges: ["A1:C1"],
        chart: { title: "Sales", type: "bar", range: "A2:C4", categoryLabels: "column", labels: true,
          axes: { x: { majorTickMark: "outside" }, y: { minorTickMark: "inside" } } },
      },
      { name: "Notes", rows: [["Imported from billing"]] },
    ],
  });
  const workbookXml = await excel.file("xl/workbook.xml").async("string");
  assert.match(workbookXml, /name="Sales"/);
  assert.match(workbookXml, /name="Notes"/);
  assert.match(await excel.file("xl/worksheets/sheet9.xml").async("string"), /<mergeCell ref="A1:C1"\/>/);
  const excelChart = await excel.file("xl/charts/chart9.xml").async("string");
  assert.match(excelChart, /<c:majorTickMark val="out"\/>/);
  assert.match(excelChart, /<c:minorTickMark val="in"\/>/);
  assert.match(excelChart, /\$A\$3:\$A\$4/);

  const deck = await create("create_powerpoint", {
    outputPath: "new-deck.pptx",
    slides: [
      { title: "Executive summary", subtitle: "Quarterly sales",
        text: [{ text: "Values are in thousands", options: { y: "8000000" } }],
        table: { rows: [["Region", "Sales"], ["North", 12]] } },
      { title: "Chart",
        chart: { type: "line", title: "Revenue", rgbColors: ["4477AA"],
          data: [{ name: "North", labels: ["Jan", "Feb"], values: [12, 18] }] } },
    ],
  });
  const pptSummary = await deck.file("ppt/slides/slide5.xml").async("string");
  assert.match(pptSummary, /Executive summary/);
  assert.match(pptSummary, /Quarterly sales/);
  assert.match(pptSummary, /Values are in thousands/);
  assert.match(pptSummary, /<a:tbl>/);
  const pptChart = await deck.file("ppt/charts/chart3.xml").async("string");
  assert.match(pptChart, /Revenue/);
  assert.match(pptChart, /val="4477AA"/);
  assert.match(pptChart, /<c:v>18<\/c:v>/);
});
