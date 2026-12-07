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

test("the stdio tools fill templates, create multi-object files, and respect the workspace", async t => {
  const temp = await mkdtemp(join(tmpdir(), "office-chart-mcp-"));
  t.after(() => rm(temp, { recursive: true, force: true }));
  const workspace = await realpath(temp);
  const presentation = new PptxGenetator();
  await presentation.createPresentation();
  const slide = await presentation.createSlide();
  await slide.addTitle("{{sales}}", { x: "1000", y: "1000", cx: "4000000", cy: "3000000" });
  await slide.addSubTitle("{{costs}}", { x: "4500000", y: "1000", cx: "4000000", cy: "3000000" });
  await slide.addText("{{sales}}", { x: "1000", y: "3100000", cx: "4000000", cy: "3000000" });
  const secondSlide = await presentation.createSlide();
  await secondSlide.addTitle("{{sales}}");
  await secondSlide.addSubTitle("{{trend}}");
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
    "create_excel_workbook", "create_powerpoint", "fill_powerpoint_charts", "fill_powerpoint_template",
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
  assert.deepEqual(result.structuredContent.replacements, [
    { handle: "sales", count: 3, slideNumbers: [1, 2] },
    { handle: "costs", count: 1, slideNumbers: [1] },
  ]);
  assert.equal(result.content[0].text, `Saved PowerPoint presentation to ${join(workspace, "report.pptx")}`);
  assert.match(result.content[1].text, /sales: 3 replacements \(slides 1, 2\)/);
  assert.deepEqual(await readFile(input), original);

  const output = await readFile(result.structuredContent.outputPath);
  const zip = await JSZip.loadAsync(output, { checkCRC32: true });
  const xml = await zip.file(`ppt/slides/slide${slide.id}.xml`).async("string");
  assert.equal((xml.match(/<c:chart\s/g) || []).length, 3);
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
  const mixed = await create("fill_powerpoint_template", {
    templatePath: "template.pptx",
    outputPath: "mixed.pptx",
    text: { costs: "Costs & revenue" },
    tables: { sales: [["Region", "Sales"], ["North", 12]] },
    charts: [{ handle: "trend", type: "line", title: "Trend", data: [["Jan", "Feb"], [12, 18]] }],
  });
  const firstMixedSlide = await mixed.file(`ppt/slides/slide${slide.id}.xml`).async("string");
  const secondMixedSlide = await mixed.file(`ppt/slides/slide${secondSlide.id}.xml`).async("string");
  assert.match(firstMixedSlide, /Costs &amp; revenue/);
  assert.equal((firstMixedSlide.match(/<a:tbl>/g) ?? []).length, 2);
  assert.match(secondMixedSlide, /<a:tbl>/);
  assert.match(secondMixedSlide, /<c:chart\s/);
  assert.doesNotMatch(firstMixedSlide + secondMixedSlide, /\{\{/);
  const excel = await create("create_excel_workbook", {
    outputPath: "sales.xlsx",
    worksheets: [
      {
        name: "Sales",
        rows: [["Quarterly report", "", ""], ["Region", "Jan", "Feb"], ["North", 12, 18], ["South", 9, 14]],
        merges: ["A1:C1"],
        chart: { title: "Sales", type: "bar", range: "A2:C4", categoryLabels: "column", labels: true,
          axes: { x: { majorTickMark: "outside" }, y: { minorTickMark: "inside" } } },
        charts: [{ title: "Sales trend", type: "line", range: "A2:C4", categoryLabels: "column", labels: true,
          anchor: { row: 25, column: 3 } }],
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

  const drawing = await excel.file("xl/drawings/drawing9.xml").async("string");
  const drawingRels = await excel.file("xl/drawings/_rels/drawing9.xml.rels").async("string");
  assert.equal((drawing.match(/<xdr:oneCellAnchor>/g) ?? []).length, 2);
  assert.match(drawing, /<xdr:row>25<\/xdr:row>/);
  assert.match(drawingRels, /Id="rId9"[^>]*Target="..\/charts\/chart9.xml"/);
  assert.match(drawingRels, /chart9_2.xml/);
  assert.match(await excel.file("xl/charts/chart9_2.xml").async("string"), /Sales trend/);

  const deck = await create("create_powerpoint", {
    outputPath: "new-deck.pptx",
    slides: [
      { title: "Executive summary", subtitle: "Quarterly sales",
        text: [{ text: "Values are in thousands", options: { y: "8000000" } }],
        table: { rows: [["Region", "Sales"], ["North", 12]] } },
      { title: "Chart",
        chart: { type: "line", title: "Revenue", rgbColors: ["4477AA"],
          axes: { x: { title: "Month" }, y: { numberFormat: "0.00" } }, legend: "none",
          data: [{ name: "North", labels: ["Jan", "Feb"], values: [12, 18] }] },
        elements: [
          { kind: "table", table: { rows: [["A"], [1]], options: { y: "1000000" } } },
          { kind: "chart", chart: { type: "scatter", title: "Scatter", data: [[1, 2], [4, 8]] } },
          { kind: "chart", chart: { type: "pie", title: "Pie", data: [["North", "South"], [6, 8]] } },
        ] },
    ],
  });
  const pptSummary = await deck.file("ppt/slides/slide5.xml").async("string");
  assert.match(pptSummary, /Executive summary/);
  assert.match(pptSummary, /Quarterly sales/);
  assert.match(pptSummary, /Values are in thousands/);
  assert.match(pptSummary, /<a:tbl>/);
  const pptChart = await deck.file("ppt/charts/chart3.xml").async("string");
  const multiSlide = await deck.file("ppt/slides/slide6.xml").async("string");
  const multiRels = await deck.file("ppt/slides/_rels/slide6.xml.rels").async("string");
  assert.equal((multiSlide.match(/<p:graphicFrame>/g) ?? []).length, 4);
  assert.equal((multiRels.match(/relationships\/chart/g) ?? []).length, 3);
  assert.match(multiRels, /slideLayouts\/slideLayout6.xml/);
  assert.match(await deck.file("ppt/charts/chart4.xml").async("string"), /<c:scatterChart>/);
  assert.match(await deck.file("ppt/charts/chart5.xml").async("string"), /<c:pieChart>/);
  assert.match(pptChart, /<a:t>Month<\/a:t>/);
  assert.match(pptChart, /formatCode="0.00"/);
  assert.doesNotMatch(pptChart, /<c:legend>/);
  assert.match(pptChart, /Revenue/);
  assert.match(pptChart, /val="4477AA"/);
  assert.match(pptChart, /<c:v>18<\/c:v>/);

  // Legacy scatter charts still use the template marker and invisible series line.
  const legacyScatter = await deck.file("ppt/charts/chart4.xml").async("string");
  assert.match(legacyScatter, /<c:spPr>\s*<a:ln>\s*<a:noFill\/>/);
  assert.match(legacyScatter, /<c:symbol val="circle"\/>/);

  const advanced = [
    { type: "scatter", rgbColors: ["112233"], marker: { shape: "diamond", size: 9 }, lineWidth: 15000,
      dataLabels: { numberFormat: "0.00" } },
    { type: "pie", sliceColors: ["AA0000", "00BB00"], dataLabels: true },
    { type: "doughnut", sliceColors: ["CC0000", "0000DD"], holeSize: 65 },
    { type: "bar", grouping: "stacked", dataLabels: true },
    { type: "area", grouping: "percentStacked", rgbColors: ["123456", "654321"] },
    { type: "combo", seriesTypes: ["bar", "line"], rgbColors: ["223344", "556677"],
      marker: { shape: "square" }, dataLabels: false },
  ];
  const advancedExcel = await create("create_excel_workbook", {
    outputPath: "advanced.xlsx",
    worksheets: [{
      name: "Charts",
      rows: [[1, 2], [12, 18], [9, 14]],
      charts: advanced.map(spec => ({
        ...spec, title: spec.type, range: ["pie", "doughnut"].includes(spec.type) ? "A1:B2" : "A1:B3",
      })),
    }],
  });
  const advancedDeck = await create("create_powerpoint", {
    outputPath: "advanced.pptx",
    slides: advanced.map(spec => ({
      chart: { ...spec, title: spec.type,
        data: ["pie", "doughnut"].includes(spec.type) ? [[1, 2], [12, 18]] : [[1, 2], [12, 18], [9, 14]] },
    })),
  });

  for (const [file, charts] of [
    [advancedExcel, advanced.map((_, index) => `xl/charts/chart${index ? "9_" + (index + 1) : "9"}.xml`)],
    [advancedDeck, advanced.map((_, index) => `ppt/charts/chart${index + 3}.xml`)],
  ]) {
    const [scatter, pie, doughnut, stacked, area, combo] = await Promise.all(charts.map(name => file.file(name).async("string")));
    assert.match(scatter, /<c:symbol val="diamond"\/>/);
    assert.match(scatter, /<c:size val="9"\/>/);
    assert.match(scatter, /val="112233"/);
    assert.match(scatter, /w="15000"/);
    assert.match(scatter, /<c:numFmt formatCode="0.00" sourceLinked="0"\/>/);
    assert.match(scatter, /<c:showVal val="1"\/>/);
    assert.match(scatter, /<c:showLegendKey val="0"\/>/);
    assert.match(scatter, /<c:showCatName val="0"\/>/);
    assert.match(scatter, /<c:showSerName val="0"\/>/);
    assert.match(pie, /<c:dPt>[\s\S]*val="AA0000"[\s\S]*val="00BB00"/);
    assert.match(doughnut, /<c:doughnutChart>[\s\S]*val="0000DD"[\s\S]*<c:holeSize val="65"\/>/);
    assert.match(stacked, /<c:grouping val="stacked"\/>/);
    assert.match(stacked, /<c:overlap val="100"\/>/);
    assert.match(area, /<c:areaChart>[\s\S]*<c:grouping val="percentStacked"\/>/);
    assert.match(area, /val="654321"/);
    assert.match(area, /<c:numFmt formatCode="0%" sourceLinked="0"\/>/);
    assert.doesNotMatch(area, /<c:majorUnit/);
    assert.doesNotMatch(area, /<a:solidFill>\s*<a:srgbClr val="654321"\/>\s*<\/a:solidFill>\s*<a:noFill\/>/);
    assert.match(combo, /<c:barChart>[\s\S]*<c:idx val="0"\/>[\s\S]*<c:lineChart>[\s\S]*<c:idx val="1"\/>/);
    assert.match(combo, /<c:symbol val="square"\/>/);
    assert.match(combo, /<c:showVal val="0"\/>/);
  }

  const comboTemplate = await create("fill_powerpoint_template", {
    templatePath: "template.pptx",
    outputPath: "combo-template.pptx",
    charts: [{ ...advanced[5], handle: "sales", title: "Sales combo", data: [[1, 2], [12, 18], [9, 14]] }],
  });
  const comboChart = await comboTemplate.file("ppt/charts/chart3.xml").async("string");
  assert.match(comboChart, /<c:barChart>[\s\S]*<c:lineChart>/);

});
