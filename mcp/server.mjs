#!/usr/bin/env node
import { realpath, stat, writeFile } from "node:fs/promises";
import { basename, dirname, extname, isAbsolute, relative, resolve, sep } from "node:path";
import { parseArgs } from "node:util";
import { McpServer } from "@modelcontextprotocol/server";
import { serveStdio } from "@modelcontextprotocol/server/stdio";
import { PptxGenetator, XlsxGenerator } from "office-chart";
import * as z from "zod/v4";

const series = z.object({
  name: z.string().min(1),
  labels: z.array(z.string()).min(1),
  values: z.array(z.number()).min(1),
});

const color = z.string().regex(/^[0-9a-f]{6}$/i);
const size = z.number().int().positive();
const coordinates = z.object({
  x: z.string().regex(/^-?\d+$/).optional(),
  y: z.string().regex(/^-?\d+$/).optional(),
  cx: z.string().regex(/^[1-9]\d*$/).optional(),
  cy: z.string().regex(/^[1-9]\d*$/).optional(),
});
const chartTitle = z.union([
  z.string().min(1),
  z.object({ name: z.string().min(1), color: color.optional(), size: size.optional() }),
]);
const tickMark = z.enum(["none", "inside", "outside", "cross"]);
const axis = z.object({
  majorTickMark: tickMark.optional(),
  minorTickMark: tickMark.optional(),
  title: z.string().optional(),
  numberFormat: z.string().min(1).optional(),
});
const chartType = z.enum(["line", "bar", "pie", "scatter", "area", "doughnut", "combo"]).describe("Use bar for a column chart");
const chartStyle = {
  title: chartTitle,
  rgbColors: z.array(color).optional(),
  marker: z.object({ size: z.number().int().min(2).max(72).optional(),
    shape: z.enum(["circle", "square", "diamond", "triangle", "x", "star", "dot", "dash", "plus", "none", "auto"]).optional() }).optional(),
  lineWidth: size.optional(),
  sliceColors: z.array(color).optional().describe("Pie or doughnut slice colors in category order"),
  dataLabels: z.union([z.boolean(), z.object({ numberFormat: z.string().min(1).optional() })]).optional(),
  grouping: z.enum(["stacked", "percentStacked"]).optional().describe("Stack column, line, or area series. For combo charts this stacks the columns."),
  seriesTypes: z.array(z.enum(["bar", "line"])).optional().describe("Required for combo charts. Give one bar or line entry per data series."),
  holeSize: z.number().int().min(10).max(90).optional().describe("Doughnut hole size as a percentage"),
  axes: z.object({ x: axis.optional(), y: axis.optional() }).optional(),
  legend: z.enum(["top", "bottom", "left", "right", "none"]).optional(),
};
const rows = z.array(z.array(z.union([z.string(), z.number()])).min(1)).min(1);

const powerpointChart = z.object({
  ...chartStyle,
  type: chartType,
  data: z.union([
    z.array(series).min(1),
    rows.min(2),
  ]).describe("Named series with shared category labels, or a table with a category header row"),
  labels: z.boolean().optional().describe("For table data, set true when the first column names each series"),
}).superRefine(({ type, data, labels, seriesTypes }, context) => {
  const first = data[0];
  if (type === "pie" && data.length !== (Array.isArray(first) ? 2 : 1)) {
    context.addIssue({ code: "custom", path: ["data"], message: "Pie charts require exactly one series" });
  }
  if (type === "combo" && (seriesTypes?.length !== data.length - (Array.isArray(first) ? 1 : 0) ||
    !seriesTypes.includes("bar") || !seriesTypes.includes("line"))) {
    context.addIssue({ code: "custom", path: ["seriesTypes"], message: "Supply one type per series, including bar and line" });
  }
  if (type === "scatter") {
    const categories = Array.isArray(first) ? first.slice(labels ? 1 : 0) : first.labels;
    if (categories.some(value => String(value).trim() === "" || !Number.isFinite(Number(value)))) {
      context.addIssue({ code: "custom", path: ["data"], message: "Scatter charts require numeric X values" });
    }
  }
  if (Array.isArray(first)) {
    const offset = labels ? 1 : 0;
    if (first.length <= offset || data.slice(1).some(row =>
      row.length !== first.length || row.slice(offset).some(value => typeof value !== "number"))) {
      context.addIssue({ code: "custom", path: ["data"], message: "Use equal-length table rows and numeric series values" });
    }
  } else if (data.some(item => item.values.length !== first.labels.length ||
    item.labels.length !== first.labels.length ||
    item.labels.some((label, index) => label !== first.labels[index]))) {
    context.addIssue({ code: "custom", path: ["data"], message: "Each series needs the same labels and one value per label" });
  }
});

const placeholderChart = powerpointChart.safeExtend({
  handle: z.string().trim().min(1).regex(/^[^{}]+$/).describe("Text inside the template marker, without braces"),
});
const cellRange = z.string().trim().min(1);
const excelChart = z.object({
  ...chartStyle,
  type: chartType,
  range: cellRange.describe("Worksheet cell range such as A1:C4"),
  categoryLabels: z.enum(["row", "column"]).optional(),
  labels: z.boolean().optional(),
  anchor: z.object({
    row: z.number().int().min(0).max(1048575),
    column: z.number().int().min(0).max(16383),
  }).optional(),
});
const worksheet = z.object({
  name: z.string().trim().min(1).max(31)
    .refine(name => !/[\\/:*?\[\]]/.test(name) && !name.startsWith("'") && !name.endsWith("'"), "Use a valid Excel worksheet name")
    .refine(name => !["SheetTemplate", "barTemplate", "lineTemplate", "pieTemplate", "scatterTemplate"].includes(name),
      "This name is reserved by the workbook template"),
  rows: rows.optional(),
  merges: z.array(cellRange).optional(),
  chart: excelChart.optional(),
  charts: z.array(excelChart).optional(),
});
const slideText = z.union([
  z.string().min(1),
  z.object({
    text: z.string().min(1),
    options: coordinates.extend({ color: color.optional(), size: size.optional() }).optional(),
  }),
]);
const tableRows = rows.refine(table => table.every(row => row.length === table[0].length), "Use equal-length table rows");
const slideTable = z.object({
  rows: tableRows,
  options: coordinates.extend({ rowHeight: size.optional(), colWidth: size.optional() }).optional(),
});
const slideChart = powerpointChart.safeExtend({ location: coordinates.optional() });
const slide = z.object({
  title: slideText.optional(),
  subtitle: slideText.optional(),
  text: z.array(slideText).optional(),
  table: slideTable.optional(),
  chart: slideChart.optional(),
  elements: z.array(z.discriminatedUnion("kind", [
    z.object({ kind: z.literal("table"), table: slideTable }),
    z.object({ kind: z.literal("chart"), chart: slideChart }),
  ])).optional(),
});

function documentPath(extension) {
  return z.string().min(1).refine(
    path => extname(path).toLowerCase() === extension && !path.includes("\0"),
    `Enter a ${extension} file path`
  );
}

const pptxPath = documentPath(".pptx");
const xlsxPath = documentPath(".xlsx");

function insideWorkspace(workspace, path) {
  const location = relative(workspace, path);
  if (location === ".." || location.startsWith(".." + sep) || isAbsolute(location)) {
    throw new Error("The template and output must be inside the configured workspace");
  }
  return path;
}

async function saveDocument(workspace, requestedPath, description, generate) {
  const requestedOutput = insideWorkspace(workspace, resolve(workspace, requestedPath));
  const directory = insideWorkspace(workspace, await realpath(dirname(requestedOutput)));
  const output = resolve(directory, basename(requestedOutput));
  const buffer = await generate();
  try {
    await writeFile(output, buffer, { flag: "wx" });
  } catch (error) {
    if (error.code !== "EEXIST") throw error;
    throw new Error("The output file already exists. Choose a new output path.");
  }
  return {
    content: [{ type: "text", text: `Saved ${description} to ${output}` }],
    structuredContent: { outputPath: output },
  };
}

function chartOptions({ title, ...options }) {
  return { ...options, title: typeof title === "string" ? { name: title } : title };
}

function addSlideText(add, spec) {
  return typeof spec === "string" ? add(spec) : add(spec.text, spec.options);
}

const outputSchema = z.object({ outputPath: z.string() });
const annotations = { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false };

function createServer(workspace) {
  const server = new McpServer({ name: "office-chart-mcp", version: "0.1.4" });

  const templatePaths = {
    templatePath: pptxPath.describe("Existing PowerPoint file inside the workspace"),
    outputPath: pptxPath.describe("New PowerPoint file inside an existing workspace directory"),
  };
  const reportSchema = outputSchema.extend({
    replacements: z.array(z.object({
      handle: z.string(),
      count: z.number().int().positive(),
      slideNumbers: z.array(z.number().int().positive()),
    })),
  });

  async function fillTemplate({ templatePath, outputPath, ...content }) {
    const template = insideWorkspace(workspace, resolve(workspace, templatePath));
    const input = insideWorkspace(workspace, await realpath(template));
    if (!(await stat(input)).isFile()) throw new Error("The template must be a regular .pptx file");
    let replacements;
    const result = await saveDocument(workspace, outputPath, "PowerPoint presentation", async () => {
      const report = await PptxGenetator.fillTemplate(input, content);
      replacements = report.replacements;
      return report.buffer;
    });
    result.structuredContent.replacements = replacements;
    const summary = replacements.map(({ handle, count, slideNumbers }) =>
      `${handle}: ${count} ${count === 1 ? "replacement" : "replacements"} (${slideNumbers.length === 1 ? "slide" : "slides"} ${slideNumbers.join(", ")})`
    ).join("\n");
    if (summary) result.content.push({ type: "text", text: summary });
    return result;
  }

  server.registerTool("fill_powerpoint_charts", {
    description: "Replace named text boxes like {{sales}} in a PowerPoint template with editable charts. Save a new .pptx in the workspace.",
    inputSchema: z.object({ ...templatePaths, charts: z.array(placeholderChart).min(1) }),
    outputSchema: reportSchema,
    annotations,
  }, fillTemplate);

  const handle = z.string().trim().min(1).regex(/^[^{}]+$/);
  server.registerTool("fill_powerpoint_template", {
    description: "Replace PowerPoint markers with text, editable tables, and editable charts in one call.",
    inputSchema: z.object({
      ...templatePaths,
      charts: z.array(placeholderChart).optional(),
      text: z.record(handle, z.string()).optional(),
      tables: z.record(handle, tableRows).optional(),
    }).refine(spec => spec.charts?.length || Object.keys(spec.text ?? {}).length ||
      Object.keys(spec.tables ?? {}).length, "Supply at least one replacement"),
    outputSchema: reportSchema,
    annotations,
  }, fillTemplate);

  server.registerTool("create_excel_workbook", {
    description: "Create an Excel workbook with one or more worksheets, tables, merged cells, and editable charts.",
    inputSchema: z.object({
      outputPath: xlsxPath,
      worksheets: z.array(worksheet).min(1).refine(sheets =>
        new Set(sheets.map(sheet => sheet.name.toLowerCase())).size === sheets.length, "Worksheet names must be unique"),
    }),
    outputSchema,
    annotations,
  }, async ({ outputPath, worksheets }) => {
    return saveDocument(workspace, outputPath, "Excel workbook", async () => {
      const workbook = new XlsxGenerator();
      await workbook.createWorkbook();
      for (const spec of worksheets) {
        const sheet = await workbook.createWorksheet(spec.name);
        if (spec.rows) await sheet.addTable(spec.rows);
        for (const merge of spec.merges || []) await sheet.mergeCells(merge);
        for (const chart of [...(spec.chart ? [spec.chart] : []), ...(spec.charts ?? [])]) {
          await sheet.addChart(chartOptions(chart));
        }
      }
      return workbook.generate("", "buffer");
    });
  });

  server.registerTool("create_powerpoint", {
    description: "Create a PowerPoint presentation with one or more slides containing titles, text, and editable charts or tables.",
    inputSchema: z.object({ outputPath: pptxPath, slides: z.array(slide).min(1) }),
    outputSchema,
    annotations,
  }, async ({ outputPath, slides }) => {
    return saveDocument(workspace, outputPath, "PowerPoint presentation", async () => {
      const presentation = new PptxGenetator();
      await presentation.createPresentation();
      for (const spec of slides) {
        const page = await presentation.createSlide();
        if (spec.title) await addSlideText(page.addTitle, spec.title);
        if (spec.subtitle) await addSlideText(page.addSubTitle, spec.subtitle);
        for (const text of spec.text || []) await addSlideText(page.addText, text);
        if (spec.table) await page.addTable(spec.table.rows, spec.table.options);
        if (spec.chart) await page.addChart(chartOptions(spec.chart));
        for (const element of spec.elements ?? []) {
          if (element.kind === "table") await page.addTable(element.table.rows, element.table.options);
          else await page.addChart(chartOptions(element.chart));
        }
      }
      return presentation.generate("", "buffer");
    });
  });

  return server;
}

const { values } = parseArgs({
  options: { workspace: { type: "string" }, help: { type: "boolean", short: "h" } },
});
if (values.help) {
  console.log("Usage: office-chart-mcp --workspace <directory>");
} else if (!values.workspace) {
  console.error("Usage: office-chart-mcp --workspace <directory>");
  process.exitCode = 1;
} else {
  const workspace = await realpath(values.workspace);
  if (!(await stat(workspace)).isDirectory()) throw new Error("The workspace must be an existing directory");
  serveStdio(() => createServer(workspace));
}
