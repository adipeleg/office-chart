# office-chart

Generate Excel workbooks and PowerPoint decks with editable charts from Node.js.
Create multiple worksheets or slides, add tables and charts, and save the result
to a file or return a Buffer.

You can also [fill chart placeholders in an existing PowerPoint deck](#fill-chart-placeholders-in-an-existing-deck).

## MCP for Codex and Claude Code

Use the separate `office-chart-mcp` server to create Excel workbooks and
PowerPoint decks or fill text, table, and chart placeholders directly from an AI assistant.
[office-chart-mcp on npm](https://www.npmjs.com/package/office-chart-mcp) ·
[Set up the MCP server](https://github.com/adipeleg/office-chart/tree/master/mcp#run-from-npm).

## Supported charts

| Format | Chart types |
| --- | --- |
| Excel (`.xlsx`) | Line, column (`type: "bar"`), pie, scatter, area, doughnut, combo |
| PowerPoint (`.pptx`) | Line, column (`type: "bar"`), pie, scatter, area, doughnut, combo |

## Install

```sh
npm install office-chart
```

The following examples use ES modules. Save either example as an `.mjs` file
and run it with Node.js. The package also supports CommonJS `require()` and
includes TypeScript declarations.

## Excel

```js
import { XlsxGenerator } from "office-chart";

const workbook = new XlsxGenerator();
await workbook.createWorkbook();

const sheet = await workbook.createWorksheet("Sales");
await sheet.addTable([
  ["Region", "January", "February"],
  ["North", 12, 18],
  ["South", 9, 14],
]);

await sheet.addChart({
  type: "bar",
  title: { name: "Sales by region" },
  range: "A1:C3",
  categoryLabels: "column",
  labels: true,
  rgbColors: ["4477AA", "EE6677"],
});

await workbook.generate("sales", "file");
```

This saves `sales.xlsx` with North and South on the category axis and one
series for each month.

- **Column layout** uses the first column of the selected range for categories
  and each remaining column as a series. With `labels: true`, the first row
  names the series. Omit `labels` when the range starts with data.
- **Row layout** is the default when you omit `categoryLabels`. With the same
  table, use `range: "B1:C3"` and `labels: true` to plot January and February
  as categories and North and South as series. The series names come from the
  column immediately to the left of the selected range. A range starting in
  column A uses Excel’s default series names.

For scatter charts, use numeric X values in the category row or column. To add
another sheet, call `createWorksheet()` again before generating the workbook.

### Show chart axis tick marks

Set `axes.x` for the horizontal axis and `axes.y` for the vertical axis when
calling `addChart()`. For example, to show marks on both axes of a column chart:

```js
await sheet.addChart({
  type: "bar",
  title: { name: "Sales by region" },
  range: "A1:C3",
  categoryLabels: "column",
  labels: true,
  axes: {
    x: { majorTickMark: "outside" },
    y: { majorTickMark: "outside", minorTickMark: "inside" },
  },
});
```

Each tick mark supports `"none"`, `"inside"`, `"outside"`, or `"cross"`.
Omitted settings use the chart template defaults. These options work on Excel
column, line, and scatter charts.

### Merge Excel cells

Use `sheet.mergeCells()` with an A1-style range. This example adds a heading
across three columns.

```js
await sheet.addTable([
  ["Quarterly sales", "", ""],
  ["Region", "January", "February"],
  ["North", 12, 18],
]);
await sheet.mergeCells("A1:C1");
```

The top-left cell keeps its value. Values in the other cells in the range are
cleared. You can merge before or after adding a table or chart. Repeating the
same range is safe, and overlapping ranges raise an error.

## PowerPoint

```js
import { PptxGenetator } from "office-chart";

const presentation = new PptxGenetator();
await presentation.createPresentation();

const summary = await presentation.createSlide();
await summary.addTitle("Monthly sales");
await summary.addSubTitle("January and February");
await summary.addTable([
  ["Region", "January", "February"],
  ["North", 12, 18],
  ["South", 9, 14],
]);

const chartSlide = await presentation.createSlide();
await chartSlide.addChart({
  type: "line",
  title: { name: "Sales by month" },
  data: [
    { name: "North", labels: ["January", "February"], values: [12, 18] },
    { name: "South", labels: ["January", "February"], values: [9, 14] },
  ],
  marker: { shape: "circle", size: 4 },
});

await presentation.generate("sales-report", "file");
```

This saves `sales-report.pptx` with a table on one slide and an editable chart
on the next. Use the exported name `PptxGenetator` exactly as shown.

PowerPoint charts also accept a two-dimensional array in `data`. The first
row supplies the categories and each remaining row supplies a series. Use
`labels: true` when the first cell of each series row contains its name, as in
the summary table above.

### Fill chart placeholders in an existing deck

In PowerPoint, draw two ungrouped text boxes on the same slide, one for each
chart. Type `{{sales}}` in the first box and `{{costs}}` in the second, then
save the deck as `template.pptx`. Each handle matches the text in one box
independently of the slide title.

```js
import { writeFile } from "node:fs/promises";
import { PptxGenetator } from "office-chart";

const deck = await PptxGenetator.fillChartPlaceholders("template.pptx", [
  {
    handle: "sales",
    title: "Sales by month",
    type: "bar",
    data: [
      { name: "North", labels: ["January", "February"], values: [12, 18] },
      { name: "South", labels: ["January", "February"], values: [9, 14] },
    ],
  },
  {
    handle: "costs",
    title: "Costs by month",
    type: "line",
    data: [
      { name: "North", labels: ["January", "February"], values: [6, 8] },
      { name: "South", labels: ["January", "February"], values: [5, 7] },
    ],
  },
]);

await writeFile("sales-filled.pptx", deck);
```

The method accepts a file path or a Buffer and returns a new PowerPoint Buffer.
Each chart takes the position and size of its text box. The two charts above
can appear on the same slide or on different slides. If a marker appears more
than once, every matching box is filled. For a single chart, pass one object
instead of an array. The keyed format, such as `{ sales: { type, title, data } }`,
also works. Unmatched text boxes stay in the deck. A supplied handle with no
matching text box raises an error.

### Demo: One chart marker on two slides

Put `{{sales}}` in its own ungrouped text box on slides 1 and 2, then save
the deck as `template.pptx` in your MCP workspace. Ask your MCP client:

> Use `fill_powerpoint_charts` to fill `template.pptx` and save `report.pptx`.
> For `sales`, use a column chart titled “Monthly sales” with January and
> February values of 12 and 18.

Open `report.pptx` in PowerPoint. Both slides now have an editable chart
positioned where their text box was. The tool reports
`sales: 2 replacements (slides 1, 2)`.

### Multiple objects and mixed template content

Call `sheet.addChart` once per Excel chart. Charts stack vertically by
default. Set `anchor: { row, column }` to position a chart using zero-based
worksheet coordinates. Call `slide.addChart` or `slide.addTable` for each
PowerPoint object, using explicit positions when laying out multiple objects.

Excel and PowerPoint support column, line, pie, scatter, area, doughnut, and combo charts. Both
accept `legend` placement and `axes.x` or `axes.y` settings for axis titles,
number formats, and tick marks on charts with axes. Use `grouping` for stacked
or 100% stacked column, line, and area charts, and `seriesTypes` to assign the
column and line series of a combo chart. Set `sliceColors` for pie or doughnut
charts and `dataLabels` to show values. [Chart option examples](mcp/README.md#chart-options-in-excel-and-powerpoint).

To fill several kinds of PowerPoint markers in one call:

```js
const { buffer, replacements } = await PptxGenetator.fillTemplate("template.pptx", {
  text: { heading: "Quarterly sales" },
  tables: { summary: [["Region", "Sales"], ["North", 12]] },
  charts: [{ handle: "trend", title: "Sales", type: "line", data: [["Jan", "Feb"], [12, 18]] }],
});
```

Each replacement report entry contains the marker `handle`, its `count`,
and the 1-based `slideNumbers` where it was filled.

## Output and formatting

- Pass a base filename to `generate(name, "file")`. The generator adds the
  appropriate extension.
- Use `await generator.generate("", "buffer")` to get a Node.js Buffer.
- Set `title.color` and `rgbColors` with six-digit RGB hex values such as
  `"4477AA"`. Invalid color values fall back to the template color.

## Build from source

```sh
npm ci
npm test -- --runInBand
npm run build
```

The build compiles TypeScript and copies the Excel and PowerPoint templates into
`dist/`. The `prepare` script runs it when npm installs from Git or packs a
release.

The package is licensed under MIT.
