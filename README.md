# office-chart

Generate Excel workbooks and PowerPoint decks with editable charts from Node.js.
Create multiple worksheets or slides, add tables and charts, and save the result
to a file or return a Buffer.

| Format | Chart types |
| --- | --- |
| Excel (`.xlsx`) | Line, column (`type: "bar"`), pie, scatter |
| PowerPoint (`.pptx`) | Line, column (`type: "bar"`) |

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
