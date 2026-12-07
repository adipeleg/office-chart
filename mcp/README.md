# office-chart MCP server

Create Excel workbooks and PowerPoint presentations, or fill placeholders
in an existing PowerPoint template. The server uses `office-chart` and
communicates over stdio. It requires Node.js 20 or later.

## Run from npm

Replace `/absolute/path/to/report-files` with an existing directory containing
your templates and outputs. Run the command for your client:

```sh
# Codex
codex mcp add office-chart -- npx -y office-chart-mcp@0.1.4 --workspace "/absolute/path/to/report-files"

# Claude Code
claude mcp add --transport stdio office-chart -- npx -y office-chart-mcp@0.1.4 --workspace "/absolute/path/to/report-files"
```

[office-chart-mcp on npm](https://www.npmjs.com/package/office-chart-mcp).

## Run from this repository

From the repository root, build the library and install the server dependencies:

```sh
npm run build
npm ci --prefix mcp
```

To test unpublished library changes with an existing MCP dependency install,
copy the local build with `cp -R dist/. mcp/node_modules/office-chart/dist/`.

In an MCP client that uses JSON configuration for local servers, add:

```json
{
  "mcpServers": {
    "office-chart": {
      "command": "node",
      "args": [
        "/absolute/path/to/office-chart/mcp/server.mjs",
        "--workspace",
        "/absolute/path/to/report-files"
      ]
    }
  }
}
```

Replace both absolute paths. The workspace must exist. Use the directory
containing the template and where you want the finished deck to appear.

## Fill a template

Put each marker, such as `{{sales}}` or `{{costs}}`, in its own ungrouped
PowerPoint text box. Draw each box at the size and position you want for its
chart. The slide title is independent of the marker.

The server exposes `fill_powerpoint_charts`. A tool call takes:

```json
{
  "templatePath": "template.pptx",
  "outputPath": "report.pptx",
  "charts": [
    {
      "handle": "sales",
      "title": "Monthly sales",
      "type": "bar",
      "data": [
        { "name": "North", "labels": ["Jan", "Feb"], "values": [12, 18] }
      ]
    },
    {
      "handle": "costs",
      "title": "Monthly costs",
      "type": "line",
      "labels": true,
      "data": [["", "Jan", "Feb"], ["North", 6, 8]]
    }
  ]
}
```

Choose `bar` for a column chart. Other types are `line`, `pie`, `scatter`,
`area`, `doughnut`, and `combo`. Pie charts
use one series and scatter charts require numeric X values. Each named series
uses the same category labels and supplies one number per label. For table
data, the first row supplies categories. Set `labels: true` if the first
column names each series.

Both files must be inside the configured workspace. The server writes a new
file and returns its absolute path. It leaves the template and any existing
output file intact. The response includes a `replacements` array with the
`handle`, `count`, and `slideNumbers` for each chart marker filled. Slide numbers
are 1-based and listed once per handle, even if a slide contains multiple
instances of that marker.

## Fill text, tables, and charts in one template

Call `fill_powerpoint_template` with any combination of `text`, `tables`,
and `charts`. Use the same standalone markers as for chart filling.

```json
{
  "templatePath": "template.pptx",
  "outputPath": "report.pptx",
  "text": { "heading": "Quarterly sales" },
  "tables": { "summary": [["Region", "Sales"], ["North", 12]] },
  "charts": [
    { "handle": "trend", "title": "Sales", "type": "line", "data": [["Jan", "Feb"], [12, 18]] }
  ]
}
```

Text stays in the marker's text box. Tables and charts take the marker's
position and size. Repeated markers are filled on every matching slide and
included in the replacement report. Use each handle for one content type.

## Create an Excel workbook

Call `create_excel_workbook` with an output path and a list of worksheets:

```json
{
  "outputPath": "sales.xlsx",
  "worksheets": [
    {
      "name": "Sales",
      "rows": [
        ["Quarterly sales", "", ""],
        ["Region", "January", "February"],
        ["North", 12, 18],
        ["South", 9, 14]
      ],
      "merges": ["A1:C1"],
      "chart": {
        "type": "bar",
        "title": "Sales by month",
        "range": "A2:C4",
        "categoryLabels": "column",
        "labels": true,
        "axes": {
          "x": { "majorTickMark": "outside" },
          "y": { "majorTickMark": "outside", "minorTickMark": "inside" }
        }
      }
    },
    { "name": "Notes", "rows": [["Amounts are in thousands."]] }
  ]
}
```

Use `charts` for multiple charts on a worksheet. A chart can take an `anchor`
with zero-based `row` and `column` coordinates. By default, charts stack
vertically. The existing `chart` field is also accepted. Chart types
are `bar` (column), `line`, `pie`, `scatter`, `area`, `doughnut`, and `combo`. Merging keeps the value in
the top-left cell and clears the other values in the range.

## Create a PowerPoint presentation

Call `create_powerpoint` with an output path and a list of slides:

```json
{
  "outputPath": "sales-deck.pptx",
  "slides": [
    {
      "title": "Quarterly sales",
      "subtitle": "January and February",
      "table": {
        "rows": [["Region", "January", "February"], ["North", 12, 18]]
      }
    },
    {
      "title": "Monthly sales",
      "chart": {
        "title": "North",
        "type": "line",
        "data": [{ "name": "North", "labels": ["Jan", "Feb"], "values": [12, 18] }]
      }
    }
  ]
}
```

Slides support `title`, `subtitle`, and a `text` array. Use a string or a
`{ "text": "...", "options": { "color": "4477AA", "size": 2400 } }` object
for each text item. Text, tables, and charts accept positioning in EMUs
through their options or chart `location`. Use `elements` to add any number
of tables and charts to a slide, in drawing order. The existing `table` and
`chart` fields are added before `elements`. Set positions and sizes to lay
out multiple objects on the slide.

```json
{
  "elements": [
    { "kind": "table", "table": { "rows": [["Region", "Sales"], ["North", 12]], "options": { "x": "500000", "y": "4000000", "cx": "6000000", "cy": "3000000" } } },
    { "kind": "chart", "chart": { "type": "line", "title": "Trend", "data": [["Jan", "Feb"], [12, 18]], "location": { "x": "7000000", "y": "4000000", "cx": "6000000", "cy": "3000000" } } }
  ]
}
```

Both formats accept `axes.x` and `axes.y` with `title`, `numberFormat`,
`majorTickMark`, and `minorTickMark` on charts with axes. Use `legend` with
`top`, `bottom`, `left`, `right`, or `none`. Charts also accept
`rgbColors`, `lineWidth`, and `marker` settings where supported.

### Chart options in Excel and PowerPoint

| Option | Use |
| --- | --- |
| `rgbColors` | Series colors for column, line, scatter, area, and combo charts. |
| `marker` and `lineWidth` | Style line and scatter series. Setting a scatter line width draws a line between points. |
| `sliceColors` | Pie and doughnut colors in category order. |
| `dataLabels` | Set to `true` to show plotted values, `false` to hide them, or an object such as `{ "numberFormat": "0.00" }` to format them. The existing `labels` option controls series names. |
| `grouping` | Set to `stacked` or `percentStacked` for column, line, and area charts. For combo charts this stacks the column series. |
| `seriesTypes` | For `type: "combo"`, provide one entry per data series, including at least one `bar` and one `line`. Both share the primary axes. |
| `holeSize` | Doughnut hole diameter as a percentage from 10 to 90. Defaults to 50. |

For a combo chart with sales columns and a target line, set
`"type": "combo", "seriesTypes": ["bar", "line"]`, with sales first and target
second in the source data.

Run the end-to-end stdio test with `npm test --prefix mcp`.


## Publish to the official MCP Registry

The listing uses `io.github.adipeleg/office-chart`. Publish the library before
the MCP package so the server can install the new library version.

Before the first release, sign in to npm and the MCP Registry with accounts
that can publish these packages and this listing. On macOS, install the Registry
publisher with Homebrew:

```sh
npm login
brew install mcp-publisher
mcp-publisher login github
```

From the repository root, preview the package contents and then release:

```sh
npm run publish -- --dry-run
npm run publish
```

The release builds and tests the library, publishes it to npm, installs and
tests the MCP server with the published dependency, and publishes the MCP
package. It then validates and publishes `server.json` to the official
registry. npm may prompt for approval during publishing. If a later step fails,
rerun the same command after resolving the error. It skips npm versions that
are already available.

Authorize the GitHub device login as `adipeleg`. Check the listing by
[searching the official MCP Registry](https://registry.modelcontextprotocol.io/v0.1/servers?search=io.github.adipeleg%2Foffice-chart).
For future releases, keep both version fields in `server.json` aligned with
`mcp/package.json`. See the [official publishing guide](https://github.com/modelcontextprotocol/registry/blob/main/docs/modelcontextprotocol-io/quickstart.mdx).
