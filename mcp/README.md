# office-chart MCP server

Create Excel workbooks and PowerPoint presentations, or fill chart placeholders
in an existing PowerPoint template. The server uses `office-chart` and
communicates over stdio. It requires Node.js 20 or later.

## Run from npm

Replace `/absolute/path/to/report-files` with an existing directory containing
your templates and outputs. Run the command for your client:

```sh
# Codex
codex mcp add office-chart -- npx -y office-chart-mcp@0.1.0 --workspace "/absolute/path/to/report-files"

# Claude Code
claude mcp add --transport stdio office-chart -- npx -y office-chart-mcp@0.1.0 --workspace "/absolute/path/to/report-files"
```

[office-chart-mcp on npm](https://www.npmjs.com/package/office-chart-mcp).

## Run from this repository

From the repository root, install the server's dependencies:

```sh
npm ci --prefix mcp
```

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

Choose `bar` for a column chart or `line` for a line chart. Each named series
uses the same category labels and supplies one number per label. For table
data, the first row supplies categories. Set `labels: true` if the first
column names each series.

Both files must be inside the configured workspace. The server writes a new
file and returns its absolute path. It leaves the template and any existing
output file intact.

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

Each worksheet can contain a table, merged ranges, and a chart. Chart types
are `bar` (column), `line`, `pie`, and `scatter`. Merging keeps the value in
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
through their options or chart `location`. Each generated slide can contain
one table or one chart. To fill multiple charts on a single slide, use a
PowerPoint template and `fill_powerpoint_charts`.

All three tools return the absolute path of the new file. Chart titles may
be strings or objects with `name`, `color`, and `size`. Charts also accept
`rgbColors`, `lineWidth`, and `marker` settings where supported.

Run the end-to-end stdio test with `npm test --prefix mcp`.
