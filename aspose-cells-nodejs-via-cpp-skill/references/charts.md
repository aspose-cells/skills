# Charts

## Create and populate a chart

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
const data = [
  ["Region", "Revenue"],
  ["North", 125],
  ["South", 99],
  ["West", 140]
];
for (let r = 0; r < data.length; r += 1) {
  sheet.cells.get(r, 0).putValue(data[r][0]);
  sheet.cells.get(r, 1).putValue(data[r][1]);
}

const index = sheet.charts.add(cells.ChartType.Column, 5, 0, 20, 8);
const chart = sheet.charts.get(index);
chart.nSeries.add("B2:B4", true);
chart.nSeries.categoryData = "A2:A4";
chart.title.text = "Revenue";
workbook.calculateFormula();
chart.calculate();
workbook.save("chart.xlsx", cells.SaveFormat.Xlsx);
```

Chart anchors are 0-based worksheet positions. Add series before configuring series-specific formatting. Qualify ranges with a quoted sheet name when the source is on another worksheet.

## Render a chart

Calculate after changing source values, formulas, series, or categories. Otherwise chart images can be empty or stale.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("chart.xlsx");
const chart = workbook.worksheets.get(0).charts.get(0);
workbook.calculateFormula();
chart.calculate();
chart.toImage("chart.png");
chart.toPdf("chart.pdf");
```

Use version-specific `ImageOrPrintOptions` when output dimensions, format, or quality must be controlled. Install source fonts in the rendering environment and test text clipping on the production OS.

## Common API mistakes

- **`categoryData` on an individual `Series`.** It belongs to the collection `chart.nSeries`. Set it once per chart: `chart.nSeries.categoryData = "A1:A10"` — never per series.
- **`dataLabels.setStyle()` does not exist.** Configure `dataLabels.font` for color, size, and bold, or copy an existing font with `dataLabels.applyFont(font)`.
- **`chartPoint.dataLabel` does not exist.** The property is always plural, even on a single point: `chartPoint.dataLabels`.
- **`new Series()` / `new ChartPoint()` fail.** These classes have no public constructor. Get them from the chart: `chart.nSeries.add("B2:B4", true)`, `chart.nSeries.get(i)`, `chart.nSeries.get(s).points.get(i)`.
- **`chart.chartTitle` does not exist.** The property is `title`: `chart.title.text = "Revenue"`. Axis titles follow the same pattern: `chart.categoryAxis.title.text = "Region"`.

## Troubleshooting

- Blank chart: verify source ranges, cached values, and the `calculate()` call.
- Wrong categories: set category data after adding all intended series and confirm the range orientation.
- Stale chart: recalculate formula precedents before calculating the chart.
- Wrong labels or layout: check fonts and dimensions rather than adding arbitrary padding.
- Saving a workbook is not the same operation as rendering a chart; test both outputs when both are required.
