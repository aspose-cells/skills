# Charts

## Create and populate a chart

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, ChartType, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
data = [
    ["Region", "Revenue"],
    ["North", 125],
    ["South", 99],
    ["West", 140],
]
for r, row in enumerate(data):
    for c, value in enumerate(row):
        sheet.getCells().get(r, c).putValue(value)

# topRow, leftColumn, bottomRow, rightColumn (0-based)
index = sheet.getCharts().add(ChartType.COLUMN, 5, 0, 20, 8)
chart = sheet.getCharts().get(index)
chart.getNSeries().add("B2:B4", True)
chart.getNSeries().setCategoryData("A2:A4")
chart.getTitle().setText("Revenue")
chart.getCategoryAxis().getTitle().setText("Region")

workbook.calculateFormula()
chart.calculate()
workbook.save("chart.xlsx", SaveFormat.XLSX)
```

Chart anchors are 0-based worksheet positions. Add all series before setting
category data. Qualify ranges with a quoted sheet name when the source is on
another worksheet, for example `"'Sales Data'!$B$2:$B$4"`.

## Add several series and data labels

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, ChartType, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
rows = [
    ["Quarter", "North", "South"],
    ["Q1", 125, 99],
    ["Q2", 140, 110],
    ["Q3", 160, 130],
]
for r, row in enumerate(rows):
    for c, value in enumerate(row):
        sheet.getCells().get(r, c).putValue(value)

index = sheet.getCharts().add(ChartType.LINE, 6, 0, 22, 8)
chart = sheet.getCharts().get(index)
chart.getNSeries().add("B2:B4", True)
chart.getNSeries().add("C2:C4", True)
chart.getNSeries().setCategoryData("A2:A4")

for i in range(2):
    labels = chart.getNSeries().get(i).getDataLabels()
    labels.setShowValue(True)

chart.calculate()
workbook.save("chart-series.xlsx", SaveFormat.XLSX)
```

## Render a chart to an image or PDF

Calculate after changing source values, formulas, series, or categories.
Otherwise the chart image can be empty or stale.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, ImageOrPrintOptions, ImageType

workbook = Workbook("chart.xlsx")
chart = workbook.getWorksheets().get(0).getCharts().get(0)

workbook.calculateFormula()
chart.calculate()

options = ImageOrPrintOptions()
options.setImageType(ImageType.PNG)
chart.toImage("chart.png", options)
chart.toPdf("chart.pdf")
```

Use `ImageOrPrintOptions` when output format, dimensions, or quality must be
controlled. Install source fonts in the rendering environment and test text
clipping on the production OS.

## Common API mistakes

- **`setCategoryData` on an individual `Series`.** It belongs to the collection:
  `chart.getNSeries().setCategoryData("A1:A10")`, not per series.
- **`new Series()` / `new ChartPoint()`.** These classes have no public
  constructor. Get them from the chart: `chart.getNSeries().add(...)`,
  `chart.getNSeries().get(i)`, `.getPoints().get(i)`.
- **`getChartTitle()`.** The property is `getTitle()`:
  `chart.getTitle().setText("Revenue")`.
- **Saving a workbook is not rendering a chart.** `workbook.save("x.xlsx")` writes
  the chart definition; `chart.toImage(...)` / `chart.toPdf(...)` renders it.

## Troubleshooting

- Blank chart: verify source ranges, cached values, and the `calculate()` call.
- Wrong categories: set category data after adding all intended series and confirm
  the range orientation.
- Stale chart: recalculate formula precedents before calculating the chart.
- Wrong labels or layout: check fonts and dimensions instead of adding arbitrary
  padding.
