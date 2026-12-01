# Slicers and sparklines

## Slicers

A slicer belongs to a worksheet and filters a pivot table or ListObject table; it is not an independent filter over an arbitrary cell range. Create the source table/pivot first, select a valid field, and use the `SlicerCollection.add()` overload exposed by the installed release.

When editing an existing workbook, inspect slicers through the worksheet collection:

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("slicers.xlsx");
const slicers = workbook.worksheets.get(0).slicers;
for (let i = 0; i < slicers.count; i += 1) {
  console.log(slicers.get(i).name);
}
```

For a pivot-backed slicer, filtering the cache does not guarantee that visible pivot output is already refreshed. Refresh the pivot cache and call `calculateData()` before reading or rendering updated results. Do not confuse a table slicer with worksheet AutoFilter or with a pivot report filter.

Slicer creation overloads and caption/style members are version-sensitive. Verify the required field argument and destination-cell overload against the installed API rather than translating a .NET property-based example mechanically.

## Sparklines

Sparkline groups define the data and destination area; individual sparklines map a data row/column to a destination cell.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
sheet.cells.get("A2").putValue(10);
sheet.cells.get("B2").putValue(15);
sheet.cells.get("C2").putValue(12);

const area = new cells.CellArea();
area.startRow = 1;
area.endRow = 1;
area.startColumn = 3;
area.endColumn = 3;
const index = sheet.sparklineGroups.add(
  cells.SparklineType.Line,
  "A2:C2",
  false,
  area
);
const group = sheet.sparklineGroups.get(index);
group.sparklines.add("A2:C2", 1, 3);
group.showHighPoint = true;

const seriesColor = workbook.createCellsColor();
seriesColor.color = cells.Color.Blue;
group.seriesColor = seriesColor;
workbook.save("sparklines.xlsx", cells.SaveFormat.Xlsx);
```

Destination cell indices in `SparklineCollection.add()` are 0-based. Sparkline colors use `CellsColor`, created by the workbook, rather than assigning `Color` directly. Ensure the data range orientation matches the `isVertical` argument and that destination cells do not overlap the source data.
