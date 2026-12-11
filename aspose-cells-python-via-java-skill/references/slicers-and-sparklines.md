# Slicers and sparklines

## Slicer on a table

A slicer must be attached to a table or pivot table. Build the table first.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
rows = [
    ["Region", "Amount"],
    ["North", 125],
    ["South", 99],
    ["West", 140],
]
for r, row in enumerate(rows):
    for c, value in enumerate(row):
        sheet.getCells().get(r, c).putValue(value)

table_index = sheet.getListObjects().add(0, 0, 3, 1, True)
table = sheet.getListObjects().get(table_index)

slicer_index = sheet.getSlicers().add(table, 0, "D2")  # table, column index, dest cell
slicer = sheet.getSlicers().get(slicer_index)
slicer.setCaption("Region")
slicer.setWidth(160)
slicer.setHeight(200)

workbook.save("slicer.xlsx", SaveFormat.XLSX)
```

The `add(table, columnIndex, destCellName)` overload anchors the slicer at a cell.
`SlicerCollection.get(index)` and `get(name)` return a `Slicer`. Set the caption
with `setCaption`, not `setName`, for the user-visible title.

## Slicer on a pivot table

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, PivotFieldType, SaveFormat

workbook = Workbook("pivot-input.xlsx")
pivot = workbook.getWorksheets().get("Summary").getPivotTables().get(0)
pivot.addFieldToArea(PivotFieldType.ROW, 0)
pivot.getPivotCache().refresh()
pivot.calculateData()

sheet = workbook.getWorksheets().get("Summary")
index = sheet.getSlicers().add(pivot, "F2", "Region")  # pivot, dest cell, field name
slicer = sheet.getSlicers().get(index)
slicer.setCaption("Region")

workbook.save("pivot-slicer.xlsx", SaveFormat.XLSX)
```

The field name must exist in the pivot's source fields. Other overloads accept a
0-based field index or explicit row/column placement.

## Sparklines

A sparkline group defines the data range, orientation, and location range. Each
location cell receives one sparkline.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SparklineType, Color, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
for r, values in enumerate([[3, 5, 4, 7], [9, 6, 8, 5], [2, 4, 6, 3]]):
    for c, value in enumerate(values):
        sheet.getCells().get(r, c).putValue(value)

# type, data range, isVertical, location range
index = sheet.getSparklineGroups().add(
    SparklineType.LINE, "A1:D3", False, CellArea.createCellArea("E1","E3")
)
group = sheet.getSparklineGroups().get(index)
group.setShowHighPoint(True)
group.setLineWeight(1.0)

color = workbook.createCellsColor()
color.setColor(Color.getRed())
group.setSeriesColor(color)

workbook.save("sparklines.xlsx", SaveFormat.XLSX)
```

With `isVertical=False`, each row of the data range maps to one sparkline in the
location range, so both ranges must have the same number of rows.

## Common pitfalls

- A slicer without a table or pivot source fails; create the source first.
- A sparkline data/location mismatch produces fewer sparklines than expected.
- Sparklines are worksheet features; saving to CSV/text drops them.
- Slicers and sparklines do not survive conversion to formats that lack the
  feature. Keep the `.xlsx` source and convert only for delivery.
- Re-query `getSparklines()` after changing ranges; do not hold stale item objects.
