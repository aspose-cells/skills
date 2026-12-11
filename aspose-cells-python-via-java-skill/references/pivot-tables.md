# Pivot tables

## Create a pivot from worksheet data

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import (
    Workbook, PivotFieldType, ConsolidationFunction, SaveFormat,
)

workbook = Workbook()
data_sheet = workbook.getWorksheets().get(0)
data_sheet.setName("Data")
rows = [
    ["Region", "Amount"],
    ["North", 125],
    ["South", 99],
    ["North", 75],
]
for r, row in enumerate(rows):
    for c, value in enumerate(row):
        data_sheet.getCells().get(r, c).putValue(value)

output = workbook.getWorksheets().add("Summary")
pivot = output.getPivotTables().add("Data!A1:B4", 2, 4)  # 0-based dest row, column

pivot.addFieldToArea(PivotFieldType.ROW, 0)
pivot.addFieldToArea(PivotFieldType.DATA, 1)
pivot.getDataFields().get(0).setFunction(ConsolidationFunction.SUM)
pivot.setRefreshDataOnOpeningFile(True)

pivot.getPivotCache().refresh()
pivot.calculateData()

workbook.save("pivot.xlsx", SaveFormat.XLSX)
```

The `add(sourceData, row, column)` overload returns a **PivotTable** directly.
The source range must include headers. The numeric source-field indices passed to
`addFieldToArea` are 0-based columns in the source range.

Some overloads return an **int** index instead of a `PivotTable` (for example
`add(sourceData, destCellName, tableName)`). Use the object-returning
`add(sourceData, row, column)` form when you want the pivot immediately; otherwise
fetch the pivot from `get(index)` after the index-returning overload.

## Fields, areas, and aggregation

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, PivotFieldType, ConsolidationFunction

workbook = Workbook("pivot-input.xlsx")
pivot = workbook.getWorksheets().get("Summary").getPivotTables().get(0)

pivot.addFieldToArea(PivotFieldType.ROW, 0)     # 0-based source column
pivot.addFieldToArea(PivotFieldType.COLUMN, 1)
pivot.addFieldToArea(PivotFieldType.DATA, 2)

data_field = pivot.getDataFields().get(0)
data_field.setFunction(ConsolidationFunction.SUM)
data_field.setNumberFormat("#,##0.00")

pivot.calculateData()
```

Use `getRowFields()`, `getColumnFields()`, `getPageFields()`, and
`getDataFields()` to inspect what is already placed in each area.

## Refresh an existing pivot

Changing source cells does not automatically rebuild the pivot cache or output.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook("pivot-input.xlsx")
pivot = workbook.getWorksheets().get("Summary").getPivotTables().get(0)
pivot.getPivotCache().refresh()
pivot.calculateData()
workbook.save("pivot-output.xlsx", SaveFormat.XLSX)
```

Refresh the cache before calculating data. If the source range itself grew, update
the pivot source before refreshing; refresh alone does not infer new bounds.

## Show values as

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, PivotShowValuesAsType

workbook = Workbook("pivot.xlsx")
pivot = workbook.getWorksheets().get("Summary").getPivotTables().get(0)
data_field = pivot.getDataFields().get(0)
data_field.showValuesAs(PivotShowValuesAsType.PERCENTAGE_OF_TOTAL, -1, 0)
pivot.calculateData()
```

The three-argument form takes an **int** base field and base item. Confirm the
base-field/base-item semantics for the installed release; the five-argument form
accepts an explicit `PivotItemPositionType` instead.

## Top-N and sorting

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SortOrder

workbook = Workbook("pivot.xlsx")
pivot = workbook.getWorksheets().get("Summary").getPivotTables().get(0)
row_field = pivot.getRowFields().get(0)

# auto-show, keep the top, count, rank by data field index
row_field.top10AutoShow(True, True, 10, 0)

# sort by labels
row_field.sortBy(SortOrder.ASCENDING)
pivot.calculateData()
```

Read back with `getAutoShowCount()`, `isAutoShow()`, and `getAutoSort()`.
`isAscendShow` is inverted in some bindings: `setAscendShow(False)` often means
"keep the top". Verify against your release.

## Totals and layout

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook("pivot.xlsx")
pivot = workbook.getWorksheets().get("Summary").getPivotTables().get(0)
pivot.setShowRowGrandTotals(True)
pivot.setShowColumnGrandTotals(True)
pivot.setRefreshDataOnOpeningFile(True)
pivot.calculateData()
```

## Common failures

- Empty output: no fields were added, the cache was not refreshed, or
  `calculateData()` was omitted.
- Stale totals: source values changed without a cache refresh and recalculation.
- Wrong aggregation: inspect each data field's `getFunction()` instead of assuming
  every field defaults to sum.
- Missing new rows: expand the source range or use a table as the source before
  refreshing.
- Multiple pivots: determine whether caches are shared before changing a cache
  source or refresh policy.
