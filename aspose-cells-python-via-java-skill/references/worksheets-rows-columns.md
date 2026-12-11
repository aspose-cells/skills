# Worksheets, rows, and columns

All sheet, row, and column indices are **0-based**.

## Add, copy, and remove sheets

`WorksheetCollection.add()` returns an index, while `add("Name")` returns the new
`Worksheet` directly. `addCopy()` returns an index.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook()
sheets = workbook.getWorksheets()
sheets.get(0).setName("Source")
sheets.get(0).getCells().get("A1").putValue("Hello")

output = sheets.add("Output")            # returns a Worksheet
output.getCells().get("A1").putValue("World")

copied_index = sheets.addCopy("Source")  # returns an index
sheets.get(copied_index).setName("Source Copy")
sheets.removeAt("Source Copy")

workbook.save("sheets.xlsx", SaveFormat.XLSX)
```

Check sheet-name validity and duplicates before saving. Keep at least one visible
worksheet in a workbook. Use `setVisible(False)` to hide a sheet, not delete it.

## Insert, delete, resize

Insert/delete APIs update dependent references and formulas themselves. Do not
rewrite formulas a second time.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook("input.xlsx")
sheet = workbook.getWorksheets().get(0)
cells = sheet.getCells()

cells.insertRows(1, 2)
cells.deleteRows(5, 1)
cells.insertColumns(2, 1)
cells.deleteColumns(4, 1)

cells.setColumnWidth(0, 20)
cells.setRowHeight(0, 24)
sheet.autoFitColumns()
sheet.autoFitColumn(1)
sheet.freezePanes("A2", 1, 0)
```

When deleting several unrelated rows by original index, iterate **bottom-up** so
earlier deletions do not change the indices still to process. Recalculate
formulas after structural edits before reading cached results.

## Ranges, merges, and clearing

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
cells = sheet.getCells()

cells.get("A1").putValue("Merged title")
cells.merge(0, 0, 1, 3)          # firstRow, firstColumn, totalRows, totalColumns
cells.unMerge(0, 0, 1, 3)

range_ = cells.createRange("B2:C4")
range_.setValue("x")
range_.clearContents()
```

`Cells.createRange(address)` and `createRange(firstRow, firstColumn, totalRows,
totalColumns)` return a `Range`. A range has its own `setValue`, `clearContents`,
`clearFormats`, `setStyle`, and `applyStyle` methods.

## Tables (ListObjects)

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
data = [
    ["Region", "Amount"],
    ["North", 125],
    ["South", 99],
    ["West", 140],
]
for r, row in enumerate(data):
    for c, value in enumerate(row):
        sheet.getCells().get(r, c).putValue(value)

index = sheet.getListObjects().add(0, 0, 3, 1, True)  # startRow, startCol, endRow, endCol, hasHeaders
table = sheet.getListObjects().get(index)
table.setDisplayName("SalesTable")
table.setShowTotals(True)

workbook.save("table.xlsx", SaveFormat.XLSX)
```

A table header row must contain header values, and the display name must be
unique, with no spaces. `getListColumns()` exposes the column objects.

## AutoFilter and sorting

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, CellArea, SortOrder

workbook = Workbook("input.xlsx")
sheet = workbook.getWorksheets().get(0)

filter_ = sheet.getAutoFilter()
filter_.setRange("A1:C10")
filter_.addFilter(0, "North")
filter_.refresh()

sorter = workbook.getDataSorter()
sorter.setHasHeaders(True)
sorter.addKey(1, SortOrder.DESCENDING)
sorter.sort(sheet.getCells(), CellArea.createCellArea(0, 0, 9, 2))
```

`AutoFilter.addFilter(fieldIndex, criteria)` uses a 0-based column index relative
to the filter range. `refresh()` (or `refresh(hideRows)`) reapplies the filter.
The `DataSorter` key index is relative to the sorted area; set `hasHeaders(True)`
first when the first row is a header.

## Data validation

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, CellArea, ValidationType

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
area = CellArea.createCellArea(0, 1, 99, 1)   # column B, rows 1-100

index = sheet.getValidations().add(area)
validation = sheet.getValidations().get(index)
validation.setType(ValidationType.LIST)
validation.setFormula1('"Open,Closed"')
validation.setInCellDropDown(True)
validation.setIgnoreBlank(True)
validation.setInputMessage("Choose a status")
```

For a range-based list, set `formula1` to a range such as `"=$E$1:$E$3"` (with
quotes handled by the Excel formula syntax you choose). List literals are wrapped
in double quotes.

## Protection

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, ProtectionType

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
sheet.getCells().get("A1").putValue("editable")

# Unlock the cells that should remain editable, then protect the sheet.
style = sheet.getCells().get("A1").getStyle()
style.setLocked(False)
sheet.getCells().get("A1").setStyle(style)

sheet.protect(ProtectionType.CONTENTS, "secret")
```

Protection is not encryption. Use file encryption (`setEncryptionOptions`) when
confidentiality is required.

## Remove duplicate rows

```python
from asposecells.api import Workbook

workbook = Workbook("duplicates.xlsx")
workbook.getWorksheets().get(0).getCells().removeDuplicates()
workbook.calculateFormula()
```

The parameterless overload scans the used range. The overload with
`(startRow, startColumn, endRow, endColumn, hasHeaders, columnOffsets)` is
version-sensitive for `columnOffsets`; verify it in the installed stub.
