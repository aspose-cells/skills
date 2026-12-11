# Performance and large files

## Choose the memory mode before loading

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, LoadOptions, MemorySetting

options = LoadOptions()
options.setMemorySetting(MemorySetting.MEMORY_PREFERENCE)
workbook = Workbook("large.xlsx", options)
```

`MEMORY_PREFERENCE` favors a smaller memory footprint over raw speed. For write
heavy jobs it can also be set on the workbook after creation:
`workbook.getSettings().setMemorySetting(MemorySetting.MEMORY_PREFERENCE)`.
There is no `Workbook.setMemorySetting` method — use the workbook settings object.

## Skip data you do not need at load time

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import (
    Workbook, LoadOptions, LoadFilter, LoadDataFilterOptions,
)

options = LoadOptions()
options.setLoadFilter(LoadFilter(LoadDataFilterOptions.CELL_DATA))
workbook = Workbook("large.xlsx", options)
```

`LoadFilter(LoadDataFilterOptions.CELL_DATA)` loads only cell data and skips
formatting, charts, and shapes. The available filter values are version-sensitive;
inspect `LoadDataFilterOptions` in the installed stub.

## Import a block instead of writing cell by cell

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, MemorySetting

workbook = Workbook()
workbook.getSettings().setMemorySetting(MemorySetting.MEMORY_PREFERENCE)
sheet = workbook.getWorksheets().get(0)

source = [["Region", "Amount"], ["North", 125], ["South", 99]]
sheet.getCells().importTwoDimensionArray(source, 0, 0)
```

`importTwoDimensionArray(2dArray, firstRow, firstColumn)` is much faster than a
per-cell loop. JPype converts a nested Python list to a Java array; if an overload
rejects it, fall back to the explicit cell loop below rather than guessing at
conversions.

## Read only the used window

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook("large.xlsx")
cells = workbook.getWorksheets().get(0).getCells()
max_row = cells.getMaxDataRow()
max_col = cells.getMaxColumn()

for r in range(max_row + 1):
    row = cells.getRows().get(r)
    for cell in row:
        value = cell.getValue()
```

Do not loop to an arbitrary maximum row. Formatting, comments, or a stray value can
inflate `getMaxDataRow()` dramatically. Bound loops with the data bounds and skip
empty rows where possible.

## Reuse styles and ranges

Getting and setting a `Style` for every cell is a common performance trap. Build a
style once and apply it to a range, row, or column.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, StyleFlag

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
cells = sheet.getCells()

style = workbook.createStyle()
style.getFont().setBold(True)
style.setCustom("#,##0.00")

flag = StyleFlag()
flag.setFontBold(True)
flag.setNumberFormat(True)

cells.applyColumnStyle(1, style, flag)
```

`applyRowStyle` and `applyColumnStyle` apply a style to an entire row/column.
`Range.applyStyle(style, flag)` applies only the flagged attributes. Use
`StyleFlag.setAll(True)` only when you intend to overwrite every attribute.

## Control calculation

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, CalcModeType

workbook = Workbook("large.xlsx")
settings = workbook.getSettings()
formula_settings = settings.getFormulaSettings()
formula_settings.setCalculationMode(CalcModeType.MANUAL)
formula_settings.setCalculateOnSave(False)

# ... modify many cells ...

workbook.calculateFormula()
```

In manual mode, formulas stay dirty until you call `calculateFormula()`. This avoids
recalculating the workbook after every write. Enable `setPrecisionAsDisplayed(True)`
only when matching displayed precision is intended; it changes stored results.

## Write in one pass

Avoid repeated `save()` calls. Build the workbook, recalculate once, then save once.
When producing several formats, reuse the in-memory workbook:

```python
from asposecells.api import SaveFormat

workbook = Workbook("circular.xlsx")
workbook.calculateFormula()
workbook.save("out.xlsx", SaveFormat.XLSX)
workbook.save("out.pdf", SaveFormat.PDF)
```

Rendering or converting a very large workbook can require more memory than editing
it. Increase the JVM heap (`-Xmx`) if the host allows, and test with production-sized
files rather than samples.

## Checklist

- Set the load memory mode before opening large inputs.
- Filter out unused data at load time.
- Import arrays in bulk.
- Reuse styles; apply them to ranges/rows/columns.
- Switch to manual calculation and recalculate once.
- Save once per target format.
- Measure with real files; do not extrapolate from tiny samples.
