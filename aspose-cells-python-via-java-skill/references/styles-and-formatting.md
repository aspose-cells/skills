# Styles and formatting

## Cell styles are copied

`getStyle()` returns a **copy**. Mutate it and call `setStyle()`; otherwise the
change never reaches the cell.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, Color, TextAlignmentType

workbook = Workbook()
cell = workbook.getWorksheets().get(0).getCells().get("A1")
cell.putValue("Total")

style = cell.getStyle()
style.getFont().setBold(True)
style.getFont().setColor(Color.getDarkBlue())
style.setCustom("#,##0.00")
style.setHorizontalAlignment(TextAlignmentType.RIGHT)
cell.setStyle(style)
```

`style.setNumber(14)` selects a built-in format id; `style.setCustom("yyyy-mm-dd")`
or `setCustom("#,##0.00")` selects an explicit Excel format. A stored value and
its display format are separate concerns.

## Reuse one style for a range

Do not create a separate style for every cell in a large loop. Excel limits the
number of unique formats (about 64,000). Create once, then apply with a
`StyleFlag` that names the attributes to copy.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, StyleFlag, TextAlignmentType

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
style = workbook.createStyle()
style.getFont().setBold(True)
style.setCustom("#,##0.00")
style.setHorizontalAlignment(TextAlignmentType.CENTER)

flags = StyleFlag()
flags.setAll(True)

range_ = sheet.getCells().createRange("A1:C20")
range_.applyStyle(style, flags)
```

Use narrower flags (`setFontBold`, `setNumberFormat`, `setBorders`, ...) instead
of `setAll(True)` when existing fills, borders, or formats must be preserved.

## Borders and fills

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import (
    Workbook, BorderType, CellBorderType, BackgroundType, Color,
)

workbook = Workbook()
cell = workbook.getWorksheets().get(0).getCells().get("A1")
cell.putValue("Header")

style = cell.getStyle()
style.setPattern(BackgroundType.SOLID)
style.setForegroundColor(Color.getYellow())
style.setBorder(BorderType.LEFT_BORDER, CellBorderType.THIN, Color.getBlack())
style.setBorder(BorderType.RIGHT_BORDER, CellBorderType.THIN, Color.getBlack())
style.setBorder(BorderType.TOP_BORDER, CellBorderType.THIN, Color.getBlack())
style.setBorder(BorderType.BOTTOM_BORDER, CellBorderType.THIN, Color.getBlack())
cell.setStyle(style)
```

`Style.setBorder(...)` returns a success flag; it is normal to ignore it when the
enum values are valid. Colors may also be set with `font.setArgbColor(0xFFRRGGBB)` or
`style.setForegroundArgbColor(...)` if a named `Color` factory is not what you
want.

## Rows, columns, and ranges

Style objects can be applied to a whole row or column:

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, StyleFlag

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
style = workbook.createStyle()
style.getFont().setBold(True)
flags = StyleFlag()
flags.setFontBold(True)

sheet.getCells().applyRowStyle(0, style, flags)
sheet.getCells().applyColumnStyle(0, style, flags)
```

`applyRowStyle` / `applyColumnStyle` take 0-based indices. For a rectangular
area, use `createRange(...).applyStyle(...)`.

## Conditional formatting

Conditional formatting belongs to a worksheet and applies to one or more
`CellArea` instances. `CellArea` is created with its static factory
`createCellArea(startRow, startColumn, endRow, endColumn)`.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import (
    Workbook, CellArea, FormatConditionType, OperatorType, Color, BackgroundType,
)

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
for r in range(20):
    sheet.getCells().get(r, 0).putValue(r * 5)

index = sheet.getConditionalFormattings().add()
conditions = sheet.getConditionalFormattings().get(index)
conditions.addArea(CellArea.createCellArea(0, 0, 19, 0))

condition_index = conditions.addCondition(
    FormatConditionType.CELL_VALUE, OperatorType.GREATER_THAN, "50", ""
)
condition = conditions.get(condition_index)
style = condition.getStyle()
style.getFont().setBold(True)
style.setPattern(BackgroundType.SOLID)
style.setForegroundColor(Color.getYellow())
condition.setStyle(style)
```

Operators that take one value should get the second formula argument as an empty
string. Conditional formatting is evaluated by Excel/compatible consumers; it does
not replace an explicit `calculateFormula()` when another API reads cached formula
results.
