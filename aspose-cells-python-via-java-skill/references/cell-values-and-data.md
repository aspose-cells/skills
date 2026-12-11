# Cell values and data

## Typed writes

Use `get(row, column)` with 0-based indices or `get("A1")`. `putValue()` accepts
strings, numbers, and booleans without constructing a cell object yourself.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook()
cells = workbook.getWorksheets().get(0).getCells()
cells.get("A1").putValue("Quantity")
cells.get("B1").putValue(12)
cells.get("C1").putValue(19.95)
cells.get("D1").putValue(True)
cells.get("E1").putValue(42.5)
```

`putValue` has overloads for `bool`, `int`, `double`, `str`, date/time, and
`object`. Keep the Python type aligned with the intended cell type.

## Typed reads

Read with the accessor that matches the cell type. On mixed or untrusted data,
check `getType()` first and compare against `CellValueType`.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, CellValueType

workbook = Workbook("input.xlsx")
cell = workbook.getWorksheets().get(0).getCells().get("B1")
value_type = cell.getType()

if value_type == CellValueType.IS_NUMERIC:
    value = cell.getDoubleValue()
elif value_type == CellValueType.IS_STRING:
    value = cell.getStringValue()
elif value_type == CellValueType.IS_BOOL:
    value = cell.getBoolValue()
else:
    value = cell.getStringValue()
```

`getValue()` returns the cached value; it can be stale until formulas are
recalculated. `getDisplayStringValue()` returns the text as displayed, including
the number format.

## Dates and times

A Python `datetime` is not automatically a Java date across the JPype boundary.
The portable patterns are:

1. Write a string plus an explicit date number format (best for reporting).
2. Convert to an Excel serial or a Java date type the installed release
   documents, then set a date format, and verify the round-trip.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook()
cell = workbook.getWorksheets().get(0).getCells().get("A1")
cell.putValue("2026-11-23")

style = cell.getStyle()
style.setCustom("yyyy-mm-dd")
cell.setStyle(style)
```

`style.setNumber(14)` selects a built-in date format (`m/d/yyyy`). Do not assume
a locale-specific format string survives other consumers; test the final Excel or
PDF output.

## Formulas vs values

Use `setFormula()` for a formula and `putValue()` for a literal. A formula cell's
cached value is only current after calculation.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook()
cells = workbook.getWorksheets().get(0).getCells()
cells.get("A1").putValue(10)
cells.get("A2").putValue(20)
cells.get("A3").setFormula("=SUM(A1:A2)")
workbook.calculateFormula()
print(cells.get("A3").getDoubleValue())
```

## Bulk import

For a ready-made input, see `../assets/sample-data.csv`. For small and medium imports, a typed write loop is the most portable and
predictable route:

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

rows = [
    ["Region", "Amount"],
    ["North", 125.5],
    ["South", 99.0],
]
workbook = Workbook()
cells = workbook.getWorksheets().get(0).getCells()
for r, row in enumerate(rows):
    for c, value in enumerate(row):
        cells.get(r, c).putValue(value)
```

`Cells.importTwoDimensionArray`, `importArray`, and `importArrayList` exist, but
they expect Java-compatible array/collection types. If you use them, verify the
exact overload and the conversion on your installed JPype/`asposecells` build.
Do not assume nested Python lists, `array.array`, or NumPy arrays are accepted
everywhere.

## Iterate existing cells

Avoid scanning a large rectangle with `cells.get(r, c)`: accessing a missing cell
can materialize it and grow the workbook. Iterate the materialized rows and cells
instead.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook("input.xlsx")
rows = workbook.getWorksheets().get(0).getCells().getRows()
row_it = rows.iterator()
while row_it.hasNext():
    row = row_it.next()
    cell_it = row.iterator()
    while cell_it.hasNext():
        cell = cell_it.next()
        print(cell.getName(), cell.getStringValue())
```

On JPype builds that expose Java `Iterable` objects directly, `for row in rows:`
and `for cell in row:` also work; the explicit `iterator()` loop is the portable
form.

## Find and replace

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, FindOptions, LookInType, LookAtType

workbook = Workbook("input.xlsx")
sheet = workbook.getWorksheets().get(0)
options = FindOptions()
options.setLookInType(LookInType.VALUES)
options.setLookAtType(LookAtType.CONTAINS)

cell = sheet.getCells().find("draft", None, options)
while cell is not None:
    print(cell.getName())
    cell = sheet.getCells().find("draft", cell, options)

count = sheet.replace("draft", "final")
print("replaced", count)
```

Check the enum members `LookInType` / `LookAtType` in the installed stub; they
follow the Java API. Formulas are not replaced by `replace()` unless the search
options target formulas.
