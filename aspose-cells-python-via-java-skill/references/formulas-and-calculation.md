# Formulas and calculation

## Recalculate before reading results

Setting a formula does not evaluate it. Read a computed value only after
calculation.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
cells = sheet.getCells()
cells.get("A1").putValue(10)
cells.get("A2").putValue(20)
cells.get("A3").setFormula("=SUM(A1:A2)")

workbook.calculateFormula()
print(cells.get("A3").getDoubleValue())
workbook.save("calculated.xlsx", SaveFormat.XLSX)
```

Use invariant Excel formula text: English function names, comma argument
separators, and A1 references. Do not build formulas with locale-specific decimal
separators.

## Editing formulas

Re-run calculation after changing a formula or any precedent value. A previously
cached result can look plausible but be stale, and a new formula can return
`None`, `0`, or an old cached value until calculation runs.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook("input.xlsx")
sheet = workbook.getWorksheets().get(0)
sheet.getCells().get("C1").setFormula("=A1*B1")
sheet.getCells().get("C2").setR1C1Formula("=RC[-2]*RC[-1]")
workbook.calculateFormula()
```

`setFormula` stores A1-style text; `setR1C1Formula` stores R1C1-style text. Read
them back with `getFormula()` and `getR1C1Formula()`.

## Defined names

Workbook-level names are reached through the worksheet collection.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
sheet.setName("Pricing")

names = workbook.getWorksheets().getNames()
index = names.add("TaxRate")
names.get(index).setRefersTo("=Pricing!$B$1")

sheet.getCells().get("B1").putValue(0.2)
sheet.getCells().get("A1").putValue(100)
sheet.getCells().get("C1").setFormula("=A1*TaxRate")
workbook.calculateFormula()
```

Quote sheet names containing spaces or punctuation in both formulas and
`refersTo` strings, for example `='Sales Data'!$A$1`.

## Calculation mode and iterative calculation

Auto calculation is the default. To batch many edits and calculate once yourself,
switch to manual mode:

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, CalcModeType

workbook = Workbook()
settings = workbook.getSettings().getFormulaSettings()
settings.setCalculationMode(CalcModeType.MANUAL)
# ... edit many cells ...
workbook.calculateFormula()
settings.setCalculationMode(CalcModeType.AUTOMATIC)
```

Circular references need an intentional iterative setup, not repeated
recalculation:

```python
from asposecells.api import Workbook

workbook = Workbook("circular.xlsx")
formula_settings = workbook.getSettings().getFormulaSettings()
formula_settings.setEnableIterativeCalculation(True)
formula_settings.setMaxIteration(100)
formula_settings.setMaxChange(0.001)
workbook.calculateFormula()
```

## Array and shared formulas

`Cell.setArrayFormula`, `setSharedFormula`, and `setDynamicArrayFormula` exist with
several overloads. They are version- and shape-sensitive (row/column counts,
R1C1 flags, cached values). Verify the exact overload in the installed
`asposecells/api.pyi` before emitting one, and recalculate afterwards.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook()
cell = workbook.getWorksheets().get(0).getCells().get("A1")
cell.setArrayFormula("=ROW(A1:A3)", 3, 1)
workbook.calculateFormula()
```

## Troubleshooting

- `#REF!`, `#NAME?`, `#VALUE!`: fix the source formula/range; do not replace an
  error with zero.
- Formula still shows an old value: call `workbook.calculateFormula()` after the
  last edit and before reading.
- Defined name not found: check the name's scope and spelling; quote sheet names
  with spaces.
- Calculation is slow: batch edits, then calculate once. Large dependency chains
  are expensive.
- External workbook links: Aspose calculates with known values; missing external
  data cannot be inferred.
