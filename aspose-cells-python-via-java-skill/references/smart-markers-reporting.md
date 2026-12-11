# Smart markers and reporting

Smart markers turn a cell template into a repeating report. `WorkbookDesigner`
reads `&=` markers in a worksheet, binds a named data source, and expands rows.

## Minimal report

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, WorkbookDesigner, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)

# Build a template in code; in practice you can load a prepared .xlsx instead.
sheet.getCells().get("A1").putValue("&=Sales.Region")
sheet.getCells().get("B1").putValue("&=Sales.Amount")
sheet.getCells().get("D1").putValue("&=$ReportTitle")

designer = WorkbookDesigner()
designer.setWorkbook(workbook)
designer.setJsonDataSource(
    "Sales",
    '[{"Region":"North","Amount":125},'
    '{"Region":"South","Amount":99},'
    '{"Region":"West","Amount":140}]',
)
designer.setDataSource("ReportTitle", "Quarterly Sales")
designer.process()

result = designer.getWorkbook()
result.calculateFormula()
result.save("report.xlsx", SaveFormat.XLSX)
```

`&=Sales.Region` and `&=Sales.Amount` share the `Sales` JSON source. The marker
cell's row is repeated for each bound record; surrounding columns are copied with
it. `&=$ReportTitle` is a simple variable, not a repeating field.

`setDataSource` expects a **Java** data source (for example a `ResultSet`, a Java
collection of beans, or an `ICellsDataTable` implementation). A Python `list` of
`dict` objects is not automatically a supported smart-marker table; use
`setJsonDataSource` for JSON-shaped data or adapt the rows to a Java data source.

## Use a real template file

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, WorkbookDesigner, SaveFormat

with open("sales.json", "r", encoding="utf-8") as fh:
    sales_json = fh.read()

designer = WorkbookDesigner()
designer.setWorkbook(Workbook("template.xlsx"))
designer.setJsonDataSource("Sales", sales_json)
designer.setCalculateFormula(True)
designer.process()
designer.getWorkbook().save("report.xlsx", SaveFormat.XLSX)
```

Design the `.xlsx` template in Excel with the markers already placed. Keep marker
names identical to the data-source name and field keys.

## JSON data

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import WorkbookDesigner, SaveFormat

designer = WorkbookDesigner(Workbook("template.xlsx"))
designer.setJsonDataSource("Sales", '[{"Region":"North","Amount":125}]')
designer.process()
designer.getWorkbook().save("json-report.xlsx", SaveFormat.XLSX)
```

`setJsonDataSource(name, json)` binds a JSON **string**; see
`../assets/sample-data.json` for an example array.  To bind a JSON file, read
its contents first as shown above. `setDataSource(name, value)` is for variables
and Java-backed data sources, not for arbitrary Python objects.

## Subtotals and totals

Smart markers accept aggregate suffixes, for example `&=Sales.Amount(sum)` for a
field total. The full suffix set (subtotals, counts, and other parameters) is
release-sensitive. Place a total marker in its own cell/row so expansion does not
overwrite it, and verify the produced layout instead of assuming a suffix is
accepted.

## Template authoring rules

- Marker names are case-sensitive; the data-source name must match exactly.
- Keep one bound source per marker path: `&=Sales.Amount` needs the `Sales` source.
- Do not leave stray `&=` text in cells that should not expand.
- Format the marker row (number formats, borders, fonts); the format is copied to
  every repeated row.
- After processing, recalculate if formulas depend on the inserted values.
- Use `designer.setCalculateFormula(True)` for formula-heavy templates.

## Clean up

Call `designer.clearDataSource()` between report runs that share a designer, then
rebind the new data. Reuse a template workbook per process, not across threads —
the designer holds mutable state.
