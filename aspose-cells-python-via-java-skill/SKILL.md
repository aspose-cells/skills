---
name: aspose-cells-python-via-java-skill
description: "Use when writing, debugging, or reviewing Python code that uses Aspose.Cells for Python via Java (the `asposecells` package, API imported from `asposecells.api`) with JPype to create, read, edit, convert, or render spreadsheets (xlsx, xls, xlsm, xlsb, csv, tsv, ods, html, pdf, images). Trigger on `jpype.startJVM`, `import asposecells`, `from asposecells.api import ...`, `Workbook`, `CellsHelper`, JavaBean calls such as `getWorksheets()`/`getCells()`/`putValue()`, or installing from a distribution zip such as `Aspose.Cells for Python via Java 26.11.zip`. Do NOT use for Aspose.Cells for Python via .NET (`aspose-cells-python`, `aspose.cells`), for the Java/Node.js/C++ bindings, for GridJs/GridWeb, or for other Aspose products."
license: Proprietary. See the Aspose EULA included in the distribution.
---

# Aspose.Cells for Python via Java

## Mental model

This skill targets **Aspose.Cells for Python via Java**: the `asposecells` package
(notice the extra `s`), which is a **JPype bridge to the Java Aspose.Cells
library**. It is not Aspose.Cells for Python via .NET (`aspose.cells`) and not a
native Python implementation.

Because the objects are Java objects reached through JPype, the Python API is the
**Java API**:

- Methods are **camelCase JavaBean accessors**: `workbook.getWorksheets()`,
  `sheet.getCells().get("A1")`, `cell.putValue(42)`, `cell.setFormula("=A1*2")`,
  `cell.getStyle()` / `cell.setStyle(style)`.
- Enums are exposed as Python `IntEnum`-style classes from `asposecells.api`
  (`FileFormatType.XLSX`, `SaveFormat.PDF`, `ChartType.COLUMN`, ...).
- There are **no** Python properties such as `cell.value`, no snake_case
  (`put_value`), and no `cells["A1"]` indexer. Use `cells.get("A1")`.
- Sheet, row, column, chart and pivot indices are **0-based** (row 0 = Excel row 1).

Aspose.Cells is an in-memory **document object model**, not a running copy of
Excel. Formulas do not calculate themselves, charts and pivot caches do not
refresh themselves, and a value is not its display format. Each of those is an
explicit API call, and most real bugs are a missing one.

## Golden rules

Read the linked reference before writing code in that area.

1. **Import `asposecells`, start the JVM, then import the API.** `import
   asposecells` only registers jar paths; `from asposecells.api import ...` loads
   Java classes and fails without a running JVM. Start once per process and shut
   down when the process is done. -> `references/setup-and-licensing.md`
2. **Use the right package.** `import asposecells`, `from asposecells.api import
   Workbook`; never `aspose.cells` (that is the .NET-based binding). ->
   `references/setup-and-licensing.md`
3. **License first.** Apply `License().setLicense(...)` once at startup, before
   creating any `Workbook`, and fail clearly if `workbook.isLicensed()` is false.
   A package released after your support end date can silently run in evaluation
   mode. -> `references/setup-and-licensing.md`
4. **Use JavaBean camelCase names.** `getWorksheets()`, `getCells()`,
   `putValue()`, `setFormula()`, `getStyle()`/`setStyle()`. Never derive a name
   from the .NET property or snake_case it. -> `references/cell-values-and-data.md`
5. **Nothing recalculates itself.** After editing formulas or precedents, and
   before reading a computed value, call `workbook.calculateFormula()`. ->
   `references/formulas-and-calculation.md`
6. **Value != format.** A number or date displays as a raw serial until you set a
   number/date format on the cell style. -> `references/styles-and-formatting.md`
7. **`getStyle()` returns a copy.** Mutate it and call `setStyle()`. Bulk-format
   with `workbook.createStyle()` + a `StyleFlag` applied to a `Range`, row or
   column; reuse styles rather than creating one per cell. ->
   `references/styles-and-formatting.md`
8. **Everything is 0-based.** `insertRows`/`deleteRows`/`insertColumns`/
   `deleteColumns` already shift formulas and references; do not adjust them a
   second time. Delete repeated rows bottom-up in loops. ->
   `references/worksheets-rows-columns.md`
9. **State rendering options explicitly.** Use `PdfSaveOptions`,
   `ImageOrPrintOptions`, or `PageSetup` instead of relying on defaults; install
   the fonts used by the workbook in the rendering environment. ->
   `references/conversion-and-rendering.md`
10. **Streams need an explicit format/options.** `workbook.save(stream, options)`
    or `workbook.save(stream, saveFormat)`; reset the Python stream position on
    the caller side after saving. -> `references/conversion-and-rendering.md`
11. **Refresh charts and pivots before reading or rendering.** Call
    `chart.calculate()`; for pivots call `pivot.getPivotCache().refresh()` then
    `pivot.calculateData()`. -> `references/charts.md`,
    `references/pivot-tables.md`
12. **Dates need a deliberate bridge.** A Python `datetime` is not automatically a
    Java date. Write an ISO/date string plus an explicit number format, or build
    the exact Java date type the installed release documents and test the
    round-trip. -> `references/cell-values-and-data.md`
13. **Large files need explicit settings.** Open with a `LoadOptions` whose
    `memorySetting` is `MemorySetting.MEMORY_PREFERENCE`, batch edits, and keep
    one `Workbook` per thread - the object model is not thread-safe. ->
    `references/performance-and-large-files.md`
14. **Preserve macro formats.** Saving VBA content to `.xlsx` silently drops
    macros; save to `.xlsm`/`.xls` and use `workbook.getVbaProject()`. Aspose
    preserves VBA but never executes it. -> `references/vba-macros.md`
15. **Sign last.** Any edit or re-save after adding a digital signature can
    invalidate it. -> `references/digital-signatures-and-document-properties.md`
16. **Slicers attach to a pivot or ListObject**, not to an arbitrary range;
    sparkline colors are `CellsColor`, not `Color`. ->
    `references/slicers-and-sparklines.md`
17. **Do not mix bindings or rely on Python-native conversions.** Python lists,
    dicts, `datetime`, `bytes` and file objects are not all Java arrays,
    `DateTime`, `byte[]` and Java streams. Prefer primitive values and explicit
    APIs; verify any bulk/stream overload against the installed release. ->
    `references/cell-values-and-data.md`, `references/cross-platform-deployment.md`

## Required runtime pattern (JPype + JVM)

```python
import jpype
import asposecells

# Start the JVM once per process, before importing any Java-backed API class.
if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook()
workbook.getWorksheets().get(0).getCells().get("A1").putValue("Hello")
workbook.save("hello.xlsx", SaveFormat.XLSX)

# Optional; often unnecessary because the process is about to exit.
# jpype.shutdownJVM()
```

Rules:

- Call `jpype.startJVM()` **before** `from asposecells.api import ...`.
- Exactly one JVM per process. Guard with `jpype.isJVMStarted()` if init code may
  run twice.
- `jpype.shutdownJVM()` can fail or hang if Java objects are still alive; call it
  at the very end, after saving/disposing, or omit it and let the process exit.
- `asposecells/__init__.py` adds `asposecells/lib/*.jar` to the classpath; do not
  replace those jars manually unless you are deliberately upgrading.

## Quickstart

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

# Production: apply a license before creating the first workbook.
# from asposecells.api import License
# License().setLicense(r"C:\licenses\Aspose.Cells.lic")

workbook = Workbook()                 # or Workbook("input.xlsx")
sheet = workbook.getWorksheets().get(0)
sheet.getCells().get("A1").putValue("Price")
sheet.getCells().get("B1").putValue(42.5)
sheet.getCells().get("C1").setFormula("=B1*2")
workbook.calculateFormula()           # formulas never calculate themselves
workbook.save("output.xlsx", SaveFormat.XLSX)
```

## Version assumptions

Written for **Aspose.Cells for Python via Java 26.11.0** (`setup.py` name
`aspose_cells`, import `asposecells`), on **Python 3.8-3.13**, with
**JPype1 >= 1.2.1** and a **Java runtime/JDK**. The Java object model follows the
official reference at https://reference.aspose.com/cells/python-java/asposecells.api/.

Class, method, and enum names in this skill were checked against the shipped
`asposecells/api.pyi` for 26.11. If you pin a different release, re-run
`python scripts/verify.py` (it reads the installed `.pyi`) before trusting a
snippet.

## When to read which reference

| Task or symptom | Read |
| --- | --- |
| Install from the zip, JVM/JPype startup, license, evaluation watermark | `references/setup-and-licensing.md` |
| Windows/Linux/macOS/Docker, `JAVA_HOME`, headless rendering, fonts | `references/cross-platform-deployment.md` |
| Read/write values, types, dates, import/export, iteration | `references/cell-values-and-data.md` |
| Fonts, colors, borders, number/date formats, conditional formatting | `references/styles-and-formatting.md` |
| Formulas return null/0/stale, recalculation, names, R1C1 | `references/formulas-and-calculation.md` |
| Sheets, rows, columns, ranges, tables, validation, protection, filters | `references/worksheets-rows-columns.md` |
| Pictures, text boxes, shapes, hyperlinks, comments | `references/images-and-shapes.md` |
| Create/format charts; chart image blank or stale | `references/charts.md` |
| Create/refresh pivot tables; pivot shows no or stale data | `references/pivot-tables.md` |
| Save formats, PDF/HTML/image, worksheet images, CSV/TSV, streams, print setup | `references/conversion-and-rendering.md` |
| OutOfMemory, huge files, slow bulk IO, threading, timeouts | `references/performance-and-large-files.md` |
| Fill an Excel template from data with `&=` smart markers | `references/smart-markers-reporting.md` |
| Add/edit/read VBA macros; macros disappear on save; sign a VBA project | `references/vba-macros.md` |
| Digital signatures and built-in/custom document properties | `references/digital-signatures-and-document-properties.md` |
| Slicers over pivots/tables; mini sparkline charts | `references/slicers-and-sparklines.md` |
| Embed another file (Word/PDF/Excel/image) inside a cell | `references/ole-objects.md` |

## Import resolution rules

When generating Python code:

1. Start the JVM, then import every class/enum the snippet uses **from
   `asposecells.api`**. The package exposes the API as one flat module.
2. Import only what is used. One combined import line is fine:
   `from asposecells.api import Workbook, Worksheet, Cells, Cell, SaveFormat`.
3. Do not import from `com.aspose.cells` directly and do not `pip install
   aspose.cells`; those are different products.
4. If a type is not visible in the flat module, inspect the installed
   `asposecells/api.pyi` or run `python scripts/verify.py` rather than guessing.

## Cheat sheet

| Need | Code |
| --- | --- |
| Boot JVM | `if not jpype.isJVMStarted(): jpype.startJVM()` |
| Apply license | `License().setLicense(path)` before any `Workbook` |
| Check license | `workbook.isLicensed()` |
| Version | `CellsHelper.getVersion()` |
| New / open workbook | `Workbook()`, `Workbook("in.xlsx")`, `Workbook(path, loadOptions)` |
| Write a value | `cell.putValue(42.5)` / `putValue("text")` / `putValue(True)` |
| Read a value | branch on `cell.getType()`, then `getStringValue()`/`getDoubleValue()`/`getBoolValue()` |
| Formula | `cell.setFormula("=SUM(A1:A2)")`; then `workbook.calculateFormula()` |
| Date/number display | `style.setCustom("yyyy-mm-dd")` or `style.setNumber(14)`; `cell.setStyle(style)` |
| Edit a style | `s = cell.getStyle(); s.getFont().setBold(True); cell.setStyle(s)` |
| Reuse a style on a range | `r.applyStyle(style, flags)` with `workbook.createStyle()` + `StyleFlag` |
| Add a sheet | `idx = workbook.getWorksheets().add(); workbook.getWorksheets().get(idx)` |
| Insert/delete rows | `cells.insertRows(row, count)`; delete bottom-up in loops |
| Auto-fit | `sheet.autoFitColumns()` / `sheet.autoFitColumn(i)` |
| Freeze panes | `sheet.freezePanes("A2", 1, 0)` |
| Find/replace | `cells.find(...)`, `worksheet.replace(old, new)` |
| Data validation | `v = sheet.getValidations().get(sheet.getValidations().add(area)); v.setType(ValidationType.LIST); v.setFormula1('"A,B"')` |
| Protect a sheet | `sheet.protect(ProtectionType.CONTENTS, "pw")` |
| Add a picture | `sheet.getPictures().add(row, col, "logo.png")` |
| Add a comment | `sheet.getComments().get(sheet.getComments().add("A1")).setNote("...")` |
| Add a chart | `sheet.getCharts().add(ChartType.COLUMN, r1, c1, r2, c2)` |
| Render a chart | `chart.calculate(); chart.toImage("chart.png", options)` |
| Create a pivot | `pt = sheet.getPivotTables().add("Data!A1:B4", r, c)` |
| Refresh a pivot | `pt.getPivotCache().refresh(); pt.calculateData()` |
| Save PDF | `workbook.save("out.pdf", PdfSaveOptions())` |
| Save Excel | `workbook.save("out.xlsx", SaveFormat.XLSX)` |
| Render a sheet to PNG | `SheetRender(sheet, opts).toImage(0, "sheet.png")` |
| Large file | `LoadOptions().setMemorySetting(MemorySetting.MEMORY_PREFERENCE)` |
| Smart markers | `WorkbookDesigner(wb)`, `setJsonDataSource(...)`, `process()` |
| Add a VBA module | `wb.getVbaProject().getModules().add(VbaModuleType.PROCEDURAL, "Module1")` |
| Custom property | `wb.getCustomDocumentProperties().add("Key", "Value")` |
| Detect file format | `FileFormatUtil.detectFileFormat(path).getFileFormatType()` |

## Verifying the docs

`scripts/verify.py` is the single entry point. It needs only Python for the
static checks (frontmatter, local links, Python-block syntax, and an API-symbol
check against the installed `asposecells/api.pyi`):

```bash
python scripts/verify.py
```

Exit code 0 means clean. A reported `Class has no member` error is a real
documentation bug: fix the doc or the snippet. Warnings flag member names that
exist on another class (often Java inheritance the stub does not model); use
`--strict` to make warnings fail.

When `asposecells`, JPype and a Java runtime are available, run the real
round-trip (create -> write -> calculate -> save -> reopen -> convert):

```bash
python scripts/verify.py --runtime
# or directly:
python scripts/smoke_test.py
```

Set `ASPOSE_CELLS_LICENSE=/path/Aspose.Cells.lic` to exercise the licensed path;
otherwise the smoke test runs in evaluation mode. See `README.md` for layout and
maintenance guidance.
