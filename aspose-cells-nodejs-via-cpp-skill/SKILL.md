---
name: aspose-cells-nodejs-via-cpp-skill
description: Create, debug, and review CommonJS spreadsheet code with Aspose.Cells for Node.js via C++. Use for the aspose.cells.node npm package, Excel automation, formulas, formatting, charts, conversion, or licensing. Do not use for aspose.cells (Java binding), other language bindings, GridJs, or GridWeb.
license: Proprietary. See the Aspose EULA.
---

# Aspose.Cells for Node.js via C++

## Mental model

This skill targets **Aspose.Cells for Node.js via C++**, imported from the `aspose.cells.node` npm package. It is a native C++ Node addon that does **not** need a JDK, unlike the `aspose.cells` Java binding. API style is covered by golden rule 3.

Aspose.Cells is an in-memory document object model, not Excel. Formulas, charts, and pivot caches do not refresh themselves. Rows, columns, and sheets are **0-based**. The C++ binding has native `putValue(Date)` overloads, so it does not require the Java binding's explicit `DateTime` construction; still set an explicit display format because Excel stores dates as serial numbers and rendering depends on the cell format. Verify any bulk-import API against the installed release rather than assuming JavaScript objects/arrays bridge automatically. `aspose.cells.node` has no `WorkbookDesigner` or Smart Markers API; generate reports with ordinary cell writes.

## Golden rules

1. **Use the right package.** `const cells = require("aspose.cells.node")`; never substitute `aspose.cells` (Java binding). See [setup](references/setup-and-licensing.md).
2. **License before creating a workbook.** Set the license once at process startup. See [licensing](references/setup-and-licensing.md).
3. **Use property-first API.** Collections are properties (`workbook.worksheets`, `sheet.cells`) with `.get(index)` to reach items; values are assigned directly (`cell.formula`, `cell.value`, `worksheet.name`), not via deprecated `setFormula()`/`getValue()`. Action methods like `putValue()`, `calculateFormula()`, `getStyle()`/`setStyle()` stay methods. Enums are PascalCase members of the single `AsposeCells` root (`SaveFormat.Xlsx`, `AsposeCells.PivotFieldType.Row`); there is no `AsposeCells.Pivot` sub-namespace.
4. **Recalculate explicitly.** Call `workbook.calculateFormula()` after formula edits and before reading computed values. See [formulas](references/formulas-and-calculation.md).
5. **A value is not its display format.** Set a number/date format explicitly. Mutate a cell's style copy and write it back with `setStyle()`. Reuse styles in loops. See [styles](references/styles-and-formatting.md).
6. **Indices are 0-based.** Insert/delete operations update references themselves; do not adjust formulas a second time. Delete repeated rows bottom-up. See [worksheets](references/worksheets-rows-columns.md).
7. **Use explicit save options for rendering.** Configure PDF, HTML, and image output rather than relying on defaults or the host machine's fonts. See [conversion](references/conversion-and-rendering.md).
8. **Refresh charts and pivots.** Call `chart.calculate()` before rendering and refresh the pivot cache before `pivot.calculateData()`. See [charts](references/charts.md) and [pivots](references/pivot-tables.md).
9. **Tune large files deliberately.** Load with `MemorySetting.MemoryPreference`; keep one workbook per execution context. See [performance](references/performance-and-large-files.md).
10. **Native addon means platform-specific binaries.** Cross-platform deployment requires the correct prebuilt `.node` binary for each platform/architecture. See [cross-platform deployment](references/cross-platform-deployment.md).
11. **No direct printer API.** Render to PDF/images and print with platform tooling. See [conversion](references/conversion-and-rendering.md).
12. **Preserve macro formats.** Saving VBA content as `.xlsx` removes macros. Use `.xlsm` or another macro-enabled format. See [VBA](references/vba-macros.md).
13. **Sign last.** Editing or saving after digital signing invalidates the signature. See [signatures](references/digital-signatures-and-document-properties.md).
14. **Slicers attach to pivots or tables.** Sparkline colors use `CellsColor`, not `Color` directly. See [slicers](references/slicers-and-sparklines.md).
15. **A wrong member name does not throw.** A stray assignment such as `cells.get("E1").totallyBogusProperty = 99` creates a JavaScript property and the snippet still runs, so no structural check catches it. Verify every member against the installed package and execute the snippet; never derive names from .NET or another binding.

## Quickstart

```javascript
const cells = require("aspose.cells.node");

// Once per process, before constructing any workbook. Omit only for evaluation.
const license = new cells.License();
license.setLicense("Aspose.Cells.lic");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
sheet.cells.get("A1").putValue("Price");
sheet.cells.get("B1").putValue(42.5);
sheet.cells.get("C1").formula = "=B1*2";
workbook.calculateFormula();
workbook.save("output.xlsx", cells.SaveFormat.Xlsx);
```

## Reference routing

| Task or symptom | Read |
| --- | --- |
| Install, native addon setup, license, evaluation watermark | [Setup and licensing](references/setup-and-licensing.md) |
| Windows, Linux, macOS, Docker, fontconfig, cross-arch | [Cross-platform deployment](references/cross-platform-deployment.md) |
| Values, types, iteration, import/export, dates | [Cell values and data](references/cell-values-and-data.md) |
| Styles, number formats, borders, conditional formatting | [Styles and formatting](references/styles-and-formatting.md) |
| Formula results, recalculation, names, calculation options | [Formulas and calculation](references/formulas-and-calculation.md) |
| Sheets, rows, columns, ranges, tables, validation, protection | [Worksheets, rows, and columns](references/worksheets-rows-columns.md) |
| Pictures, text boxes, shapes, comments | [Images and shapes](references/images-and-shapes.md) |
| Chart creation, series, rendering | [Charts](references/charts.md) |
| Pivot creation, fields, show-values-as, top-N, sort, grouping, cache refresh | [Pivot tables](references/pivot-tables.md) |
| XLSX/CSV/PDF/HTML/images, page layout, printing via rendered files | [Conversion and rendering](references/conversion-and-rendering.md) |
| Large files, memory, worker isolation | [Performance and large files](references/performance-and-large-files.md) |
| Smart Markers are unsupported; report filling with ordinary writes | [Smart markers](references/smart-markers-reporting.md) |
| VBA modules and macro-enabled output | [VBA macros](references/vba-macros.md) |
| Digital signatures and document properties | [Signatures and properties](references/digital-signatures-and-document-properties.md) |
| Slicers and sparklines | [Slicers and sparklines](references/slicers-and-sparklines.md) |
| Existing or embedded OLE objects | [OLE objects](references/ole-objects.md) |

## Version assumptions

This skill documents the current API. Check the installed package before using version-sensitive overloads.

Official references:

- [Getting started](https://docs.aspose.com/cells/nodejs-cpp/getting-started/)
- [API reference](https://reference.aspose.com/cells/nodejs-cpp/)
- [npm package](https://www.npmjs.com/package/aspose.cells.node)

## Validation

Run `node verifier/verify.js` to check frontmatter, local Markdown links, and JavaScript syntax. If `aspose.cells.node` is installed, add `--runtime` for a real workbook round-trip smoke test.
