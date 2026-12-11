# Conversion and rendering

## Save to another format

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook("input.xlsx")

workbook.save("output.xlsx", SaveFormat.XLSX)
workbook.save("output.pdf", SaveFormat.PDF)
workbook.save("output.html", SaveFormat.HTML)
workbook.save("output.svg", SaveFormat.SVG)
workbook.save("output.md", SaveFormat.MARKDOWN)
workbook.save("output.xlsm", SaveFormat.XLSM)
```

`save(path)` uses the default format. Pass a `SaveFormat` when the output type must
be explicit. For detailed control, pass a **save-options object** instead:

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, PdfSaveOptions, PdfCompliance

workbook = Workbook("input.xlsx")
options = PdfSaveOptions()
options.setCompliance(PdfCompliance.PDF_A_1_B)
workbook.save("output.pdf", options)
```

Always pass enum values (`PdfCompliance.PDF_A_1_B`), not raw integers, to enum
setters.

## CSV and text output

A workbook has many worksheets, but CSV/TSV files hold one grid. By default the
active sheet is exported. To emit every sheet in one call, set the export flag.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, TxtSaveOptions, SaveFormat

workbook = Workbook("input.xlsx")
options = TxtSaveOptions()
options.setExportAllSheets(True)
workbook.save("all-sheets.csv", options)

workbook.save("active.csv", SaveFormat.CSV)
```

`setExportAllSheets(True)` writes sheet files into a directory or filename pattern;
confirm the produced names in your release. For one deterministic file, export the
active sheet explicitly or save each worksheet separately.

## HTML output

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, HtmlSaveOptions

workbook = Workbook("input.xlsx")

one = HtmlSaveOptions()
one.setExportActiveWorksheetOnly(True)
workbook.save("active.html", one)

all_sheets = HtmlSaveOptions()
all_sheets.setShowAllSheets(True)
all_sheets.setExportImagesAsBase64(True)
workbook.save("all.html", all_sheets)
```

`setExportImagesAsBase64(True)` embeds images into the HTML, producing a
self-contained file. Otherwise relative image paths can break when the HTML is
moved.

## Render worksheets to images

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import (
    Workbook, ImageOrPrintOptions, ImageType, SheetRender,
)

workbook = Workbook("input.xlsx")
sheet = workbook.getWorksheets().get(0)

options = ImageOrPrintOptions()
options.setImageType(ImageType.PNG)
options.setOnePagePerSheet(False)
options.setOnlyArea(False)
options.setDefaultFont("Arial")

render = SheetRender(sheet, options)
for page in range(render.getPageCount()):
    render.toImage(page, f"sheet-page-{page + 1}.png")
```

Page indices in `SheetRender.toImage` are **0-based**. The renderer uses page setup
(orientation, paper size, print area, margins, scaling) from the worksheet, so set
those properties before rendering.

## Render an entire workbook

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import (
    Workbook, ImageOrPrintOptions, ImageType, WorkbookRender,
)

workbook = Workbook("input.xlsx")
options = ImageOrPrintOptions()
options.setImageType(ImageType.PNG)

render = WorkbookRender(workbook, options)
for page in range(render.getPageCount()):
    render.toImage(page, f"workbook-page-{page + 1}.png")
```

## Fit content to a page before rendering

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, PageOrientationType

workbook = Workbook("input.xlsx")
sheet = workbook.getWorksheets().get(0)
setup = sheet.getPageSetup()
setup.setOrientation(PageOrientationType.LANDSCAPE)
setup.setFitToPagesWide(1)
setup.setFitToPagesTall(1)
setup.setPrintArea("A1:H40")
```

Fit-to-page settings change pagination; render after applying them.

## Common pitfalls

- **Only one sheet exported.** CSV/TSV and HTML default to the active sheet. Set the
  export-all flag or export per sheet.
- **Blank or clipped text in PDF/images.** Install the fonts used by the workbook
  on the rendering host and set a fallback with `ImageOrPrintOptions.setDefaultFont`
  for image rendering. `PdfSaveOptions` has no default-font setter; use
  `FontConfigs.setDefaultFontName` globally.
- **`ImageFormat.PNG` does not exist.** Use `ImageType.PNG`.
- **Stale values.** Recalculate before rendering when formulas were changed:
  `workbook.calculateFormula()`.
- **Wrong page count.** Page setup, print area, margins, and scaling drive
  pagination. Fix those rather than cropping output images.
- **Hard-coded page counts.** Always query `getPageCount()`; do not assume one
  page per sheet.
