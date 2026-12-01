# Conversion and rendering

## Save spreadsheet formats

Use an explicit save format even when the filename has an extension.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
workbook.worksheets.get(0).cells.get("A1").putValue("Hello");
workbook.save("output.xlsx", cells.SaveFormat.Xlsx);
```

A macro-enabled workbook must be saved to a macro-enabled format such as XLSM. Conversion to XLSX removes VBA content.

## PDF

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("input.xlsx");
const options = new cells.PdfSaveOptions();
options.onePagePerSheet = true;
workbook.save("output.pdf", options);
```

`onePagePerSheet` is a deliberate scaling choice and can make large sheets unreadable. For ordinary pagination, configure each worksheet instead:

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("input.xlsx");
const setup = workbook.worksheets.get(0).pageSetup;
setup.orientation = cells.PageOrientationType.Landscape;
setup.paperSize = cells.PaperSizeType.PaperA4;
setup.fitToPagesWide = 1;
setup.fitToPagesTall = 0;
workbook.save("paged.pdf", new cells.PdfSaveOptions());
```

Recalculate formulas and charts before rendering. Install the workbook's fonts and compare page count and text clipping in the production environment.

## HTML

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("input.xlsx");
const options = new cells.HtmlSaveOptions();
options.exportActiveWorksheetOnly = true;
workbook.save("output.html", options);
```

HTML export can create related resources. Return the complete documented output rather than only the main file when images or other assets are emitted.

## Worksheet images

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("input.xlsx");
const sheet = workbook.worksheets.get(0);
const options = new cells.ImageSaveOptions(cells.SaveFormat.Png);
const renderer = new cells.SheetRender(sheet, options);
renderer.toImage(0, "sheet-1.png");
```

Check `renderer` page count for multi-page sheets. Image conversion is paginated rendering, not a screenshot of Excel.

## CSV and TSV

Text export normally targets the active worksheet unless configured otherwise. Select the active sheet deliberately, or set `options.exportAllSheets = true` on `TxtSaveOptions` where supported. Encoding, delimiter, quote handling, dates, formulas, and multiple sheets require explicit decisions; XLSX-only features cannot survive CSV.

## Printing

`aspose.cells.node` does not expose a direct printer API such as `SheetRender.toPrinter()` in 26.9.0. Render to PDF or images with `WorkbookRender`/`SheetRender`, then hand the resulting file to an operating-system or service-side printing component. Configure page margins, paper size, and orientation before rendering; do not rely on defaults.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("input.xlsx");
const sheet = workbook.worksheets.get(0);
const setup = sheet.pageSetup;
setup.paperSize = cells.PaperSizeType.PaperA4;
setup.orientation = cells.PageOrientationType.Portrait;

const options = new cells.ImageOrPrintOptions();
const renderer = new cells.SheetRender(sheet, options);
renderer.toImage(0, "sheet-1.png");
```

Printing configuration and output vary between operating systems. Validate the rendered artifact against the actual target printer.
