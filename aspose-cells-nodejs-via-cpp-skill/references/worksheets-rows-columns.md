# Worksheets, rows, and columns

All sheet, row, and column indices are 0-based.

## Add, copy, and remove sheets

Collection `add()` methods commonly return an index; retrieve the object from the collection rather than treating the return value as a worksheet.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheets = workbook.worksheets;
sheets.get(0).name = "Source";

const addedIndex = sheets.add();
sheets.get(addedIndex).name = "Output";
const copiedIndex = sheets.addCopy("Source");
sheets.get(copiedIndex).name = "Source Copy";
sheets.removeAt("Source Copy");
```

Check sheet-name validity and duplicates before saving. Keep at least one visible worksheet in a workbook.

## Insert and delete structural elements

Insert/delete APIs update dependent references and formulas themselves. Do not manually rewrite formulas a second time.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("input.xlsx");
const sheet = workbook.worksheets.get(0);
sheet.cells.insertRows(1, 2);
sheet.cells.deleteRows(5, 1);
sheet.cells.insertColumns(2, 1);
sheet.cells.deleteColumns(4, 1);
sheet.autoFitColumn(0);
```

When deleting several unrelated rows by index, iterate bottom-up so earlier deletions do not change the indices still to process. Recalculate formulas after structural edits before reading cached results.

## Ranges and tables

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
const rows = [
  ["Region", "Amount"],
  ["North", 125],
  ["South", 99]
];
for (let r = 0; r < rows.length; r += 1) {
  for (let c = 0; c < rows[r].length; c += 1) {
    sheet.cells.get(r, c).putValue(rows[r][c]);
  }
}

const tableIndex = sheet.listObjects.add(0, 0, 2, 1, true);
sheet.listObjects.get(tableIndex).displayName = "SalesTable";
sheet.autoFitColumn(0);
sheet.autoFitColumn(1);
```

A table header row must contain appropriate header values. Keep table display names unique and free of spaces.

## Data validation

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
const area = new cells.CellArea();
area.startRow = 0;
area.endRow = 99;
area.startColumn = 1;
area.endColumn = 1;

const index = sheet.validations.add(area);
const validation = sheet.validations.get(index);
validation.type = cells.ValidationType.List;
validation.formula1 = '"Open,Closed"';
```

`CellArea` fields are **camelCase** (`startRow`, `endRow`, `startColumn`, `endColumn`). PascalCase names silently create stray properties instead of throwing.

Use worksheet protection only after setting the desired editable cells and protection options. `Worksheet.protect` requires the **3-argument** overload `(type, password, oldPassword)`; a 2-argument call throws. `Workbook.protect` is the opposite — 2 arguments work and 3 throw. Protection is not encryption; use file encryption when confidentiality is required.
