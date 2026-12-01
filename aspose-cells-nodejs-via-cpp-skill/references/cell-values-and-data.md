# Cell values and data

## Typed reads and writes

Use `get(row, column)` with 0-based indices or `get("A1")`. `putValue()` handles common primitive values without constructing a cell object yourself.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const cellsApi = workbook.worksheets.get(0).cells;
cellsApi.get("A1").putValue("Quantity");
cellsApi.get("B1").putValue(12);
cellsApi.get("C1").putValue(19.95);
cellsApi.get("D1").putValue(true);

const quantity = cellsApi.get("B1").value;
console.log(quantity, cellsApi.get("B1").type);
```

Use the `stringValue`, `doubleValue`, or `boolValue` properties only when the cell's actual type is compatible. Check `type` against `CellValueType` when reading untrusted mixed data. Do not silently stringify formulas or numbers before applying formatting.

## Dates

The C++ binding has a `putValue(Date)` overload that converts a JavaScript `Date` to an Excel date/time value. Use it when arithmetic on the serial date value is needed, and set an explicit display format for human readability. Be aware of timezone interpretation when constructing the `Date`.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const cell = workbook.worksheets.get(0).cells.get("A1");
cell.putValue(new Date(2026, 10, 23)); // Nov 23, 2026 (months are 0-based)
const style = cell.getStyle();
style.custom = "yyyy-mm-dd";
cell.setStyle(style);
```

If all you need is a displayable date string with no arithmetic, an ISO string plus a format is simpler and avoids timezone interpretation questions:

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const cell = workbook.worksheets.get(0).cells.get("A1");
cell.putValue("2026-11-23");
const style = cell.getStyle();
style.custom = "yyyy-mm-dd";
cell.setStyle(style);
```

## Write rows

The C++ binding can import plain JavaScript arrays of values directly; it does not have the Java-binding limitation against them. Small to medium imports can be done as typed writes:

```javascript
const cells = require("aspose.cells.node");

const rows = [
  ["North", 10, 125.5],
  ["South", 8, 99.0]
];

const workbook = new cells.Workbook();
const cellsApi = workbook.worksheets.get(0).cells;
for (let r = 0; r < rows.length; r += 1) {
  for (let c = 0; c < rows[r].length; c += 1) {
    cellsApi.get(r, c).putValue(rows[r][c]);
  }
}
```

For a large import, reuse styles and use the memory guidance in [performance](performance-and-large-files.md). Do not assume a `Cells.importArray()` method exists: check the installed release for the exact bulk-import API (`JsonUtility.importData()` is one documented option) and verify its overload before using it.

## Iterate existing cells

Avoid scanning a large rectangle with `cells.get(r, c)`: accessing missing cells can instantiate them and grow the workbook. Iterate materialized rows and their cells instead.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("input.xlsx");
const rows = workbook.worksheets.get(0).cells.rows;
for (let r = 0; r < rows.count; r += 1) {
  const row = rows.get(r);
  // Row has no count property; it is iterable over its materialized cells.
  for (const cell of row) {
    console.log(cell.name, cell.value);
  }
}
```

Keep formulas and displayed values distinct: the `value` property returns the cached value, which can be stale until recalculation.
