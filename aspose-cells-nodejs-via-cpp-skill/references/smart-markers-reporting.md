# Smart markers reporting

`aspose.cells.node` (the C++ binding) does **not** provide `WorkbookDesigner` or Smart Markers processing. The `&=marker` template syntax and the Java binding's `WorkbookDesigner.setDataSource()` / `process()` workflow do not exist in this package. Do not copy Smart Marker examples from Aspose.Cells for Java or other bindings into C++ code.

## Fill a report with ordinary cell writes

Build reports by iterating over data and writing values directly:

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
const rows = [
  ["Customer", "Amount"],
  ["Ada", 125],
  ["Grace", 99]
];
for (let r = 0; r < rows.length; r += 1) {
  for (let c = 0; c < rows[r].length; c += 1) {
    sheet.cells.get(r, c).putValue(rows[r][c]);
  }
}
workbook.save("report.xlsx", cells.SaveFormat.Xlsx);
```

## If Smart Markers are required

- Confirm the installed Node binding actually exposes a designer/marker API before writing any `&=` template. It does not.
- Never emit `WorkbookDesigner`, `setDataSource()`, or `process()` for this binding.
- Otherwise generate the report with ordinary writes as above, or use a different Aspose.Cells binding that documents Smart Markers support.
- Recalculate formulas after writing data when formulas depend on the inserted rows.
- Verify merged cells, styles, and row insertion against the final saved artifact rather than assuming template processing will handle them.
