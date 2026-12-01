# Formulas and calculation

## Recalculate before reading results

Setting a formula does not evaluate it. Read a computed value only after calculation.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
sheet.cells.get("A1").putValue(10);
sheet.cells.get("A2").putValue(20);
sheet.cells.get("A3").formula = "=SUM(A1:A2)";

workbook.calculateFormula();
console.log(sheet.cells.get("A3").value);
workbook.save("calculated.xlsx", cells.SaveFormat.Xlsx);
```

Use invariant Excel formula text: English function names, comma argument separators, and A1 references unless deliberately using R1C1. Do not build formulas with locale-specific decimal separators.

## Editing formulas

Re-run calculation after changing a formula or any precedent value. A previously cached result can otherwise look plausible but be stale. A newly added formula can return `null`, zero, or an old cached value until this happens.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("input.xlsx");
const sheet = workbook.worksheets.get(0);
sheet.cells.get("C1").formula = "=A1*B1";
sheet.cells.get("C2").r1C1Formula = "=RC[-2]*RC[-1]";
workbook.calculateFormula();
```

## Defined names

Use workbook-level names through the worksheet collection.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const names = workbook.worksheets.names;
const index = names.add("TaxRate");
names.get(index).refersTo = "=Sheet1!$B$1";
workbook.worksheets.get("Sheet1").cells.get("B1").putValue(0.2);
workbook.worksheets.get("Sheet1").cells.get("C1").formula = "=A1*TaxRate";
workbook.calculateFormula();
```

Quote sheet names containing spaces or punctuation in both formulas and `refersTo` strings, for example `='Sales Data'!$A$1`.

## Calculation failures and advanced features

- Check `#REF!`, `#NAME?`, and `#VALUE!` results at their source rather than replacing them with zero.
- Circular references require an intentional iterative-calculation configuration; do not hide them with repeated recalculation.
- Large dependency chains are expensive. Batch edits, then calculate once rather than after every cell.
- Custom functions and calculation options are version-sensitive. Confirm the installed Node API surface before using advanced calculation APIs.
- Aspose.Cells calculates formulas in memory. Rendering or saving does not make every external consumer refresh them; retain cached values only after successful calculation.
