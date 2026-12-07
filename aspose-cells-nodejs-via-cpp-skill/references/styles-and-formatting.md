# Styles and formatting

## Cell styles are copied

`getStyle()` returns a style copy. Mutate it and call `setStyle()`; otherwise the change does not stick.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const cell = workbook.worksheets.get(0).cells.get("A1");
cell.putValue("Total");

const style = cell.getStyle();
style.font.setIsBold(true);
style.font.color = cells.Color.DarkBlue;
style.custom = "#,##0.00";
cell.setStyle(style);
```

Built-in numeric formats can be selected with `style.number = formatId`. Use the `custom` property for an explicit Excel format such as `yyyy-mm-dd`, `0.00%`, or `#,##0.00`. A stored value and its display format are separate concerns.

## Reuse a style for ranges

Do not create an independent style for every cell in a large loop. Excel limits the number of unique cell formats. Create once and apply with a `StyleFlag` that identifies the attributes to copy.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
const style = workbook.createStyle();
style.font.setIsBold(true);
style.custom = "#,##0.00";
style.horizontalAlignment = cells.TextAlignmentType.Right;

const flags = new cells.StyleFlag();
flags.all = true;
sheet.cells.createRange("A1:C20").applyStyle(style, flags);
```

Use narrower flags instead of `all = true` when the operation must preserve existing borders, fills, or number formats.

## Borders and fills

Style components are mutable objects reached through properties. Configure them before writing the style back to a cell or applying it to a range. Colors are **named only** — `cells.Color.DarkBlue`, `cells.Color.Red`; this binding has no `Color.fromArgb` (that call exists on the Java binding).

## Conditional formatting

Conditional formatting belongs to a worksheet and applies to one or more `CellArea` instances.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
sheet.cells.get("A1").putValue(75);

const index = sheet.conditionalFormattings.add();
const conditions = sheet.conditionalFormattings.get(index);
const area = new cells.CellArea();
area.startRow = 0;
area.endRow = 19;
area.startColumn = 0;
area.endColumn = 0;
conditions.addArea(area);

const conditionIndex = conditions.addCondition(
  cells.FormatConditionType.CellValue,
  cells.OperatorType.GreaterThan,
  "50",
  ""
);
const condition = conditions.get(conditionIndex);
condition.style.font.setIsBold(true);
```

Verify operator-specific formula arguments against the installed API; operators that need one value must not be given a made-up second expression. Conditional formatting is evaluated by Excel/compatible consumers, and it does not replace explicit formula recalculation when another API reads cached formula results.
