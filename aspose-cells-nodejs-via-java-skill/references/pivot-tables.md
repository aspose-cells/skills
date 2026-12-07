# Pivot tables

## Create a pivot from worksheet data

```javascript
const cells = require("aspose.cells");

const workbook = new cells.Workbook();
const dataSheet = workbook.getWorksheets().get(0);
dataSheet.setName("Data");
const rows = [
  ["Region", "Amount"],
  ["North", 125],
  ["South", 99],
  ["North", 75]
];
for (let r = 0; r < rows.length; r += 1) {
  dataSheet.getCells().get(r, 0).putValue(rows[r][0]);
  dataSheet.getCells().get(r, 1).putValue(rows[r][1]);
}

const outputIndex = workbook.getWorksheets().add();
const output = workbook.getWorksheets().get(outputIndex);
output.setName("Summary");
const pivot = output.getPivotTables().add("Data!A1:B4", 2, 4);   // 0-based dest row, column
pivot.addFieldToArea(cells.PivotFieldType.ROW, 0);
pivot.addFieldToArea(cells.PivotFieldType.DATA, 1);
pivot.getPivotCache().refresh();
pivot.calculateData();
workbook.save("pivot.xlsx", cells.SaveFormat.XLSX);
```

`add(source, row, column)` takes 0-based destination indices and returns the **PivotTable** directly. `add(source, destCellName, tableName)` returns an **int** and is obsolete — it builds a legacy Excel 97-2003 pivot, so never emit it.

The source range must include headers. Use 0-based source-field indices in `addFieldToArea()` and quote source sheet names containing spaces.

## Fields, areas, and values

```javascript
pivot.addFieldToArea(cells.PivotFieldType.ROW, 0);        // 0-based source column index
pivot.addFieldToArea(cells.PivotFieldType.COLUMN, 1);
pivot.addFieldToArea(cells.PivotFieldType.DATA, 2);
const data = pivot.getDataFields().get(0);
data.setFunction(cells.ConsolidationFunction.SUM);
```

## Refresh existing pivots

Changing source cells does not automatically rebuild the pivot cache or output.

```javascript
const cells = require("aspose.cells");

const workbook = new cells.Workbook("pivot-input.xlsx");
const pivot = workbook.getWorksheets().get("Summary").getPivotTables().get(0);
pivot.getPivotCache().refresh();
pivot.calculateData();
workbook.save("pivot-output.xlsx", cells.SaveFormat.XLSX);
```

Refresh the cache before calculating data. If the source range itself grew, update the cache source as required by the installed API before refreshing; refresh alone does not infer new source bounds.

## Show values as

```javascript
const data = pivot.getDataFields().get(0);
data.showValuesAs(cells.PivotShowValuesAsType.PERCENTAGE_OF_TOTAL, 0, 0);
```

`PivotShowValuesAsType` has 15 members: `NORMAL`, `DIFFERENCE_FROM`, `PERCENTAGE_OF`, `PERCENTAGE_DIFFERENCE_FROM`, `RUNNING_TOTAL_IN`, `PERCENTAGE_OF_ROW`, `PERCENTAGE_OF_COLUMN`, `PERCENTAGE_OF_TOTAL`, `INDEX`, `PERCENTAGE_OF_PARENT_ROW_TOTAL`, `PERCENTAGE_OF_PARENT_COLUMN_TOTAL`, `PERCENTAGE_OF_PARENT_TOTAL`, `PERCENTAGE_OF_RUNNING_TOTAL_IN`, `RANK_SMALLEST_TO_LARGEST`, `RANK_LARGEST_TO_SMALLEST`.

The base-item argument is an **int**: `-1` = previous item, `-2` = next item, `>= 0` = that ordinal. The string literals `"(previous)"` / `"(next)"` are **silent no-ops**. `PivotShowValuesSetting` is **not** exported at the package root on this binding, but the getters are still callable on the object returned by `getShowValuesSetting()`.

## Top-N

```javascript
const field = pivot.getRowFields().get(0);
field.top10AutoShow(true, true, 10, 0);   // auto-show, keep the TOP, count, rank by field #0
const settings = field.getTop10AutoShowSettings();
```

Read back with `getIsAutoShow()`, `getIsTop()`, `getAutoShowCount()`, and `getRankBy()`. `isAscendShow` is inverted on this binding: `isAscendShow = false` means **keep the top**.

## Sort

```javascript
const field = pivot.getRowFields().get(0);
field.sortBy(cells.SortOrder.ASCENDING);              // by labels
field.sortBy(cells.SortOrder.ASCENDING, 0, "F4");     // by the value of data field #0
const setting = field.getSortSetting();
```

`getSortSetting()` is **all getters** here (`getSortType()`, `getSortBy()`, `getCell()`, `getLineTypeSortedBy()`, `getIsSortByLabels()`, `getIsSimpleSort()`), and the values print as **numbers**, not names. `isAutoSort` / `isAscendSort` / `autoSortField` are obsolete — never emit them.

## Manual sort

```javascript
const items = pivot.getRowFields().get(0).getPivotItems();   // a JS array of caption STRINGS
const item = pivot.getRowFields().get(0).getPivotItems().get(0);
item.move(-4);                 // move four positions up; clamped, never throws
item.setPosition(0);           // writing `item.position = 0` is a SILENT no-op
pivot.getRowFields().get(0).getPivotItems().swapItem(0, 4);
pivot.moveItem(cells.PivotFieldType.ROW, ["fruit", "cherry"], true, 0);
```

`getItems()` returns the **caption strings** as a JS array — `.toArray()` is a `TypeError`, use `.join(" ")`. `moveItem` takes the caption path outer → inner; `absolute = true` means "position 0" and any negative absolute value means "last"; an unknown caption, a wrong parent, a too-deep path, a field name instead of a caption, or empty nodes is a **silent no-op**.

## Expand and collapse

```javascript
const field = pivot.getRowFields().get(0);
field.showAllDetails();
field.hideAllDetails();
field.getPivotItems().get(0).setIsDetailHidden(true);   // read: .isDetailHidden
pivot.setShowDrill(true);
```

The item exposes the value as a **property** for reading and the setter as a **method** — the asymmetry is real on this binding.

## Grouping

```javascript
const opts = new cells.PivotFieldGroupOptions();
opts.setGroupTypes([cells.PivotGroupByType.YEARS, cells.PivotGroupByType.QUARTERS]);
pivot.getRowFields().get(0).group(opts);
```

`groupBy(...)` is obsolete — use `group(options)`. Discrete groups need the Java array bridge:

```javascript
const java = require("java");

const opts = new cells.PivotFieldGroupOptions();
const items = java.newArray("com.aspose.cells.DiscreteGroupItem", [
  new cells.DiscreteGroupItem("fruit", ["grape", "cherry"])   // names bind on this binding
]);
opts.setDiscreteGroupItems(items);
pivot.getRowFields().get(0).group(opts);
```

A plain JS `int[]` fails the `Integer[]` constructor and an `Int32Array` corrupts the array internally (it throws "Error running instance method" at `group()`); assigning the `discreteGroupItems` **property** is a silent no-op. Use `java.newArray(...)` + `setDiscreteGroupItems(...)`.

## Formatting only part of a pivot

```javascript
const area = new cells.PivotArea(pivot);
area.select(cells.PivotFieldType.ROW, 0, cells.PivotTableSelectionType.LABEL_ONLY);
pivot.format(area, style);
pivot.formatRow(4, style);
```

`CellArea` exposes **public PascalCase fields** (`StartRow`, `EndRow`, `StartColumn`, `EndColumn`) — no getters.

## Common failures

- Empty output: no fields were added, the cache was not refreshed, or `calculateData()` was omitted.
- Stale totals: source values changed without a cache refresh and recalculation.
- Wrong aggregation: inspect each data field's consolidation function instead of assuming every field defaults to sum.
- Missing new rows: expand the source range or use an appropriate source table before refreshing.
- Multiple pivots: determine whether caches are shared before changing a cache source or refresh policy.
