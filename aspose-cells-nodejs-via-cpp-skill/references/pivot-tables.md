# Pivot tables

## Create a pivot from worksheet data

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const dataSheet = workbook.worksheets.get(0);
dataSheet.name = "Data";
const rows = [
  ["Region", "Amount"],
  ["North", 125],
  ["South", 99],
  ["North", 75]
];
for (let r = 0; r < rows.length; r += 1) {
  dataSheet.cells.get(r, 0).putValue(rows[r][0]);
  dataSheet.cells.get(r, 1).putValue(rows[r][1]);
}

const outputIndex = workbook.worksheets.add();
const output = workbook.worksheets.get(outputIndex);
output.name = "Summary";
const pivot = output.pivotTables.add("Data!A1:B4", 2, 1);   // row/col = 0-based dest upper-left
pivot.addFieldToArea(cells.PivotFieldType.Row, 0);
pivot.addFieldToArea(cells.PivotFieldType.Data, 1);
pivot.pivotCache.refresh();
pivot.calculateData();
workbook.save("pivot.xlsx", cells.SaveFormat.Xlsx);
```

`add(sourceData, row, col)` returns the **PivotTable** directly. The dest-cell-name family `add(source, "A3", name)` returns an **int** and is **deprecated** (legacy Excel 97-2003 layout) — never emit it.

Do not carry over the old int-index round-trip: `pivotTables.get(<PivotTable>)` **throws** `Invalid arguments`, and `pivotTables.get(0)` returns a *different* instance than the one `add` returned. `pivotTables.get("SalesPivot")` works when you need a pivot by name.

The source range must include headers. Use 0-based source-field indices in `addFieldToArea()` and quote source sheet names containing spaces. `PivotFieldCollection.add` accepts **no argument form** (numeric, string, and object arguments all throw `Invalid arguments`); the only working call is `pivot.addFieldToArea(PivotFieldType.X, index)`.

## Refresh existing pivots

Changing source cells does not automatically rebuild the pivot cache or output.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("pivot-input.xlsx");
const pivot = workbook.worksheets.get("Summary").pivotTables.get(0);
pivot.pivotCache.refresh();     // or pivot.getPivotCache().refresh()
pivot.calculateData();
workbook.save("pivot-output.xlsx", cells.SaveFormat.Xlsx);
```

`pivot.refreshData()` is **obsolete** — never emit it. `workbook.refreshAll()` and `worksheet.refreshPivotTables()` are the wider-scope alternatives. If the source range itself grew, update the cache source before refreshing; refresh alone does not infer new source bounds.

## Show values as

```javascript
const data = pivot.dataFields.get(0);
data.showValuesAs(cells.PivotShowValuesAsType.PercentageOfTotal, 0, 0);
```

Base-item sentinels are **int** literals: `-1` = previous item, `-2` = next item, `>= 0` = that ordinal. The binding does **not** export the sentinel constants, and the strings `"(previous)"` / `"(next)"` are **silent no-ops**.

Deprecated — never emit: `PivotFieldDataDisplayFormat`, `PivotShowValuesSetting.CalculationType`, `BaseItemPositionType`, `getCalculationType()` / `setCalculationType()`, `getBaseItemPositionType()` / `setBaseItemPositionType()`.

## Top-N

```javascript
const field = pivot.rowFields.get(0);
field.top10AutoShow(true, true, 10, 0);   // auto-show, keep the TOP, count, rank by field #0
const settings = field.getTop10AutoShowSettings();
```

`isTop = true` keeps the top (the old `isAscendShow = false` is its inverse). Never emit `IsAutoSort` / `IsAscendSort` / `AutoSortField`.

## Sort

```javascript
const field = pivot.rowFields.get(0);
field.sortBy(cells.SortOrder.Ascending);                 // by labels
field.sortBy(cells.SortOrder.Ascending, 0, "F4");        // by the value of data field #0
const setting = field.getSortSetting();
```

`getSortSetting()` is **mixed**: `getSortType()`, `getSortBy()`, `getCell()`, and `getLineTypeSortedBy()` are **methods**, while `isSortByLabels` and `isSimpleSort` are **properties only** (`getIsSortByLabels()` does not exist). Setting reads return **numbers** for enums and real booleans for the flags.

## Manual sort

```javascript
const item = pivot.rowFields.get(0).pivotItems.get(0);
item.move(-4);                 // move four positions up; clamped, never throws
item.setPosition(0);           // write via setPosition
pivot.rowFields.get(0).pivotItems.swapItem(0, 4);
pivot.moveItem(cells.PivotFieldType.Row, ["fruit", "cherry"], true, 0);
```

`absolute = true` means "position 0" and any negative absolute value means "last"; the item never leaves its parent node. An unknown caption, a wrong parent, a too-deep path, a field name instead of a caption, or null/empty nodes is a **silent no-op**.

Obsolete — never emit: `move(count, isSameParent)`, `positionInSameParentNode`, `index`, `changeItemsOrder`.

## Expand and collapse

```javascript
const field = pivot.rowFields.get(0);
field.showAllDetails();
field.hideAllDetails();
field.pivotItems.get(0).setIsDetailHidden(true);   // read: .isDetailHidden
pivot.showDrill = true;
```

`isDetailHidden` is a **property for reading** and `setIsDetailHidden(true)` is a **method for writing**. The Java `getIsDetailHidden()` spelling does **not** exist on this binding. Obsolete — never emit: `HideItemDetail`, `IsHiddenItemDetail`, `HideAllDetail(bool)`.

## Discrete grouping

```javascript
const options = new cells.PivotFieldGroupOptions();
options.setDiscreteGroupItems([
  new cells.DiscreteGroupItem("fruit", ["grape", "cherry"])
]);
pivot.rowFields.get(0).group(options);
```

**Plain JS arrays are accepted** on this binding (contrast the Java binding, which needs the `java.newArray` bridge). `groupBy(...)` is obsolete — use `group(options)`.

## The silent-no-op trap

A wrong member name on this binding **does not throw** — it creates a stray JavaScript property and the snippet still runs (`workbook.worksheets.get(0).cells.get("E1").totallyBogusProperty = 99` runs clean). No structural gate can catch that; only execution against the installed package does. Pivot operations are especially exposed: unknown captions, wrong parents, and empty node paths are silent no-ops rather than errors.

## Smart markers

This binding has **no `WorkbookDesigner` and no Smart Markers engine** at all — it inherits the C++ gap. Never emit `WorkbookDesigner`, `setDataSource()`, or `process()` here; build reports with ordinary cell writes. See [smart markers](smart-markers-reporting.md).

## Common failures

- Empty output: no fields were added, the cache was not refreshed, or `calculateData()` was omitted.
- Stale totals: source values changed without a cache refresh and recalculation.
- Wrong aggregation: inspect each data field's consolidation function instead of assuming every field defaults to sum.
- Missing new rows: expand the source range or use an appropriate source table before refreshing.
- Multiple pivots: determine whether caches are shared before changing a cache source or refresh policy.
