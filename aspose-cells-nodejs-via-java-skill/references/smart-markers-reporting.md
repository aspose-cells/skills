# Smart markers reporting

Smart markers fill a workbook template through `WorkbookDesigner`. Markers use `&=` syntax and are stored as template cell text.

## Scalar marker

```javascript
const cells = require("aspose.cells");

const workbook = new cells.Workbook();
workbook.getWorksheets().get(0).getCells().get("A1").putValue("&=Customer");

const designer = new cells.WorkbookDesigner();
designer.setWorkbook(workbook);
designer.setDataSource("Customer", "Ada");
designer.process();
workbook.save("report.xlsx", cells.SaveFormat.XLSX);
```

The data-source name must match the marker exactly. Set all sources before calling `process()` and save the same workbook held by the designer.

## Repeating data

Markers such as `&=Orders.Product` require a compatible object/collection data source and a template laid out for repeated rows. In the Java product, common sources include JavaBeans and supported Java collections. Node via Java does not make a plain JavaScript object a JavaBean or a JavaScript array a Java array.

Before generating a repeating-report implementation:

1. Identify the exact `setDataSource()` / `setJsonDataSource()` overload exposed by the installed release.
2. Use the JSON data source (below) or perform explicit per-cell/template-row writes instead.
3. Test field/property resolution, empty collections, null values, and row insertion behavior.
4. Recalculate formulas after processing if formulas depend on inserted data.

Do not pass `JSON.parse()` output or a normal JavaScript array and assume designer reflection will work. The scalar example above must not be generalized into an unsupported collection example.

## The route that works on this binding

Plain JavaScript objects, arrays, and `JSON.parse()` output do **not** bind — the bridge cannot turn them into a JavaBean or a Java array. Use the **JSON** data source:

```javascript
designer.setJsonDataSource("Orders", '[{"Product":"Apple","Qty":3}]');
```

The JSON root must be the **row array directly** — `'[{"F":"v"}]'` — never `{"rows": [...]}`. The marker source segment (`Orders`) must match the name passed to `setJsonDataSource`.

The package exposes neither `ICellsDataTable` nor `CellsDataTableFactory`, so there is no custom row-iterator route on this binding.

## Header and footer markers

```javascript
designer.setEnableHeaderFooterMarkers(true);   // otherwise they stay literal
```

## Image markers need a data URI

`&=Source.Photo(Picture:FitToCell)` expects the field to hold a `data:image/png;base64,…` value. A bare base64 string embeds nothing.

## Troubleshooting

- Marker remains unchanged: source name/property mismatch, unsupported source shape, or `process()` was omitted.
- Rows overwrite each other: template marker layout and grouping are wrong for a repeating source.
- Formulas show old results: calculate after processing.
- Styles disappear: place the required style on the template row and verify the designer's processing options for the installed release.
- Extra blank rows: check marker cells, source emptiness, and template range boundaries before adding cleanup logic.
