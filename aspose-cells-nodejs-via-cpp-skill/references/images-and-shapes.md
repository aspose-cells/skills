# Images and shapes

## Insert a picture

Picture coordinates are 0-based cell coordinates. Width and height are in pixels.

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
const index = sheet.pictures.add(1, 1, "logo.png");
const picture = sheet.pictures.get(index);
picture.width = 160;
picture.height = 80;
workbook.save("picture.xlsx", cells.SaveFormat.Xlsx);
```

Setting both dimensions can distort the image. Preserve the source aspect ratio when only one dimension should drive resizing. Choose placement behavior deliberately when rows/columns can move or resize; do not assume all consumers interpret anchor behavior identically.

For a service, resolve the source path explicitly and verify that the file exists before adding it. `Pictures.add(row, col, Buffer | Uint8Array | path)` are the working forms, so `fs.readFileSync` is fine; the native binding cannot consume a Node `fs.ReadStream`.

## Add a text box

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
const textBox = sheet.shapes.addTextBox(1, 0, 1, 0, 80, 220);
textBox.textBody.text = "Prepared by Aspose.Cells";
workbook.save("textbox.xlsx", cells.SaveFormat.Xlsx);
```

Shape arguments include row/column anchors, pixel offsets, height, and width. Consult the installed overload signature before switching to another `addShape` form.

## Comments

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const sheet = workbook.worksheets.get(0);
const index = sheet.comments.add("A1");
sheet.comments.get(index).note = "Reviewed value";
workbook.save("comments.xlsx", cells.SaveFormat.Xlsx);
```

Comments are worksheet objects, not cell values. Modern threaded comments and legacy notes are not interchangeable; verify support in the target version and output format.

## Rendering reminders

Fonts affect text-box measurement and image/PDF layout. Install the fonts used by shapes and charts on the production host. After modifying chart-backed shapes, follow the chart calculation guidance in [charts](charts.md).
