# Images, shapes, hyperlinks, and comments

## Insert a picture

`PictureCollection.add()` returns an index; retrieve the `Picture` from the
collection. Coordinates are 0-based cell coordinates. The scale overload uses integer
percentages (for example `50` for 50%) and avoids depending on inherited `Shape`
sizing methods.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
sheet.getCells().get("A1").putValue("Logo:")

# topRow, leftColumn, fileName, widthScale, heightScale (percent, 50 = 50%)
index = sheet.getPictures().add(0, 1, "logo.png", 50, 50)
picture = sheet.getPictures().get(index)
picture.setSourceFullName("logo.png")

workbook.save("picture.xlsx", SaveFormat.XLSX)
```

For byte data, use the `stream` overload and a Java-compatible input stream; do
not assume a Python `bytes` or file object is accepted by every overload. Verify
the exact overload in the installed stub. Setting both width and height on a
shape can distort the image; preserve the aspect ratio when only one dimension
should drive resizing.

## Add a text shape

`ShapeCollection.addAutoShape(...)` returns a `Shape`; `addTextBox(...)` returns a
`TextBox`. A `Shape` exposes `setText`, `getFont`, `setWidth`, and `setHeight`;
width/height units differ from the pixel arguments of `addAutoShape`, so set one
or the other deliberately.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, AutoShapeType, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
shape = sheet.getShapes().addAutoShape(
    AutoShapeType.RECTANGLE,
    4, 0, 1, 0,      # topRow, top, leftColumn, left
    60, 220,         # height, width (pixels)
)
shape.setText("Prepared by Aspose.Cells")
shape.getFont().setBold(True)

workbook.save("shape.xlsx", SaveFormat.XLSX)
```

Shape anchors are 0-based. Shape argument order is version-specific; confirm the
overload you use in the installed stub. Install the fonts used by shapes on the
production host because text measurement affects layout.

## Hyperlinks

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
sheet.getCells().get("A1").putValue("Visit Aspose")

index = sheet.getHyperlinks().add("A1", 1, 1, "https://www.aspose.com/")
link = sheet.getHyperlinks().get(index)
link.setTextToDisplay("Aspose")
link.setScreenTip("Open the Aspose website")

workbook.save("link.xlsx", SaveFormat.XLSX)
```

The `add(cellName, totalRows, totalColumns, address)` overload targets a cell
area. Other overloads accept explicit row/column bounds and display text. A
hyperlink is a worksheet object, not a cell value.

## Comments

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
sheet.getCells().get("A1").putValue(42)

index = sheet.getComments().add("A1")
comment = sheet.getComments().get(index)
comment.setNote("Reviewed value")
comment.setAuthor("QA")
comment.setVisible(True)

workbook.save("comments.xlsx", SaveFormat.XLSX)
```

Comments are worksheet objects, not cell values. Modern threaded comments
(`addThreadedComment`) and legacy notes are not interchangeable; verify support in
the target version and output format.

## Rendering reminders

Fonts affect text-box measurement and image/PDF layout. Install the fonts used by
shapes and charts on the production host. After modifying chart-backed shapes,
follow the chart calculation guidance in [charts](charts.md).
