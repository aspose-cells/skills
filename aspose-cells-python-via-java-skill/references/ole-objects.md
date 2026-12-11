# OLE objects

An OLE object embeds (or links) a document inside a worksheet. Excel shows a
preview icon that opens the embedded object in its native application.

## Embed a workbook

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, FileFormatType, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)

with open("embedded.xlsx", "rb") as fh:
    object_bytes = fh.read()
with open("icon.png", "rb") as fh:
    preview_bytes = fh.read()

# topRow, leftColumn, height, width, imageData
index = sheet.getOleObjects().add(2, 1, 60, 90, preview_bytes)
ole = sheet.getOleObjects().get(index)
ole.setProgID("Excel.Sheet.12")
ole.setFileFormatType(FileFormatType.XLSX)
ole.setObjectData(object_bytes)
ole.setLabel("Embedded workbook")
ole.setDisplayAsIcon(True)

workbook.save("ole.xlsx", SaveFormat.XLSX)
```

`OleObjectCollection.add(topRow, leftColumn, height, width, imageData)` returns an
index. `imageData` is the preview image (a Java `byte[]`; JPype converts Python
`bytes`). `setObjectData(bytes)` embeds the actual object payload. The `ProgID`
identifies the server application, for example `Excel.Sheet.12` for `.xlsx` and
`Word.Document.12` for `.docx`. Use a preview image with a sensible aspect ratio;
the cell anchors define placement, not the icon size.

## Link instead of embed

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, FileFormatType, SaveFormat

workbook = Workbook()
sheet = workbook.getWorksheets().get(0)
with open("icon.png", "rb") as fh:
    preview_bytes = fh.read()

index = sheet.getOleObjects().add(2, 1, 60, 90, preview_bytes, "C:/data/embedded.xlsx")
ole = sheet.getOleObjects().get(index)
ole.setProgID("Excel.Sheet.12")
ole.setFileFormatType(FileFormatType.XLSX)
ole.setLink(True)
ole.setObjectSourceFullName("C:/data/embedded.xlsx")
ole.setLabel("Linked workbook")

workbook.save("ole-linked.xlsx", SaveFormat.XLSX)
```

A linked object stores a path, not the payload. The link breaks if the file moves
or is unavailable. Do not assume the target host can reach a local path; prefer
embedding for portable deliverables.

## Update an existing OLE object

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook("ole.xlsx")
ole = workbook.getWorksheets().get(0).getOleObjects().get(0)
with open("replacement.xlsx", "rb") as fh:
    ole.setObjectData(fh.read())
ole.setLabel("Updated object")
workbook.save("ole-updated.xlsx")
```

`getOleObjects().get(index)` returns an `OleObject`. `setEmbeddedObject(...)` is an
alternative all-in-one overload; confirm its argument order in the installed stub.

## Operational warnings

- OLE embedding is not the same as inserting a picture or a hyperlink.
- Excel may block or warn about embedded objects depending on Trust Center policy.
- Not all output formats preserve OLE objects; save to `.xlsx` unless the target
  format is verified.
- Keep embedded payloads small; each object increases file size and scan surface.
- Treat embedded documents as untrusted input and scan them before distribution.
