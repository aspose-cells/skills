# OLE objects

OLE objects embed or link another document inside a worksheet. They are not pictures, even when the worksheet displays an icon or preview image.

## Inspect existing objects

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("embedded.xlsx");
const objects = workbook.worksheets.get(0).oleObjects;
for (let i = 0; i < objects.count; i += 1) {
  const object = objects.get(i);
  console.log(object.progId);
}
```

Check the object type/prog ID before accessing embedded content. Linked objects can depend on external paths, and an OLE preview does not prove that the embedded payload is present or usable.

## Adding or replacing embedded content

The C++ binding accepts native file paths and byte arrays; check the installed release for the exact `OleObjectCollection.add()` overload. The JavaScript `Buffer` type may bridge directly to the native byte type in this binding, but verify against the installed version before relying on that.

Before generating embedding code, verify all of the following:

- The exact `OleObjectCollection.add()` overload and its anchor, width, height, and preview-image arguments.
- Whether `Buffer` or a file path is the correct input type for embedded content and preview image.
- The correct prog ID or object type for the embedded document.
- Whether the output format and target consumer support the embedded object.

## Security and portability

Embedded files can contain macros, executable content, external links, or other active payloads. Treat OLE extraction as untrusted file handling: enforce size/type limits, use safe output names, and never execute the payload.

OLE rendering and activation vary across Excel, LibreOffice, web viewers, and non-Windows hosts. Test the final consumer. A converted PDF may contain only a static preview and cannot preserve interactive OLE behavior.
