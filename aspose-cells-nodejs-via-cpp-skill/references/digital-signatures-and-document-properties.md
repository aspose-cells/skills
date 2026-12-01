# Digital signatures and document properties

## Inspect existing signatures

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook("signed.xlsx");
// DigitalSignatureCollection is iterable; it has no getCount()/get(index).
for (const signature of workbook.getDigitalSignature()) {
  // isValid is a read-only boolean property, not a method.
  console.log(signature.isValid);
}
```

A signature covers the signed bytes or signed project state. Any later workbook edit or re-save can invalidate it. Verify the final artifact, not an earlier in-memory version.

## Sign last

The signing sequence is:

1. Load or create the workbook and finish every edit.
2. Recalculate formulas and refresh required chart/pivot data.
3. Load the certificate. The C++ binding accepts file paths or native byte arrays; check the installed release for the exact constructor.
4. Add the signature to a `DigitalSignatureCollection`, then add it to the workbook with the documented API.
5. Save immediately to the final macro-enabled or non-macro format as appropriate.
6. Reopen that final file and verify its signatures.

For VBA signing, use the workbook VBA project's documented `sign(digitalSignature)` operation after all module changes. Workbook signatures and VBA-project signatures protect different content; adding one does not replace the other.

Never hard-code certificate private keys or passwords. Load secrets from the deployment secret store and keep unsigned intermediates separate from the final signed artifact.

## Built-in properties

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
const properties = workbook.builtInDocumentProperties;
properties.author = "Reporting Service";
properties.title = "Monthly Sales";
workbook.save("properties.xlsx", cells.SaveFormat.Xlsx);
```

## Custom properties

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
workbook.customDocumentProperties.add("Department", "Finance");
workbook.save("custom-properties.xlsx", cells.SaveFormat.Xlsx);
```

Document properties are metadata edits, so add them before digital signing. Check the existing custom-property collection before adding duplicates during repeated processing.
