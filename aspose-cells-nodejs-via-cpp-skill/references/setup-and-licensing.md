# Setup and licensing

## Install the correct binding

```bash
npm install aspose.cells.node
```

Use CommonJS and the property-first API:

```javascript
const cells = require("aspose.cells.node");

const workbook = new cells.Workbook();
workbook.worksheets.get(0).cells.get("A1").putValue("Hello");
workbook.save("hello.xlsx", cells.SaveFormat.Xlsx);
```

Do not substitute `aspose.cells` (Java binding); that is a different package and requires a JDK. The C++ binding is a native Node addon — no JDK is required.

Keep `const cells = require("aspose.cells.node")` **contiguously at the top level**. A `const` inserted mid-block is block-scoped, and later top-level uses then throw `ReferenceError`.

## Native addon compatibility

The package provides prebuilt binaries for the supported platforms/architectures. Installation can fail when npm cannot download the correct binary for the host. Common symptoms and fixes:

- Wrong architecture: install on the target platform directly, or cross-compile with the official build instructions.
- Old Node.js: check the package's `engines.node` field; the C++ binding targets specific Node ABI ranges.
- Unsupported platform: some Linux distributions and macOS versions may not have prebuilt binaries. Follow the README build instructions, or host the addon and `prebuild-install` configuration from your own package registry.

Do not copy `.node` files between machines without rebuilding for the target OS and architecture.

## Apply a license once

Set the license before creating any `Workbook`. Use an absolute path in services and CLI tools so the result does not depend on the process working directory.

```javascript
const path = require("node:path");
const cells = require("aspose.cells.node");

const license = new cells.License();
license.setLicense(path.resolve("licenses/Aspose.Cells.lic"));

const workbook = new cells.Workbook();
if (!workbook.isLicensed()) {
  throw new Error("Aspose.Cells is running in evaluation mode");
}
```

The license file name is part of the identity check. If you rename the file, pass the exact new name to `setLicense()`. Keep license initialization in one startup module and fail clearly rather than silently continuing with evaluation output (watermarks, extra evaluation sheets, or other limitations).

For an intentional evaluation run, omit `setLicense()` and state that the output is evaluation output. Never copy a license into source control or embed its contents in generated code.

## Diagnose startup failures

- `Cannot find module 'aspose.cells.node'`: install in the application project, not this skill directory.
- `.node` load errors: verify Node ABI match, OS, architecture, and that the binary file is not corrupted or quarantined by antivirus.
- `isLicensed()` is false: check the path, license file name, license product, expiration/subscription coverage, and package version.
- `require("aspose.cells")`: wrong binding; replace with `require("aspose.cells.node")`.
