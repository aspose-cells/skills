# Setup and licensing

## Install the correct binding

Install from PyPI or from the official release zip:

```bash
pip install aspose-cells==26.11.0
# or an offline release zip:
pip install "Aspose.Cells for Python via Java 26.11.zip"
# or an extracted folder:
# unzip "Aspose.Cells for Python via Java 26.11.zip" -d /tmp/acpj
# pip install /tmp/acpj
```

The distribution is named `aspose-cells` (older metadata `aspose_cells`) and is
imported as **`asposecells`**.
It declares `JPype1 >= 1.2.1` and ships the jars under `asposecells/lib/`. Do not
confuse it with the .NET-based Python package `aspose.cells` /
`aspose-cells-python`, which has snake_case methods and submodules.

## Start the JVM before importing the API

`import asposecells` adds the jars to the JPype classpath. Importing
`asposecells.api` executes `from com.aspose.cells import ...`, which requires a
running JVM.

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, CellsHelper, SaveFormat

print(CellsHelper.getVersion())
workbook = Workbook()
workbook.getWorksheets().get(0).getCells().get("A1").putValue("Hello")
workbook.save("hello.xlsx", SaveFormat.XLSX)
```

Call `jpype.startJVM()` at most once per process. A second call raises. If your
application has several entry points, guard it with `jpype.isJVMStarted()`.

## Apply a license once

Set the license before creating any `Workbook`, using an absolute path in services
and CLI tools so the result does not depend on the current working directory.

```python
import os
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import License, Workbook

license_path = os.path.abspath("licenses/Aspose.Cells.lic")
License().setLicense(license_path)

workbook = Workbook()
if not workbook.isLicensed():
    raise RuntimeError("Aspose.Cells is running in evaluation mode")
```

`License.setLicense` accepts a file path or a Java stream. Keep licensing in one
startup module and do **not** catch the error and continue silently: evaluation
output can contain watermarks, extra sheets, or other limitations.

A jar released after your subscription's support end date can run in evaluation
mode even when the license file itself is valid. If a watermark appears after an
upgrade, check the subscription/support end date and the package version, not just
the path.

For an intentional evaluation run, omit `setLicense()` and state that the output
is evaluation output. Never commit a license file or embed its key material in
generated code.

## Diagnose startup failures

- `ModuleNotFoundError: No module named 'asposecells'`: install the zip into the
  application environment, not this skill directory.
- `JVMNotFoundException` / `jpype.JVMNotFoundException`: no Java runtime is
  visible. Install a JDK/JRE, set `JAVA_HOME`, and confirm `java -version`.
- `Exception: JVM is already started`: guard `startJVM()` with
  `jpype.isJVMStarted()`, or move startup to a single module.
- `TypeError`/`ImportError` while importing `com.aspose.cells`: the JVM was not
  started before `from asposecells.api import ...`, or the jars in
  `asposecells/lib/` are missing/corrupted. Reinstall the official zip.
- 32-bit/64-bit mismatch: use a Python interpreter and a Java runtime of the same
  architecture. On Windows, a 32-bit Python cannot load a 64-bit JVM.
- `workbook.isLicensed()` is false: verify the path, that the file is an
  Aspose.Cells (not another Aspose product) license, and the release date.
