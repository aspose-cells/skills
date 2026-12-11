# Cross-platform deployment

Aspose.Cells for Python via Java depends on both Python and Java. Test the exact
production OS, CPU architecture, Python version, Java version, and `asposecells`
release together.

## Java runtime and architecture

The JVM must match the Python interpreter architecture. A 32-bit Python cannot
load a 64-bit JVM and vice versa.

```bash
# Linux/macOS
export JAVA_HOME=/usr/lib/jvm/temurin-17-jdk-amd64
export PATH="$JAVA_HOME/bin:$PATH"
java -version

# Verify JPype can find the JVM
python -c "import jpype; jpype.startJVM(); print(jpype.getDefaultJVMPath())"
```

On Windows, set `JAVA_HOME` to the JDK folder (for example
`C:\Program Files\Java\jdk-21`) and prepend `%JAVA_HOME%\bin` to `PATH`.

If JPype cannot auto-detect the JVM, pass its path explicitly:

```python
import jpype
jpype.startJVM(jpype.getDefaultJVMPath())
# or:
# jpype.startJVM(r"C:\Program Files\Java\jdk-21\bin\server\jvm.dll")
```

## Linux and Docker

Install a JRE/JDK plus font support in the **final** runtime image, not only in a
build stage. On Debian/Ubuntu a practical baseline is:

```bash
apt-get update && apt-get install -y \
  openjdk-17-jre-headless fontconfig fonts-dejavu-core
```

Add the fonts your workbooks actually use. Missing fonts cause silent
substitution, changed text widths, clipped cells, and different PDF/image page
counts. Small images that use CJK or symbol fonts need those fonts installed too.

For headless servers, set the JVM headless flag before starting Python:

```bash
export JAVA_TOOL_OPTIONS=-Djava.awt.headless=true
```

Do not copy arbitrary `jvm.dll`, `libjvm.so`, or jar files between machines. Use a
supported JDK package and the jars that ship inside `asposecells/lib/`.

## Fonts and layout

Spreadsheet text measurement, charts, PDF output, and image output all use host
fonts. Control substitution deliberately:

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import FontConfigs, Workbook, PdfSaveOptions

FontConfigs.setDefaultFontName("DejaVu Sans")
FontConfigs.setFontFolder("/usr/share/fonts/truetype/dejavu", True)

workbook = Workbook("input.xlsx")
workbook.save("output.pdf", PdfSaveOptions())
```

`ImageOrPrintOptions.setDefaultFont(...)` is the image-rendering equivalent.
Font-related methods are version-sensitive; confirm them in the installed
`asposecells/api.pyi` if an attribute is rejected.

## Verify rendering, not just workbook creation

Creating and saving an `.xlsx` does not prove PDF/PNG rendering works. Include a
small conversion in the deployment smoke test:

```bash
python scripts/smoke_test.py
```

## Server use

- One `Workbook` per request/thread. The object model is mutable and not
  thread-safe; never share sheets, cells, styles, or renderers across requests.
- Run heavy jobs in isolated worker processes so a JVM crash cannot take down the
  whole service.
- Enforce file-size limits, operation timeouts, and memory limits for untrusted
  input.
- Use job-specific output paths and clean up temporary files in `finally` blocks.
- A JVM cannot be restarted cleanly inside the same process. If the bridge or JVM
  becomes unusable, recycle the worker process.
