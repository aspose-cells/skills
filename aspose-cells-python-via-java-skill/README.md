# Aspose.Cells for Python via Java - Agent Skill

A self-verifying Agent Skill (following the [agentskills.io](https://agentskills.io/)
layout) for writing correct Python code with **Aspose.Cells for Python via Java**:
the `asposecells` package, a JPype bridge to the Java Aspose.Cells library. Use it
to create, read, edit, convert, or render spreadsheets (xlsx, xls, xlsm, xlsb,
csv, tsv, ods, html, pdf, images).

This is the **Java** binding. It is not Aspose.Cells for Python via .NET
(`aspose.cells` / `aspose-cells-python`), not the Node.js/C++/Java-native
bindings, and not GridJs/GridWeb.

## Repository layout

```
aspose-cells-python-via-java-skill/   <- skill root (registered with the agent)
├── SKILL.md                          <- entry point; read first
├── README.md                         <- this file
├── references/                       <- one file per task / feature area
│   ├── setup-and-licensing.md
│   ├── cross-platform-deployment.md
│   ├── cell-values-and-data.md
│   ├── styles-and-formatting.md
│   ├── formulas-and-calculation.md
│   ├── worksheets-rows-columns.md
│   ├── images-and-shapes.md
│   ├── charts.md
│   ├── pivot-tables.md
│   ├── conversion-and-rendering.md
│   ├── performance-and-large-files.md
│   ├── smart-markers-reporting.md
│   ├── vba-macros.md
│   ├── digital-signatures-and-document-properties.md
│   ├── slicers-and-sparklines.md
│   └── ole-objects.md
├── scripts/
│   ├── verify.py                     <- static checks (+ optional --runtime)
│   └── smoke_test.py                 <- real JVM round-trip smoke test
└── assets/
    ├── sample-data.csv               <- example data for import/smart markers
    └── sample-data.json              <- example JSON for smart markers
```

## Install the product

From a machine with **Python 3.8-3.13** and a **Java runtime/JDK**:

```bash
pip install aspose-cells==26.11.0
# or install an offline release zip:
pip install "Aspose.Cells for Python via Java 26.11.zip"
```

The PyPI distribution name is `aspose-cells`; the import name is `asposecells`.
Do not install `aspose-cells-python`, which is the .NET-based binding
(`import aspose.cells`).

Or unzip and install the folder:

```bash
unzip "Aspose.Cells for Python via Java 26.11.zip" -d /tmp/acpj
pip install /tmp/acpj
```

`setup.py` declares the dependency `JPype1 >= 1.2.1`. The package ships the jars
in `asposecells/lib/` and registers them on the JPype classpath at import time.

Requirements and notes:

- Java must be discoverable (`java` on `PATH`, or `JAVA_HOME` set).
- 64-bit Python and 64-bit Java must match.
- Prefer a JDK/JRE 8+ that JPype supports. Verify with
  `python -c "import jpype; jpype.startJVM(); print(jpype.getDefaultJVMPath())"`.
- On headless Linux, install font packages for PDF/image rendering.

## Minimal smoke test

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import CellsHelper

print(CellsHelper.getVersion())
```

Or run the provided round-trip:

```bash
python scripts/smoke_test.py
# licensed:
ASPOSE_CELLS_LICENSE=/path/Aspose.Cells.lic python scripts/smoke_test.py
```

## How an agent uses this skill

1. **Load the skill.** The consuming agent reads `SKILL.md` first; its
   frontmatter `name`/`description` decide when the skill triggers (any
   `asposecells` / `jpype.startJVM` / Python-via-Java spreadsheet task).
2. **Check the version.** `SKILL.md` -> `## Version assumptions` pins 26.11.0. If
   another release is installed, re-run `scripts/verify.py` before trusting a
   version-sensitive overload.
3. **Route to a reference.** When a task maps to a golden rule or a routing-table
   row, read that `references/*.md` file before writing code.
4. **Answer from the cheat sheet** for quick lookups.
5. **Never invent API.** If a symbol is not in the docs, inspect the installed
   `asposecells/api.pyi` or the official reference
   (https://reference.aspose.com/cells/python-java/asposecells.api/), then fix
   the reference file and re-run the verifier.

## Verifying the docs

```bash
# Static: frontmatter, local links, Python-block syntax, and API symbols
# checked against the installed asposecells/api.pyi. No JVM required.
python scripts/verify.py

# Static + a real JVM round-trip (requires asposecells + Java).
python scripts/verify.py --runtime
```

The static run prints counts and exits non-zero on any error (use `--strict` to
make warnings fail too). It checks:

- `SKILL.md` frontmatter has a `name` matching the folder and a `description`.
- Every `references/...`, `assets/...`, and `scripts/...` link resolves.
- Every fenced ```python block compiles.
- Every `from asposecells.api import ...` name exists in the installed stub, and
  method/attribute chains whose receiver type can be inferred are checked against
  the stub. Unresolvable receivers are skipped (low false positives).

The runtime run creates a workbook, writes values and a formula, calculates,
saves and reopens it, verifies the cached result, renders a PDF/PNG in the OS
temp directory, and reports whether it ran licensed or in evaluation mode.

## Adding or editing a reference

1. Pick a task/feature area and add or edit the matching file under `references/`.
2. Link it from `SKILL.md`: add a golden rule when it prevents a real bug, a row
   in the routing table, and one or two cheat-sheet rows.
3. Re-run `python scripts/verify.py`. It must exit 0 before the change is done.

Do not add a file unless it removes real ambiguity for an AI assistant. Prefer
editing an existing reference to adding a new one. Keep every Python snippet
self-contained enough to copy, including the JPype/JVM bootstrap when it imports
API classes.
