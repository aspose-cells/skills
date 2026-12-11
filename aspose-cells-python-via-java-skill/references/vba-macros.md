# VBA macros

Aspose.Cells **reads and writes VBA projects but never executes macros**. Editing
macros requires a macro-enabled template (`.xlsm`) that already contains a VBA
project. In this binding `Workbook` exposes `getVbaProject()`; start from a
template with an existing project rather than trying to construct one from scratch.

## Read existing modules

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook

workbook = Workbook("macro-template.xlsm")
project = workbook.getVbaProject()
if project is None:
    raise RuntimeError("Workbook has no VBA project; use an .xlsm template")

modules = project.getModules()
module = modules.get("Module1")          # returns a VbaModule directly
print(module.getName(), module.getType())
print(module.getCodes())
```

Look modules up by name with `get(name)`. Iterating by index requires a module
count; only use a count accessor that your installed stub actually exposes.

## Add or replace a module

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, VbaModuleType, SaveFormat

workbook = Workbook("macro-template.xlsm")
project = workbook.getVbaProject()
if project is None:
    raise RuntimeError("Workbook has no VBA project; use an .xlsm template")

index = project.getModules().add(VbaModuleType.PROCEDURAL, "ReportHelper")
module = project.getModules().get(index)
module.setCodes(
    'Sub ReportHelper()\n'
    '    MsgBox "Report generated"\n'
    'End Sub\n'
)

workbook.save("macro-enabled.xlsm", SaveFormat.XLSM)
```

`add(VbaModuleType.PROCEDURAL, name)` returns an index. Module names must be unique
and valid VBA identifiers (no spaces). A `CLASS` module is for class modules; the
`DESIGNER` type is for form designers.

## Preserve macros when saving

- Save with `SaveFormat.XLSM` (or another macro-enabled format). Saving to `.xlsx`
  **drops the VBA project**.
- Keep the source template in version control; do not regenerate it per request.
- If a downstream step re-saves with a non-macro format, macros are lost even if
  the VBA project was edited correctly.

## Protect and sign a VBA project

```python
import jpype
import asposecells

if not jpype.isJVMStarted():
    jpype.startJVM()

from asposecells.api import Workbook, SaveFormat

workbook = Workbook("macro-template.xlsm")
project = workbook.getVbaProject()

project.protect(False, "vba-password")      # isLockedForViewing, password
assert project.isProtected()
assert project.validatePassword("vba-password")

workbook.save("macro-protected.xlsm", SaveFormat.XLSM)
```

`protect(isLockedForViewing, password)` locks the VBA project. `isProtected()` and
`validatePassword(password)` let you confirm the state. Signing uses
`project.sign(digitalSignature)` with a `DigitalSignature` object; see
[digital signatures and document properties](digital-signatures-and-document-properties.md).

## Operational rules

- Verify macros in Excel/VBA after editing; Aspose.Cells does not run them.
- Macro execution and trust are controlled by the Excel client and OS policy, not
  by Aspose.Cells.
- Do not claim that a macro "ran" because `setCodes` succeeded — it only stored text.
- Treat VBA code as executable content: validate inputs and scan before distribution.
