#!/usr/bin/env python3
"""Runtime smoke test for Aspose.Cells for Python via Java.

Requires a working JDK and the `asposecells` + `jpype` packages. It creates a
workbook, writes values and a formula, recalculates, saves XLSX, reopens it,
verifies the values, then exports PDF and PNG.

Set ASPOSE_CELLS_LICENSE to a license file to exercise the licensed path.

Exit codes:
  0  pass (or skipped because jpype/asposecells is unavailable)
  1  fail
"""

import os
import sys
import tempfile
import traceback
from pathlib import Path


def main():
    try:
        import jpype
        import asposecells
    except Exception as exc:  # noqa: BLE001
        print("SKIP: jpype/asposecells not available: %s" % exc)
        return 0

    started_here = False
    try:
        if not jpype.isJVMStarted():
            try:
                jpype.getDefaultJVMPath()
            except Exception as exc:  # noqa: BLE001
                print("SKIP: no usable JVM found: %s" % exc)
                return 0
            try:
                jpype.startJVM()
            except Exception as exc:  # noqa: BLE001
                print("SKIP: could not start the JVM: %s" % exc)
                return 0
            started_here = True

        from asposecells.api import (
            CellsHelper,
            ImageOrPrintOptions,
            ImageType,
            License,
            SaveFormat,
            SheetRender,
            Workbook,
        )

        license_path = os.environ.get("ASPOSE_CELLS_LICENSE")
        if license_path:
            if not Path(license_path).exists():
                raise RuntimeError("ASPOSE_CELLS_LICENSE does not exist: %s" % license_path)
            License().setLicense(license_path)

        print("Aspose.Cells version: %s" % CellsHelper.getVersion())

        with tempfile.TemporaryDirectory() as tmp:
            tmp = Path(tmp)
            xlsx = tmp / "smoke.xlsx"
            pdf = tmp / "smoke.pdf"
            png = tmp / "smoke.png"

            workbook = Workbook()
            print("licensed: %s" % workbook.isLicensed())
            sheet = workbook.getWorksheets().get(0)
            sheet.setName("Data")
            cells = sheet.getCells()
            cells.get("A1").putValue(10)
            cells.get("A2").putValue(20)
            cells.get("A3").setFormula("=SUM(A1:A2)")
            workbook.calculateFormula()

            total = cells.get("A3").getDoubleValue()
            if abs(total - 30) > 1e-9:
                raise AssertionError("formula result was %r, expected 30" % total)

            workbook.save(str(xlsx), SaveFormat.XLSX)
            if not xlsx.exists() or xlsx.stat().st_size == 0:
                raise AssertionError("XLSX file was not written")

            reopened = Workbook(str(xlsx))
            check = reopened.getWorksheets().get("Data").getCells().get("A3").getDoubleValue()
            if abs(check - 30) > 1e-9:
                raise AssertionError("reopened formula result was %r, expected 30" % check)

            reopened.save(str(pdf), SaveFormat.PDF)
            if not pdf.exists() or pdf.stat().st_size == 0:
                raise AssertionError("PDF file was not written")

            options = ImageOrPrintOptions()
            options.setImageType(ImageType.PNG)
            render = SheetRender(reopened.getWorksheets().get(0), options)
            if render.getPageCount() < 1:
                raise AssertionError("sheet render reported no pages")
            render.toImage(0, str(png))
            if not png.exists() or png.stat().st_size == 0:
                raise AssertionError("PNG file was not written")

            print("PASS: xlsx=%d bytes, pdf=%d bytes, png=%d bytes"
                  % (xlsx.stat().st_size, pdf.stat().st_size, png.stat().st_size))
            return 0
    except Exception:  # noqa: BLE001
        print("FAIL")
        traceback.print_exc()
        return 1
    finally:
        if started_here:
            try:
                jpype.shutdownJVM()
            except Exception:  # noqa: BLE001
                pass


if __name__ == "__main__":
    sys.exit(main())
