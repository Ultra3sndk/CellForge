#!/usr/bin/env python3
"""Independent verification that CellForge wrote real pivot table parts.

openpyxl reads the workbook and checks that a pivot table is present with the
expected name and cache. Exits 0 on success, 1 otherwise.
"""

from __future__ import annotations

import sys
import zipfile
from xml.etree import ElementTree as ET

from openpyxl import load_workbook

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def main(path: str) -> int:
    workbook = load_workbook(path)
    sheet = workbook.active

    pivots = list(getattr(sheet, "_pivots", None) or [])
    if not pivots:
        # openpyxl versions differ; fall back to package inspection.
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
            check("pivotTable part present", True, any("pivotTable" in name for name in names))
            check(
                "pivotCacheDefinition present",
                True,
                any("pivotCacheDefinition" in name for name in names),
            )
            workbook_xml = archive.read("xl/workbook.xml")
            root = ET.fromstring(workbook_xml)
            caches = root.findall("m:pivotCaches/m:pivotCache", NS)
            check("workbook pivotCaches", True, len(caches) >= 1)
            sheet_xml = archive.read("xl/worksheets/sheet1.xml")
            sheet_root = ET.fromstring(sheet_xml)
            tables = sheet_root.findall("m:pivotTables/m:pivotTablePart", NS)
            check("sheet pivotTables", True, len(tables) >= 1)
            table_xml = next(name for name in names if "pivotTables/pivotTable" in name)
            table_root = ET.fromstring(archive.read(table_xml))
            name = table_root.get("name")
            check("pivot name", "SalesPivot", name)
    else:
        check("pivot count", 1, len(pivots))
        name = getattr(pivots[0], "name", None) or getattr(pivots[0], "cacheId", None)
        if getattr(pivots[0], "name", None) is not None:
            check("pivot name", "SalesPivot", pivots[0].name)

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: pivot table verified by openpyxl / package inspection")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_pivots.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
