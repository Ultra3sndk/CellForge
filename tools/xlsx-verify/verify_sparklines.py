#!/usr/bin/env python3
"""Independent verification that CellForge writes valid x14:sparklineGroups & combo charts.

Loads the workbook with openpyxl (confirming archive integrity) and checks the XML
structure of x14:sparklineGroups and the dual-plot combo chart part. Exits 0 on success.
"""

from __future__ import annotations

import sys
import zipfile
from xml.etree import ElementTree as ET
from openpyxl import load_workbook

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def main(path: str) -> int:
    wb = load_workbook(path)
    check("sheet exists", True, "Dash" in wb.sheetnames)

    with zipfile.ZipFile(path) as zf:
        sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        root = ET.fromstring(sheet_xml)
        spk_groups = [el for el in root.iter() if el.tag.endswith("}sparklineGroup")]
        check("sparklineGroup count", 2, len(spk_groups))
        sqrefs = [el.text for el in root.iter() if el.tag.endswith("}sqref")]
        check("sparkline sqrefs", ["D2", "D3"], sqrefs)

        chart_parts = [n for n in zf.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml")]
        check("chart part count", 1, len(chart_parts))
        if chart_parts:
            croot = ET.fromstring(zf.read(chart_parts[0]))
            has_bar = any(el.tag.endswith("}barChart") for el in croot.iter())
            has_line = any(el.tag.endswith("}lineChart") for el in croot.iter())
            val_axes = [el for el in croot.iter() if el.tag.endswith("}valAx")]
            check("combo has barChart", True, has_bar)
            check("combo has lineChart", True, has_line)
            check("combo has 2 valAx", 2, len(val_axes))

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: sparklines and combo chart verified")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_sparklines.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
