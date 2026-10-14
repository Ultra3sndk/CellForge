#!/usr/bin/env python3
"""Independent verification of the dynamic arrays CellForge writes.

openpyxl reads the workbook and checks that each spill anchor is an array formula
over its spill range, that the function names carry the prefixes Excel expects
(`_xlfn._xlws.SORT`, `_xlfn.UNIQUE`, ...), that the spilled cells hold their
values, and that the package declares the dynamic-array metadata. Exits 0 on
success, 1 otherwise.
"""

from __future__ import annotations

import re
import sys
import zipfile
from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def anchor(sheet, ref: str, expected_ref: str, expected_text: str) -> None:
    value = sheet[ref].value
    if not isinstance(value, ArrayFormula):
        FAILURES.append(f"{ref}: expected an array formula, got {value!r}")
        return
    check(f"{ref} spill range", expected_ref, value.ref)
    check(f"{ref} formula", expected_text, value.text)


def main(path: str) -> int:
    formulas = load_workbook(path)["Spill"]
    values = load_workbook(path, data_only=True)["Spill"]

    anchor(formulas, "H1", "H1:H6", "=_xlfn._xlws.SORT(B1:B6)")
    anchor(formulas, "J1", "J1:J4", "=_xlfn.UNIQUE(A1:A6)")
    anchor(formulas, "L1", "L1:M4", "=_xlfn._xlws.FILTER(A1:B6,B1:B6>2)")
    anchor(formulas, "O1", "O1:Q2", "=_xlfn.SEQUENCE(2,3)")
    anchor(formulas, "S1", "S1", '=_xlfn.XLOOKUP("fig",A1:A6,B1:B6)')

    check("H column", [1, 2, 3, 3, 5, 8], [values[f"H{row}"].value for row in range(1, 7)])
    check("J column", ["apple", "pear", "fig", "kiwi"], [values[f"J{row}"].value for row in range(1, 5)])
    check(
        "L:M block",
        [["apple", 3], ["apple", 3], ["fig", 8], ["kiwi", 5]],
        [[values[f"L{row}"].value, values[f"M{row}"].value] for row in range(1, 5)],
    )
    check("O:Q block", [[1, 2, 3], [4, 5, 6]], [[values[f"{col}{row}"].value for col in "OPQ"] for row in (1, 2)])
    check("S1 value", 8, values["S1"].value)

    # Plain formulas stay plain: LET and LAMBDA carry the name prefix, nothing else changes.
    check("T1", "=_xlfn.LET(_xlpm.x,2,_xlpm.x*3)", formulas["T1"].value)
    check("T1 value", 6, values["T1"].value)
    check("U1", "=SUM(B1:B6)", formulas["U1"].value)

    with zipfile.ZipFile(path) as archive:
        sheet_xml = archive.read("xl/worksheets/sheet1.xml").decode()
        metadata = archive.read("xl/metadata.xml").decode() if "xl/metadata.xml" in archive.namelist() else ""
    check("metadata names XLDAPR", True, "XLDAPR" in metadata)
    check("dynamic anchors marked", 5, len(re.findall(r'<c r="[A-Z]+1"[^>]* cm="1"', sheet_xml)))
    check("spilled cell is plain", True, re.search(r'<c r="H2"[^>]*><v>2</v></c>', sheet_xml) is not None)
    check("plain formula is not marked", False, re.search(r'<c r="U1"[^>]* cm="1"', sheet_xml) is not None)

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: spill ranges, prefixed names, spilled values and metadata verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_dynamic_arrays.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
