#!/usr/bin/env python3
"""Independent verification that CellForge wrote real structured tables.

openpyxl reads the workbook and checks the table definitions it finds: name,
range, columns, totals row, style, and that every header cell holds the text of
its column (Excel repairs a file where they differ). Exits 0 on success, 1
otherwise.
"""

from __future__ import annotations

import sys
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def main(path: str) -> int:
    workbook = load_workbook(path)
    sheet = workbook["Data"]
    tables = sheet.tables

    check("table names", ["Totaux", "Ventes"], sorted(tables.keys()))
    ventes = tables["Ventes"]
    check("Ventes ref", "A1:B4", ventes.ref)
    check("Ventes columns", ["Region", "Sales"], [column.name for column in ventes.tableColumns])
    check("Ventes style", "TableStyleMedium2", ventes.tableStyleInfo.name)
    check("Ventes row stripes", True, bool(ventes.tableStyleInfo.showRowStripes))
    check("Ventes autofilter", "A1:B4", ventes.autoFilter.ref if ventes.autoFilter else None)
    check("Ventes totals", 0, ventes.totalsRowCount or 0)

    totaux = tables["Totaux"]
    check("Totaux ref", "D1:E5", totaux.ref)
    check("Totaux totals row", 1, totaux.totalsRowCount)
    check("Totaux autofilter excludes totals", "D1:E4", totaux.autoFilter.ref if totaux.autoFilter else None)
    check("Totaux first label", "Total", totaux.tableColumns[0].totalsRowLabel)
    check("Totaux last function", "sum", totaux.tableColumns[1].totalsRowFunction)
    check("Totaux style flags", True, bool(totaux.tableStyleInfo.showLastColumn))

    # Header cells carry the column names; the totals row carries its formula.
    for table in tables.values():
        min_col, min_row, max_col, _ = range_boundaries(table.ref)
        for offset, column in enumerate(table.tableColumns):
            cell = sheet.cell(row=min_row, column=min_col + offset)
            check(f"{table.name} header {offset}", column.name, cell.value)
    check("totals SUBTOTAL", "=SUBTOTAL(109,E2:E4)", sheet["E5"].value)
    check("totals label cell", "Total", sheet["D5"].value)

    # The table parts must be reachable: one worksheet-level count, no strays.
    check("sheet table count", 2, len(tables))

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: structured tables verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_tables.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
