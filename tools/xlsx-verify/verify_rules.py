#!/usr/bin/env python3
"""Independent verification that CellForge wrote real ECMA-376 conditionalFormatting & dataValidations.

openpyxl reads the workbook and verifies conditional formatting rules (cellIs + dataBar + colorScale)
and data validation rules (dropdown list + whole number range). Exits 0 on success, 1 otherwise.
"""

from __future__ import annotations

import sys
from openpyxl import load_workbook

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def main(path: str) -> int:
    wb = load_workbook(path)
    ws = wb["Rules"]

    # Conditional formatting rules
    cf_rules = []
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            cf_rules.append((str(cf.sqref), rule.type, rule.operator, rule.dxf))

    check("cf rule count", 3, len(cf_rules))
    types = [entry[1] for entry in cf_rules]
    check("cf types", ["cellIs", "dataBar", "colorScale"], types)
    if len(cf_rules) >= 1:
        check("cf[0] sqref", "B2:B10", cf_rules[0][0])
        check("cf[0] operator", "greaterThan", cf_rules[0][2])
        dxf = cf_rules[0][3]
        check("cf[0] has dxf", True, dxf is not None)
        if dxf is not None and dxf.font is not None:
            check("cf[0] bold", True, bool(dxf.font.bold))

    # Data validation rules
    dvs = list(ws.data_validations.dataValidation)
    check("dv count", 2, len(dvs))
    if len(dvs) >= 2:
        check("dv[0] type", "list", dvs[0].type)
        check("dv[0] sqref", "A2:A10", str(dvs[0].sqref))
        check("dv[0] formula1", '"Oui,Non"', dvs[0].formula1)
        # In openpyxl/ECMA-376, showDropDown=False/None means SHOW dropdown
        check("dv[0] dropdown visible", True, dvs[0].showDropDown in (None, False))
        check("dv[1] type", "whole", dvs[1].type)
        check("dv[1] operator", "between", dvs[1].operator)
        check("dv[1] formula1", "1", dvs[1].formula1)
        check("dv[1] formula2", "100", dvs[1].formula2)

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: conditional formatting and data validations verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_rules.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
