#!/usr/bin/env python3
"""Independent verification of the styles CellForge writes.

openpyxl reads the workbook and checks the gradient fill, the theme colours (font,
fill, border), the double underline and the superscript / subscript on the cells
the test wrote (A1:A8). Exits 0 on success, 1 otherwise.
"""

from __future__ import annotations

import sys
from openpyxl import load_workbook

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def main(path: str) -> int:
    sheet = load_workbook(path).active

    gradient = sheet["A1"].fill
    check("A1 fill type", "linear", gradient.type if hasattr(gradient, "type") else gradient.fill_type)
    check("A1 gradient degree", 90.0, gradient.degree)
    check("A1 stop count", 2, len(gradient.stop))
    check("A1 stop 0", "FFFF0000", gradient.stop[0].color.rgb)
    check("A1 stop 1 theme", 4, gradient.stop[1].color.theme)

    font_color = sheet["A2"].font.color
    check("A2 font theme", 4, font_color.theme)
    check("A2 font tint", True, abs((font_color.tint or 0) - 0.4) < 0.001)

    fill = sheet["A3"].fill
    check("A3 fill pattern", "solid", fill.fill_type)
    check("A3 fill theme", 5, fill.fgColor.theme)
    check("A3 fill tint", True, abs((fill.fgColor.tint or 0) + 0.25) < 0.001)

    border_color = sheet["A4"].border.top.color
    check("A4 border style", "thin", sheet["A4"].border.top.style)
    check("A4 border theme", 7, border_color.theme)

    check("A5 underline", "double", sheet["A5"].font.underline)
    check("A6 underline", "doubleAccounting", sheet["A6"].font.underline)
    check("A7 vertAlign", "superscript", sheet["A7"].font.vertAlign)
    check("A8 vertAlign", "subscript", sheet["A8"].font.vertAlign)

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: gradient, theme colours, underline and vertAlign verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_styles.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
