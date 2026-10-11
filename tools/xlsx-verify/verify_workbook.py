#!/usr/bin/env python3
"""Independent verification of a workbook CellForge wrote.

`xlsx-format`, the library the writer uses for the parts it can carry, is a
SheetJS derivative; the unit tests therefore prove that a reader and a writer of
the same lineage agree. This script reads the file with `openpyxl`, an unrelated
implementation, so a cell that survives the round trip inside the project has to
survive it in a program that shares none of its code.

Usage:
    python3 verify_workbook.py <workbook.xlsx>

Exits 0 when every expectation holds, 1 otherwise, and prints one line per
expectation so a failure names the property rather than the file.
"""

from __future__ import annotations

import hashlib
import sys
import xml.etree.ElementTree as ElementTree
import zipfile

from openpyxl import load_workbook

# Namespaces the package uses, so the independent reader can walk the XML
# without depending on any string this project produced.
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
OFFICE_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PACKAGE_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"

# (cell, description, expected, actual) checks are collected as closures so the
# script can report every failure instead of stopping at the first one.
FAILURES: list[str] = []
CHECKS = 0


def check(cell: str, label: str, expected: object, actual: object) -> None:
    """Records one expectation.

    Args:
        cell: A1 reference the expectation is about.
        label: Property being checked, for the failure message.
        expected: Value the file should hold.
        actual: Value the independent reader found.
    """
    global CHECKS
    CHECKS += 1
    if normalize(actual) != normalize(expected):
        FAILURES.append(f"{cell} {label}: expected {expected!r}, read {actual!r}")


def normalize(value: object) -> object:
    """Folds the two readers' spelling of the same value.

    Args:
        value: Value read from the file.

    Returns:
        A comparable form: colours lose their leading alpha byte and their case,
        booleans become booleans, and absent stays absent.
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        text = value.strip().lower()
        if len(text) == 8 and all(character in "0123456789abcdef" for character in text):
            return text[2:]
        return text
    return value


def color_of(color: object) -> object:
    """Reads the RGB value of a colour that may be absent.

    Args:
        color: Colour object, or None when the file states none.

    Returns:
        The RGB value, or None.
    """
    return getattr(color, "rgb", None)


def verify_package(path: str) -> None:
    """Verifies that a copied part is reachable and unchanged.

    This walks the package with the standard library rather than with the code
    under test: it reads the sheet, follows the relationship the sheet names, and
    compares the part it lands on. A part copied into the archive but not
    referenced would pass a "is it there" check and fail this one.

    Args:
        path: File to read.
    """
    with zipfile.ZipFile(path) as package:
        sheet = ElementTree.fromstring(package.read("xl/worksheets/sheet1.xml"))
        drawing = sheet.find(f"{MAIN}drawing")
        check("worksheet", "drawing element", True, drawing is not None)
        if drawing is None:
            return

        drawing_id = drawing.get(f"{OFFICE_REL}id")
        relationships = ElementTree.fromstring(package.read("xl/worksheets/_rels/sheet1.xml.rels"))
        target = None
        for relationship in relationships.findall(f"{PACKAGE_REL}Relationship"):
            if relationship.get("Id") == drawing_id:
                target = relationship.get("Target")
        check("worksheet", "drawing relationship", "../drawings/drawing1.xml", target)

        drawing_part = package.read("xl/drawings/drawing1.xml")
        check("drawing", "bytes", True, b"<xdr:wsDr" in drawing_part)

        image = package.read("xl/media/image1.png")
        check("image", "sha256", IMAGE_SHA256, hashlib.sha256(image).hexdigest())

        content_types = package.read("[Content_Types].xml").decode("utf-8")
        check("package", "drawing content type", True, "/xl/drawings/drawing1.xml" in content_types)
        check("package", "image content type", True, "/xl/media/image1.png" in content_types)


#: SHA-256 of the image the fixture states, so the bytes themselves are checked.
IMAGE_SHA256 = hashlib.sha256(bytes([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0xFF, 0x10, 0x7F])).hexdigest()


def main(path: str) -> int:
    """Verifies one workbook.

    Args:
        path: File to read.

    Returns:
        The process exit code.
    """
    workbook = load_workbook(path)
    sheet = workbook["Styles"]

    # The formula cache is stale by construction, so the file has to ask its
    # reader to recompute; a workbook that trusts the cache shows old results.
    check(
        "workbook",
        "fullCalcOnLoad",
        True,
        workbook.calculation.fullCalcOnLoad if workbook.calculation is not None else None,
    )

    # A1: four line styles the writer's library refuses outside thin and medium.
    check("A1", "border.top.style", "dashed", sheet["A1"].border.top.style)
    check("A1", "border.top.color", "ff0000", color_of(sheet["A1"].border.top.color))
    check("A1", "border.right.style", "dotted", sheet["A1"].border.right.style)
    check("A1", "border.bottom.style", "double", sheet["A1"].border.bottom.style)
    check("A1", "border.bottom.color", "0000ff", color_of(sheet["A1"].border.bottom.color))
    check("A1", "border.left.style", "thick", sheet["A1"].border.left.style)

    # B1: a diagonal edge, which that library never writes at all.
    check("B1", "border.diagonal.style", "thin", sheet["B1"].border.diagonal.style)
    check("B1", "border.diagonalUp", True, sheet["B1"].border.diagonalUp)
    check("B1", "border.diagonalDown", True, sheet["B1"].border.diagonalDown)

    # C1: a pattern fill with both of its colours.
    check("C1", "fill.patternType", "darkGray", sheet["C1"].fill.patternType)
    check("C1", "fill.fgColor", "808080", color_of(sheet["C1"].fill.fgColor))
    check("C1", "fill.bgColor", "ffffff", color_of(sheet["C1"].fill.bgColor))

    # D1: the alignment attributes that library drops one by one.
    check("D1", "alignment.horizontal", "justify", sheet["D1"].alignment.horizontal)
    check("D1", "alignment.vertical", "distributed", sheet["D1"].alignment.vertical)
    check("D1", "alignment.textRotation", 45, sheet["D1"].alignment.textRotation)
    check("D1", "alignment.indent", 2, sheet["D1"].alignment.indent)
    check("D1", "alignment.shrinkToFit", True, sheet["D1"].alignment.shrinkToFit)
    check("D1", "alignment.readingOrder", 2, sheet["D1"].alignment.readingOrder)

    # E1: all four axes on one cell, which is where two patches could disagree.
    check("E1", "font.bold", True, sheet["E1"].font.bold)
    check("E1", "font.italic", True, sheet["E1"].font.italic)
    check("E1", "fill.patternType", "darkGray", sheet["E1"].fill.patternType)
    check("E1", "border.top.style", "dashed", sheet["E1"].border.top.style)
    check("E1", "border.diagonalDown", True, sheet["E1"].border.diagonalDown)
    check("E1", "alignment.horizontal", "justify", sheet["E1"].alignment.horizontal)
    check("E1", "alignment.textRotation", 30, sheet["E1"].alignment.textRotation)

    # F1: what the writer's library carries on its own must keep working.
    check("F1", "font.name", "arial", sheet["F1"].font.name)
    check("F1", "font.size", 12, sheet["F1"].font.size)
    check("F1", "fill.fgColor", "ffff00", color_of(sheet["F1"].fill.fgColor))
    check("F1", "border.top.style", "thin", sheet["F1"].border.top.style)
    check("F1", "border.left.style", "medium", sheet["F1"].border.left.style)
    check("F1", "alignment.horizontal", "center", sheet["F1"].alignment.horizontal)
    check("F1", "alignment.vertical", "center", sheet["F1"].alignment.vertical)
    check("F1", "alignment.wrapText", True, sheet["F1"].alignment.wrapText)

    # G1: the value is empty, so only a style the library cannot express keeps
    # the cell in the file at all.
    check("G1", "value", None, sheet["G1"].value)
    check("G1", "fill.patternType", "darkGray", sheet["G1"].fill.patternType)
    check("G1", "fill.bgColor", "ffffff", color_of(sheet["G1"].fill.bgColor))

    # Grouping: the writer's library has no notion of an outline level at all,
    # so every one of these comes from the home-made OOXML layer.
    check("row 3", "outlineLevel", 1, sheet.row_dimensions[3].outlineLevel)
    check("row 4", "outlineLevel", 1, sheet.row_dimensions[4].outlineLevel)
    # Row 7 holds no cell: only insertion can carry its group.
    check("row 7", "outlineLevel", 1, sheet.row_dimensions[7].outlineLevel)
    check("row 8", "outlineLevel", 2, sheet.row_dimensions[8].outlineLevel)
    check("column B", "outlineLevel", 1, sheet.column_dimensions["B"].outlineLevel)
    check("column B", "width", 12, sheet.column_dimensions["B"].width)
    check("worksheet", "outlineLevelRow", 2, sheet.sheet_format.outlineLevelRow)
    check("worksheet", "outlineLevelCol", 1, sheet.sheet_format.outlineLevelCol)

    # A tab colour, which the writer's library has no notion of either.
    check("worksheet", "tabColor", "00b0f0", color_of(sheet.sheet_properties.tabColor))

    # An auto-filter, which the reader always understood and the writer never
    # wrote until the round trip above stopped being silent about it.
    check("worksheet", "auto_filter.ref", "a1:c10", sheet.auto_filter.ref)

    # The three worksheet elements the model carries verbatim: an independent
    # reader has to accept each one and understand what it says. Being present is
    # not enough — a fragment put in the wrong place would fail here.
    rules = [rule for formatting in sheet.conditional_formatting for rule in formatting.rules]
    check("worksheet", "conditional_formatting count", 1, len(rules))
    check("worksheet", "conditional_formatting type", "cellis", rules[0].type if rules else None)
    check(
        "worksheet",
        "conditional_formatting sqref",
        "a1:a10",
        str(list(sheet.conditional_formatting)[0].sqref) if rules else None,
    )
    validations = sheet.data_validations.dataValidation if sheet.data_validations is not None else []
    check("worksheet", "data_validation count", 1, len(validations))
    check("worksheet", "data_validation type", "list", validations[0].type if validations else None)
    check("worksheet", "data_validation formula1", '"oui,non"', validations[0].formula1 if validations else None)
    check("worksheet", "protection.sheet", True, sheet.protection.sheet)

    # The differential format the rule names: a rule whose format vanished would
    # be a broken file, and openpyxl refuses to load one, so this check is what
    # makes the conditional formatting above meaningful.
    differential = workbook._differential_styles.styles
    check("workbook", "differential_format count", 1, len(differential))
    check("workbook", "differential_format bold", True, differential[0].font.b if differential else None)
    check(
        "workbook",
        "differential_format fill",
        "ffffc7ce",
        color_of(differential[0].fill.bgColor) if differential else None,
    )

    # The values themselves are the point of a spreadsheet; a style change that
    # loses a value would pass every check above.
    for cell in ("A1", "B1", "C1", "D1", "E1", "F1"):
        check(cell, "value", cell, sheet[cell].value)

    verify_package(path)

    if FAILURES:
        print(f"FAIL: {len(FAILURES)} of {CHECKS} expectations did not hold")
        for failure in FAILURES:
            print(f"  - {failure}")
        return 1

    print(f"OK: {CHECKS} expectations verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_workbook.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
