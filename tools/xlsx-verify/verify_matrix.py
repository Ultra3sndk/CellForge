#!/usr/bin/env python3
"""Verifies the reference matrix with an independent reader.

`tools/corpus/matrix.ts` builds eight workbooks and the application writes them.
This script opens what it wrote with `openpyxl` and asserts what a foreign reader
must find: values, errors, dates in both epochs, formulas, the style axes, the
worksheet layout, sheet visibility, the active tab, defined names, and the
elements and parts the model carries without interpreting.

Round 8 ran the other direction — a foreign writer, our reader. This is the
mirror, and together they mean neither half of the application is only ever
checked against itself.

Usage:
    python3 verify_matrix.py <directory-of-written-workbooks>

Exits 0 when every expectation holds, 1 otherwise.
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

from openpyxl import load_workbook

FAILURES: list[str] = []
CHECKS = 0


def check(label: str, expected: object, actual: object) -> None:
    """Records one expectation.

    Args:
        label: Property being checked, for the failure message.
        expected: Value the file should hold.
        actual: Value the independent reader found.
    """
    global CHECKS
    CHECKS += 1
    if actual != expected:
        FAILURES.append(f"{label}: expected {expected!r}, read {actual!r}")


def close_to(label: str, expected: float, actual: object) -> None:
    """Records one numeric expectation, with the project's tolerance.

    Args:
        label: Property being checked.
        expected: Value the file should hold.
        actual: Value the independent reader found.
    """
    global CHECKS
    CHECKS += 1
    if not isinstance(actual, (int, float)) or abs(float(actual) - expected) > 1e-9 * max(1.0, abs(expected)):
        FAILURES.append(f"{label}: expected {expected!r}, read {actual!r}")


def verify_values(directory: Path) -> None:
    """Verifies the value and error workbook.

    Args:
        directory: Directory holding the written workbooks.
    """
    workbook = load_workbook(directory / "valeurs.xlsx")
    sheet = workbook["Valeurs"]

    for row, number in enumerate([0, -1, 1250.5, -0.5, 1e-10, 123456789012, 1 / 3], start=1):
        close_to(f"valeurs A{row}", number, sheet.cell(row=row, column=1).value)
    for row, text in enumerate(
        ["texte", "accentué éàüç", "avec\ttabulation", 'avec "guillemets"', "  espaces  ", "0123"], start=1
    ):
        check(f"valeurs B{row}", text, sheet.cell(row=row, column=2).value)
    check("valeurs B7", "ligne\nsuivante", sheet.cell(row=7, column=2).value)
    check("valeurs B8 length", 400, len(sheet.cell(row=8, column=2).value or ""))
    check("valeurs C1", True, sheet["C1"].value)
    check("valeurs C2", False, sheet["C2"].value)

    # Every error, including the modern ones: they travel as their own text in a
    # cell typed `e`, which is what Excel itself writes, and a foreign reader has
    # to see them as errors rather than as the strings they look like.
    errors = [
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#GETTING_DATA",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#CONNECT!",
        "#UNKNOWN!",
    ]
    for row, error in enumerate(errors, start=1):
        cell = sheet.cell(row=row, column=4)
        check(f"valeurs D{row} value", error, cell.value)
        check(f"valeurs D{row} type", "e", cell.data_type)

    check("valeurs seconde feuille", True, "Valeurs 2" in workbook.sheetnames)


def verify_dates(directory: Path) -> None:
    """Verifies both date epochs.

    Args:
        directory: Directory holding the written workbooks.
    """
    # The matrix writes serials 0, 1, 2, 59, 60, 61, 36525, 45000.5 in column A
    # and the same serials in column B under a second format.
    cases = [("dates-1900", "1900-01-01 00:00:00", "1900-03-01 00:00:00"), ("dates-1904", "1904-01-02 00:00:00", "1904-03-02 00:00:00")]
    for name, first, sixty_first in cases:
        workbook = load_workbook(directory / f"{name}.xlsx")
        sheet = workbook["Dates"]
        check(f"{name} A1 format", "yyyy-mm-dd", sheet["A1"].number_format)
        check(f"{name} B1 format", "dd/mm/yyyy hh:mm", sheet["B1"].number_format)
        check(f"{name} serial 1", first, str(sheet["A2"].value))
        # Serial 61 is the day after the one the format calls 1900-02-29, which
        # is where the two epochs visibly part company.
        check(f"{name} serial 61", sixty_first, str(sheet["A6"].value))
        check(f"{name} C1 general", "General", sheet["C1"].number_format)


def verify_formulas(directory: Path) -> None:
    """Verifies the formula workbook.

    Args:
        directory: Directory holding the written workbooks.
    """
    workbook = load_workbook(directory / "formules.xlsx")
    sheet = workbook["Calculs"]

    check("formules B1", "=SUM(A1:A3)", sheet["B1"].value)
    check("formules B2", "=A1*$A$2+A3", sheet["B2"].value)
    check("formules B5", '=IFERROR(1/0,"erreur")', sheet["B5"].value)
    # A legacy array formula is written with its range, which is what Excel needs
    # to treat it as one.
    check("formules C1 ref", "C1:C3", getattr(sheet["C1"].value, "ref", None))
    check("formules C1 text", "=SUM(A1:A3)", getattr(sheet["C1"].value, "text", None))
    check("formules D1", "=A1:A3", sheet["D1"].value)
    check("formules E1", "=A1+A2+A3", sheet["E1"].value)
    check("formules seconde feuille", True, "Données" in workbook.sheetnames)


def colour(value: object) -> object:
    """Reads a colour without its alpha byte.

    Two readers disagree about whether to state the leading alpha of an RGB
    value, and it says nothing about the colour.

    Args:
        value: Colour object, or None.

    Returns:
        The last six hexadecimal digits, lower case, or None.
    """
    rgb = getattr(value, "rgb", None)
    if not isinstance(rgb, str):
        return None
    return rgb[-6:].lower()


def verify_styles(directory: Path) -> None:
    """Verifies the style matrix.

    The rows are those of `styleMatrix()` in `tools/corpus/matrix.ts`: one style
    per row, in the order the matrix declares them.

    Args:
        directory: Directory holding the written workbooks.
    """
    workbook = load_workbook(directory / "styles.xlsx")
    sheet = workbook["Styles"]

    # Fonts, rows 1 to 7.
    check("styles font name", "Arial", sheet["A2"].font.name)
    close_to("styles font size", 14, sheet["A2"].font.size)
    check("styles bold", True, sheet["A2"].font.bold)
    check("styles italic", True, sheet["A3"].font.italic)
    check("styles underline", "single", sheet["A4"].font.underline)
    check("styles strike", True, sheet["A5"].font.strike)
    check("styles combined", True, sheet["A6"].font.bold and sheet["A6"].font.italic and sheet["A6"].font.strike)
    check("styles font colour", "ff0000", colour(sheet["A7"].font.color))

    # Fills, rows 8 to 10.
    check("styles solid pattern", "solid", sheet["A8"].fill.patternType)
    check("styles solid colour", "ffff00", colour(sheet["A8"].fill.fgColor))
    check("styles pattern type", "darkGray", sheet["A9"].fill.patternType)
    check("styles pattern fg", "808080", colour(sheet["A9"].fill.fgColor))
    check("styles pattern bg", "ffffff", colour(sheet["A9"].fill.bgColor))
    check("styles lightUp", "lightUp", sheet["A10"].fill.patternType)
    check("styles lightUp fg", "00ff00", colour(sheet["A10"].fill.fgColor))
    check("styles lightUp bg", "0000ff", colour(sheet["A10"].fill.bgColor))

    # Borders, rows 11 to 14: the styles the library refuses outright.
    check("styles thin top", "thin", sheet["A11"].border.top.style)
    check("styles medium left", "medium", sheet["A12"].border.left.style)
    check("styles medium colour", "0000ff", colour(sheet["A12"].border.left.color))
    check("styles dashed bottom", "dashed", sheet["A13"].border.bottom.style)
    check("styles dotted right", "dotted", sheet["A13"].border.right.style)
    check("styles double top", "double", sheet["A14"].border.top.style)
    check("styles thick bottom", "thick", sheet["A14"].border.bottom.style)
    check("styles hair left", "hair", sheet["A14"].border.left.style)
    check("styles slantDashDot right", "slantDashDot", sheet["A14"].border.right.style)

    # The diagonal edge and both of its directions: without a direction the edge
    # is stored and never drawn.
    check("styles diagonal style", "thin", sheet["A15"].border.diagonal.style)
    check("styles diagonal colour", "00ff00", colour(sheet["A15"].border.diagonal.color))
    check("styles diagonal up", True, sheet["A15"].border.diagonalUp)
    check("styles diagonal down", True, sheet["A16"].border.diagonalDown)

    # Alignments, rows 17 to 29: the attributes the library drops.
    check("styles left", "left", sheet["A17"].alignment.horizontal)
    check("styles middle", "center", sheet["A18"].alignment.vertical)
    check("styles justify", "justify", sheet["A20"].alignment.horizontal)
    check("styles distributed", "distributed", sheet["A21"].alignment.horizontal)
    check("styles centerContinuous", "centerContinuous", sheet["A22"].alignment.horizontal)
    check("styles fill alignment", "fill", sheet["A23"].alignment.horizontal)
    check("styles rotation 45", 45, sheet["A25"].alignment.textRotation)
    check("styles rotation 255", 255, sheet["A26"].alignment.textRotation)
    check("styles indent", 3, sheet["A27"].alignment.indent)
    check("styles shrink", True, sheet["A28"].alignment.shrinkToFit)
    check("styles readingOrder", 2, sheet["A29"].alignment.readingOrder)
    check("styles wrap", True, sheet["A22"].alignment.wrapText)

    # Number formats, rows 30 to 33, then the style that combines every axis —
    # font, fill, border, alignment, and a format — on row 34.
    check("styles format 30", "#,##0.00", sheet["A30"].number_format)
    check("styles format 31", "0.00%", sheet["A31"].number_format)
    check("styles format 33", "[Red]-#,##0.00;[Blue]#,##0.00", sheet["A33"].number_format)
    check("styles combined format", "0.0", sheet["A34"].number_format)
    check("styles combined bold", True, sheet["A34"].font.bold)
    check("styles combined fill", "darkGray", sheet["A34"].fill.patternType)
    check("styles combined border", "dashed", sheet["A34"].border.top.style)
    check("styles combined alignment", "justify", sheet["A34"].alignment.horizontal)
    check("styles combined rotation", 30, sheet["A34"].alignment.textRotation)

    # A blank cell carrying a style: the case a writer loses when it only emits
    # the cells it has a value for.
    check("styles blank fill", "solid", sheet["C3"].fill.patternType)
    check("styles blank fill colour", "ffff00", colour(sheet["C3"].fill.fgColor))
    check("styles blank diagonal", True, sheet["C4"].border.diagonalUp)


def verify_structure(directory: Path) -> None:
    """Verifies the worksheet layout and the default dimensions.

    Args:
        directory: Directory holding the written workbooks.
    """
    workbook = load_workbook(directory / "structure.xlsx")
    sheet = workbook["Structure"]

    check("structure freeze", "C2", sheet.freeze_panes)
    check("structure autofilter", "A1:D12", sheet.auto_filter.ref)
    check("structure merges", ["B1:D1", "B2:B3"], sorted(str(r) for r in sheet.merged_cells.ranges))
    check("structure column width", 25.5, sheet.column_dimensions["B"].width)
    check("structure hidden column", True, sheet.column_dimensions["F"].hidden)
    check("structure hidden row", True, sheet.row_dimensions[12].hidden)
    check("structure row height", 22, sheet.row_dimensions[8].height)
    check("structure tab colour", "FF00B0F0", sheet.sheet_properties.tabColor.rgb)

    # Grouping, including a grouped empty row right before a sized row.
    check("structure row outline 5", 1, sheet.row_dimensions[5].outlineLevel)
    check("structure row outline 6", 1, sheet.row_dimensions[6].outlineLevel)
    check("structure row outline 7", 2, sheet.row_dimensions[7].outlineLevel)
    check("structure column outline", 1, sheet.column_dimensions["B"].outlineLevel)

    # The sheet's own default dimensions, which the interface can change.
    close_to("structure default column width", 12.5, sheet.sheet_format.defaultColWidth)
    close_to("structure default row height", 18, sheet.sheet_format.defaultRowHeight)
    close_to("structure second sheet width", 20, workbook["Onglet rouge"].sheet_format.defaultColWidth)
    check("structure tab colours", ["FF00B0F0", "FFFF0000"], [s.sheet_properties.tabColor.rgb for s in workbook.worksheets])

    # View settings: openpyxl reads them out of `sheetView`, which is where a
    # foreign reader looks for them and where they used to disappear.
    check("structure gridlines hidden", False, sheet.sheet_view.showGridLines)
    check("structure zoom", 150, sheet.sheet_view.zoomScale)
    check("structure right to left", True, sheet.sheet_view.rightToLeft)
    # The view the file never mentioned must not have gained a statement: a
    # reader that is told "gridlines on" for the second sheet is being told
    # something the file never said.
    check("structure second sheet gridlines", None, workbook["Onglet rouge"].sheet_view.showGridLines)

    # The rest of what a view says, read by a foreign reader. openpyxl fills in
    # nothing here: what is not in the file stays None.
    check("structure zero display", False, sheet.sheet_view.showZeros)
    check("structure formulas displayed", True, sheet.sheet_view.showFormulas)
    check("structure headers hidden", False, sheet.sheet_view.showRowColHeaders)
    check("structure view", "pageLayout", sheet.sheet_view.view)
    check("structure normal zoom", 120, sheet.sheet_view.zoomScaleNormal)
    check("structure second sheet zero display", True, workbook["Onglet rouge"].sheet_view.showZeros)
    check("structure second sheet view", "normal", workbook["Onglet rouge"].sheet_view.view)

    # And what the default layout says.
    check("structure base column width", 10, sheet.sheet_format.baseColWidth)
    check("structure custom height", True, sheet.sheet_format.customHeight)
    check("structure thick top", True, sheet.sheet_format.thickTop)
    check("structure thick bottom", True, sheet.sheet_format.thickBottom)
    check("structure zero height", None, sheet.sheet_format.zeroHeight)
    # `zeroHeight` is stated on the second sheet only, and it is stated false:
    # a reader that turned "not hidden" into "no statement" would lose it.
    check("structure second sheet zero height", False, workbook["Onglet rouge"].sheet_format.zeroHeight)

    # A split view: openpyxl states the same piece of the view as a `pane`.
    check("structure second sheet split", "split", workbook["Onglet rouge"].sheet_view.pane.state)
    check("structure second sheet split x", 2000, workbook["Onglet rouge"].sheet_view.pane.xSplit)
    check("structure second sheet split y", 1200, workbook["Onglet rouge"].sheet_view.pane.ySplit)
    check("structure second sheet split cell", "C4", workbook["Onglet rouge"].sheet_view.pane.topLeftCell)
    check("structure first sheet is frozen", "frozen", sheet.sheet_view.pane.state)

    # Where the cursor was, as a foreign reader sees it.
    check("structure selection pane", "bottomRight", sheet.sheet_view.selection[0].pane)
    check("structure selection cursor", "C7", sheet.sheet_view.selection[0].activeCell)
    check("structure selection areas", "C7 D9:E11", sheet.sheet_view.selection[0].sqref)
    check("structure second sheet cursor", "B2", workbook["Onglet rouge"].sheet_view.selection[0].activeCell)

    # Attributes no field of the model names, carried verbatim.
    check("structure ruler hidden", False, sheet.sheet_view.showRuler)
    check("structure top left cell", "B4", sheet.sheet_view.topLeftCell)
    check("structure second sheet ruler", None, workbook["Onglet rouge"].sheet_view.showRuler)


def verify_sheets(directory: Path) -> None:
    """Verifies sheets, visibility, the active tab, and defined names.

    Args:
        directory: Directory holding the written workbooks.
    """
    workbook = load_workbook(directory / "feuilles.xlsx")

    check(
        "feuilles visibility",
        [("Première", "visible"), ("Masquée", "hidden"), ("Très masquée", "veryHidden"), ("Nom avec espaces", "visible")],
        [(sheet.title, sheet.sheet_state) for sheet in workbook.worksheets],
    )
    # The tab the workbook opens on is part of the document, not a view detail.
    check("feuilles onglet actif", "Nom avec espaces", workbook.active.title)

    check("feuilles noms", ["Espacée", "Masquée", "Zone"], sorted(workbook.defined_names))
    check("feuilles nom masqué", True, workbook.defined_names["Masquée"].hidden)
    check("feuilles nom quoté", "'Nom avec espaces'!$A$1", workbook.defined_names["Espacée"].attr_text)
    # A name scoped to a worksheet belongs to that worksheet, not to the workbook.
    local = workbook["Première"].defined_names
    check("feuilles nom local", ["Locale"], sorted(local))
    check("feuilles portée locale", 0, local["Locale"].localSheetId)
    check("feuilles référence locale", "Première!$A$1", local["Locale"].attr_text)

    # The document properties, read by a foreign reader. The library this project
    # writes through knows three of them; the creator, the last modifier, and the
    # description are patched into the part and have to be really there.
    check("feuilles créateur", "CellForge", workbook.properties.creator)
    check("feuilles dernier modificateur", "CellForge", workbook.properties.lastModifiedBy)
    check("feuilles description", "Un classeur qui couvre la matrice que le projet vise.", workbook.properties.description)
    check("feuilles titre", "Classeur de référence", workbook.properties.title)
    check("feuilles mots-clés", "essai, référence", workbook.properties.keywords)


def verify_preserved(directory: Path) -> None:
    """Verifies the elements and parts the model carries without interpreting.

    Args:
        directory: Directory holding the written workbooks.
    """
    path = directory / "conserves.xlsx"
    workbook = load_workbook(path)
    sheet = workbook["Conservé"]

    check("conserves protection", True, sheet.protection.sheet)
    check("conserves hyperlink", "https://example.invalid/", sheet["A1"].hyperlink.target)
    check(
        "conserves validation",
        ['"oui,non"'],
        [validation.formula1 for validation in sheet.data_validations.dataValidation],
    )
    check(
        "conserves validation range",
        ["B1"],
        [str(validation.sqref) for validation in sheet.data_validations.dataValidation],
    )
    check("conserves conditional format", 1, len(list(sheet.conditional_formatting)))
    rule = list(list(sheet.conditional_formatting)[0].rules)[0]
    check("conserves rule operator", "greaterThan", rule.operator)

    # The parts a foreign reader never opens, but a package must still hold.
    with zipfile.ZipFile(path) as package:
        names = set(package.namelist())
        check("conserves drawing part", True, "xl/drawings/drawing1.xml" in names)
        check("conserves chart part", True, "xl/charts/chart1.xml" in names)
        content_types = package.read("[Content_Types].xml").decode("utf-8")
        check("conserves chart type", True, "/xl/charts/chart1.xml" in content_types)


def main(directory: str) -> int:
    """Verifies every written reference workbook.

    Args:
        directory: Directory holding them.

    Returns:
        The process exit code.
    """
    target = Path(directory).resolve()
    for verify in (
        verify_values,
        verify_dates,
        verify_formulas,
        verify_styles,
        verify_structure,
        verify_sheets,
        verify_preserved,
    ):
        try:
            verify(target)
        except FileNotFoundError as missing:
            FAILURES.append(f"{verify.__name__}: {missing}")

    if FAILURES:
        print(f"FAIL: {len(FAILURES)} of {CHECKS} expectations did not hold")
        for failure in FAILURES:
            print(f"  - {failure}")
        return 1

    print(f"OK: {CHECKS} matrix expectations verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_matrix.py <directory>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
