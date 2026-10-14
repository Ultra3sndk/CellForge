#!/usr/bin/env python3
"""Writes reference workbooks with a foreign implementation.

The last defects this project found were all reading defects: a hidden sheet that
came back visible, an active tab nobody read, default dimensions ignored, a
spill marker that was in the file and never resolved. Every one of them was
invisible to the test suite, because the fixtures were written by the very
library the reader is built on — two halves of the same lineage agreeing with
each other.

`openpyxl` writes these files. It shares no code with this project or with
`xlsx-format`, so a file it produces is a genuine foreign input: if the reader
gets these right, it gets them right for a reason.

Usage:
    python3 make_openpyxl_fixtures.py <output-directory>

Prints one line per workbook written, so a failure to write names the file.
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Color, Font, GradientFill, PatternFill, Side
from openpyxl.styles.fills import Stop
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.views import Pane, Selection
from openpyxl.workbook.defined_name import DefinedName

#: A diagonal edge, which only exists in the file format's border element.
DIAGONAL = Side(style="thin", color="FF00FF00")

#: Every border line style the format names, one per row.
BORDER_STYLES = ["thin", "medium", "dashed", "dotted", "double", "thick", "hair", "mediumDashed"]

#: Every alignment value the format names.
ALIGNMENTS = [
    {"horizontal": "left"},
    {"horizontal": "center", "vertical": "center"},
    {"horizontal": "right", "vertical": "top"},
    {"horizontal": "fill", "vertical": "bottom"},
    {"horizontal": "justify", "vertical": "justify"},
    {"horizontal": "centerContinuous", "vertical": "distributed"},
    {"horizontal": "distributed"},
    {"horizontal": "general"},
    {"textRotation": 45},
    {"textRotation": 255},
    {"indent": 3},
    {"shrinkToFit": True},
    {"readingOrder": 2},
    {"wrapText": True, "horizontal": "center", "vertical": "center"},
]


def values_workbook() -> Workbook:
    """Builds a workbook of values, dates, formulas, and errors.

    Returns:
        The workbook.
    """
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Valeurs"

    for row, value in enumerate([0, -1, 1250.5, -0.5, 1e-10, 123456789012, 1 / 3], start=1):
        sheet.cell(row=row, column=1, value=value)
    for row, text in enumerate(
        ["texte", "accentué éàüç", "avec\ttabulation", 'avec "guillemets"', "  espaces  ", "0123", "x" * 400],
        start=1,
    ):
        sheet.cell(row=row, column=2, value=text)
    sheet["C1"] = True
    sheet["C2"] = False

    # Seven of these are stored as errors; `#GETTING_DATA` is not in openpyxl's
    # list of error codes, so it lands in the file as an inline string. That is
    # the writer's business, and it makes the case worth keeping.
    for row, error in enumerate(
        ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"], start=1
    ):
        sheet.cell(row=row, column=4, value=error)

    # Serial dates, with a format that says so.
    for row, serial in enumerate([1, 59, 60, 61, 45000, 45000.5], start=1):
        cell = sheet.cell(row=row, column=5, value=serial)
        cell.number_format = "yyyy-mm-dd"
        sheet.cell(row=row, column=6, value=serial).number_format = "dd/mm/yyyy hh:mm"

    sheet["G1"] = "=SUM(A1:A3)"
    sheet["G2"] = "=IF(A1>0,\"positif\",\"négatif\")"
    sheet["G3"] = "=IFERROR(1/0,\"erreur\")"

    sheet2 = workbook.create_sheet("Second")
    sheet2["A1"] = 41
    sheet["H1"] = "=Second!A1"
    return workbook


def styles_workbook() -> Workbook:
    """Builds a workbook covering the style axes the model carries.

    Returns:
        The workbook.
    """
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Styles"

    row = 1
    for style in BORDER_STYLES:
        cell = sheet.cell(row=row, column=1, value=style)
        cell.border = Border(
            top=Side(style=style, color="FFFF0000"),
            right=Side(style=style),
            bottom=Side(style=style, color="FF0000FF"),
            left=Side(style=style),
        )
        row += 1

    cell = sheet.cell(row=row, column=1, value="diagonale")
    cell.border = Border(diagonal=DIAGONAL, diagonalUp=True, diagonalDown=True)
    row += 1
    cell = sheet.cell(row=row, column=1, value="diagonale bas")
    cell.border = Border(diagonal=DIAGONAL, diagonalDown=True)
    row += 1

    for fill in [
        PatternFill(patternType="solid", fgColor="FFFFFF00"),
        PatternFill(patternType="darkGray", fgColor="FF808080", bgColor="FFFFFFFF"),
        PatternFill(patternType="lightUp", fgColor="FF00FF00", bgColor="FF0000FF"),
    ]:
        cell = sheet.cell(row=row, column=1, value=str(fill.patternType))
        cell.fill = fill
        row += 1

    for font in [
        Font(name="Arial", size=14, bold=True),
        Font(italic=True),
        Font(underline="single"),
        Font(underline="double"),
        Font(strike=True),
        Font(color="FFFF0000"),
        Font(bold=True, italic=True, underline="single", strike=True, color="FF00B0F0"),
        Font(vertAlign="superscript"),
        Font(vertAlign="subscript"),
    ]:
        cell = sheet.cell(row=row, column=1, value="police")
        cell.font = font
        row += 1

    for alignment in ALIGNMENTS:
        cell = sheet.cell(row=row, column=1, value=str(sorted(alignment.items())))
        cell.alignment = Alignment(**alignment)
        row += 1

    for code in ["#,##0.00", "0.00%", '"€" #,##0', "[Red]-#,##0.00;[Blue]#,##0.00", "0.0"]:
        cell = sheet.cell(row=row, column=1, value=1234.5678)
        cell.number_format = code
        row += 1

    # A blank cell carrying a style: the case a writer drops when it only emits
    # cells it has a value for.
    sheet["C3"].fill = PatternFill(patternType="solid", fgColor="FF00B0F0")
    sheet["C4"].border = Border(diagonal=DIAGONAL, diagonalDown=True)
    return workbook


def structure_workbook() -> Workbook:
    """Builds a workbook covering layout, sheets, names, and worksheet features.

    Returns:
        The workbook.
    """
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Structure"
    sheet["A1"] = "titre"
    sheet["A2"] = 1
    sheet["A3"] = 2
    sheet.merge_cells("B1:D1")
    sheet.merge_cells("B2:B3")
    sheet.freeze_panes = "C2"
    sheet.column_dimensions["A"].width = 8.43
    sheet.column_dimensions["B"].width = 25.5
    sheet.column_dimensions["C"].width = 4
    sheet.column_dimensions["F"].hidden = True
    sheet.row_dimensions[1].height = 30
    sheet.row_dimensions[10].height = 45
    sheet.row_dimensions[12].hidden = True
    sheet.row_dimensions[5].outlineLevel = 1
    sheet.row_dimensions[6].outlineLevel = 1
    sheet.row_dimensions[7].outlineLevel = 2
    sheet.row_dimensions[8].height = 22
    sheet.column_dimensions["B"].outlineLevel = 1
    sheet.column_dimensions["C"].outlineLevel = 1
    sheet.auto_filter.ref = "A1:D12"
    sheet.sheet_properties.tabColor = "00B0F0"
    sheet.sheet_view.tabSelected = True
    # View settings, stated by a foreign writer rather than by us.
    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 150
    sheet.sheet_view.rightToLeft = True
    sheet.sheet_view.showZeros = False
    sheet.sheet_view.showFormulas = True
    sheet.sheet_view.showRowColHeaders = False
    sheet.sheet_view.view = "pageLayout"
    sheet.sheet_view.zoomScaleNormal = 120
    sheet.sheet_format.baseColWidth = 10
    sheet.sheet_format.customHeight = True
    sheet.sheet_format.thickTop = True
    sheet.sheet_format.thickBottom = True
    # Attributes this application has no name for.
    sheet.sheet_view.showRuler = False
    sheet.sheet_view.topLeftCell = "B4"
    sheet.sheet_view.selection = [Selection(pane="bottomRight", activeCell="C7", sqref="C7 D9:E11")]

    # A list validation, a conditional format, and protection: three features the
    # model carries verbatim rather than interpreting.
    validation = DataValidation(type="list", formula1='"oui,non"', allow_blank=True)
    sheet.add_data_validation(validation)
    validation.add("B1")
    sheet.conditional_formatting.add(
        "A1:A10",
        CellIsRule(operator="greaterThan", formula=["5"], fill=PatternFill(patternType="solid", fgColor="FFFFC7CE")),
    )
    sheet.protection.sheet = True

    sheet["A14"] = "avec commentaire"
    sheet["A14"].comment = Comment("une note", "CellForge")

    hidden = workbook.create_sheet("Masquée")
    hidden["A1"] = 2
    hidden.sheet_state = "hidden"
    very_hidden = workbook.create_sheet("Très masquée")
    very_hidden["A1"] = 3
    very_hidden.sheet_state = "veryHidden"
    spaced = workbook.create_sheet("Nom avec espaces")
    spaced["A1"] = 4

    workbook.active = 3
    workbook.defined_names.add(DefinedName("Zone", attr_text="Structure!$A$1:$A$3"))
    workbook.defined_names.add(DefinedName("Locale", attr_text="Structure!$A$1", localSheetId=0))
    workbook.defined_names.add(DefinedName("Caché", attr_text="Structure!$A$1", hidden=True))

    # A sheet divided the other way: a split, which is not a frozen pane. It is
    # created last so that the sheets before it keep the names and the order the
    # other expectations state, and it is its own sheet because a view states one
    # pane or the other.
    split = workbook.create_sheet("Fractionnée")
    split["A1"] = 5
    split.sheet_view.pane = Pane(xSplit=2000, ySplit=1200, topLeftCell="C4", activePane="bottomRight", state="split")
    return workbook


def degraded_workbook() -> Workbook:
    """Builds a workbook holding a gradient fill, a theme colour and a double underline.

    All three are real and visible. They were once reduced and reported; the
    model now carries them, and this independent writer is the proof that the
    reader recovers them from a file this project did not write.

    Returns:
        The workbook.
    """
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Dégradé"
    sheet["A1"] = "dégradé"
    sheet["A1"].fill = GradientFill(stop=[Stop(Color(rgb="FFFF0000"), 0), Stop(Color(rgb="FF0000FF"), 1)])
    sheet["A2"] = "couleur de thème"
    sheet["A2"].font = Font(color=Color(theme=4))
    sheet["A3"] = "souligné double"
    sheet["A3"].font = Font(underline="double")
    return workbook


def main(directory: str) -> int:
    """Writes the fixtures.

    Args:
        directory: Directory to write them into.

    Returns:
        The process exit code.
    """
    target = Path(directory)
    target.mkdir(parents=True, exist_ok=True)
    workbooks = {
        "values": values_workbook(),
        "styles": styles_workbook(),
        "structure": structure_workbook(),
        "degraded": degraded_workbook(),
    }
    for name, workbook in workbooks.items():
        path = target / f"openpyxl-{name}.xlsx"
        workbook.save(path)
        with zipfile.ZipFile(path) as package:
            print(f"{name}: {path} ({len(package.namelist())} parts)")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: make_openpyxl_fixtures.py <output-directory>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
