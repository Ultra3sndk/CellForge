#!/usr/bin/env python3
"""Independent verification of page setup and PDF export.

    verify_print.py make   <out.xlsx>   write a workbook with openpyxl, as a foreign producer would
    verify_print.py check  <in.xlsx>    check what CellForge wrote for a sheet set up to print
    verify_print.py foreign <in.xlsx>   check the settings `make` wrote, in the file or after a CellForge round trip
    verify_print.py render <in.pdf> <pages>   check a PDF with the platform's own renderer

`make` and `check` use openpyxl, which shares no code with this project: `make`
produces the page setup of a file we did not write, and `check` reads back what
the writer produced from the model, including the print area and titles that
live in defined names.

`render` asks macOS (`sips`, i.e. CoreGraphics) to rasterise the first page of a
PDF, and looks at the pixels with Pillow. Exits 0 on success, 1 on a failed
check, and 2 when no renderer is available (the caller skips).
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

FAILURES: list[str] = []


def check_equal(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def make(path: str) -> int:
    book = Workbook()
    sheet = book.active
    sheet.title = "Ventes"
    for row in range(1, 6):
        sheet.append([f"ligne {row}", row, row * 2])
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.scale = 90
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    sheet.page_margins.left = 0.5
    sheet.page_margins.right = 0.5
    sheet.page_margins.top = 1.0
    sheet.page_margins.bottom = 1.0
    sheet.page_margins.header = 0.4
    sheet.page_margins.footer = 0.4
    sheet.print_options.horizontalCentered = True
    sheet.print_options.gridLines = True
    sheet.oddHeader.center.text = "Rapport"
    sheet.oddFooter.left.text = "Page &P"
    sheet.oddFooter.right.text = "&F"
    sheet.row_breaks.append(Break(id=3))
    sheet.col_breaks.append(Break(id=2))
    sheet.print_area = "A1:C5"
    sheet.print_title_rows = "1:1"
    sheet.print_title_cols = "A:A"
    book.save(path)
    return 0


def foreign(path: str) -> int:
    sheet = load_workbook(path)["Ventes"]
    setup = sheet.page_setup
    check_equal("orientation", "landscape", setup.orientation)
    check_equal("paper size", 9, int(setup.paperSize))
    check_equal("scale", 90, int(setup.scale))
    check_equal("fitToWidth", 1, int(setup.fitToWidth))
    check_equal("fitToHeight", 0, int(setup.fitToHeight))
    check_equal("fitToPage", True, bool(sheet.sheet_properties.pageSetUpPr and sheet.sheet_properties.pageSetUpPr.fitToPage))
    margins = sheet.page_margins
    check_equal("margins", (0.5, 0.5, 1.0, 1.0, 0.4, 0.4), (margins.left, margins.right, margins.top, margins.bottom, margins.header, margins.footer))
    check_equal("horizontally centred", True, bool(sheet.print_options.horizontalCentered))
    check_equal("gridlines", True, bool(sheet.print_options.gridLines))
    check_equal("header", "Rapport", sheet.oddHeader.center.text)
    check_equal("footer left", "Page &P", sheet.oddFooter.left.text)
    check_equal("footer right", "&F", sheet.oddFooter.right.text)
    check_equal("row breaks", [3], [b.id for b in sheet.row_breaks.brk])
    check_equal("column breaks", [2], [b.id for b in sheet.col_breaks.brk])
    check_equal("print area", "'Ventes'!$A$1:$C$5", sheet.print_area)
    check_equal("print title rows", "$1:$1", sheet.print_title_rows)
    check_equal("print title columns", "$A:$A", sheet.print_title_cols)
    return report()


def verify(path: str) -> int:
    book = load_workbook(path)
    sheet = book["Ventes"]
    setup = sheet.page_setup
    check_equal("orientation", "landscape", setup.orientation)
    check_equal("paper size", 9, int(setup.paperSize))
    check_equal("scale", 80, int(setup.scale))
    check_equal("fitToWidth", 1, int(setup.fitToWidth))
    check_equal("fitToHeight", 0, int(setup.fitToHeight))
    check_equal("first page number", 2, int(setup.firstPageNumber))
    check_equal("fitToPage", True, bool(sheet.sheet_properties.pageSetUpPr and sheet.sheet_properties.pageSetUpPr.fitToPage))
    check_equal("tab colour kept", "00FF0000", sheet.sheet_properties.tabColor.rgb if sheet.sheet_properties.tabColor else None)

    margins = sheet.page_margins
    check_equal("margins", (1.0, 1.0, 1.25, 1.25, 0.5, 0.5), (margins.left, margins.right, margins.top, margins.bottom, margins.header, margins.footer))
    check_equal("horizontally centred", True, bool(sheet.print_options.horizontalCentered))
    check_equal("gridlines", True, bool(sheet.print_options.gridLines))
    check_equal("headings", True, bool(sheet.print_options.headings))

    check_equal("odd header", "Rapport <titre>", sheet.oddHeader.center.text)
    check_equal("odd footer left", "Page &P sur &N", sheet.oddFooter.left.text)
    check_equal("odd footer right", "&F", sheet.oddFooter.right.text)
    check_equal("first header", "Couverture", sheet.firstHeader.center.text)
    check_equal("different first", True, bool(sheet.HeaderFooter.differentFirst))

    check_equal("row breaks", [20, 40], [b.id for b in sheet.row_breaks.brk])
    check_equal("column breaks", [4], [b.id for b in sheet.col_breaks.brk])
    check_equal("manual row breaks", True, all(b.man for b in sheet.row_breaks.brk))

    check_equal("print area", "'Ventes'!$A$1:$C$5", sheet.print_area)
    check_equal("print title rows", "$1:$2", sheet.print_title_rows)
    check_equal("print title columns", "$A:$A", sheet.print_title_cols)

    # The second sheet has no setup at all: nothing invented for it.
    other = book["Vide"]
    check_equal("untouched sheet breaks", [], [b.id for b in other.row_breaks.brk])
    check_equal("untouched sheet print area", True, not other.print_area)

    return report()


def render(path: str, pages: int) -> int:
    sips = shutil.which("sips")
    if sips is None:
        print("no renderer (sips) on this system", file=sys.stderr)
        return 2
    from PIL import Image

    with open(path, "rb") as handle:
        data = handle.read()
    check_equal("signature", b"%PDF-1.4", data[:8])
    check_equal("end of file marker", b"%%EOF\n", data[-6:])
    check_equal("page count", pages, len(re.findall(rb"/Type /Page ", data)))

    with tempfile.TemporaryDirectory() as folder:
        target = os.path.join(folder, "page.png")
        result = subprocess.run([sips, "-s", "format", "png", path, "--out", target], capture_output=True, text=True)
        if result.returncode != 0 or not os.path.exists(target):
            FAILURES.append(f"sips could not render the PDF: {result.stdout} {result.stderr}")
            return report()
        picture = Image.open(target).convert("RGBA")
        # A page is transparent where nothing is drawn: lay it on white paper first.
        paper = Image.new("RGBA", picture.size, (255, 255, 255, 255))
        image = Image.alpha_composite(paper, picture).convert("L")
        width, height = image.size
        check_equal("page is portrait A4-like", True, 1.3 < height / width < 1.5)
        dark = sum(1 for value in image.getdata() if value < 128)
        check_equal("page has ink", True, dark > 200)
        check_equal("page is mostly paper", True, dark < width * height * 0.5)
    return report()


def report() -> int:
    if FAILURES:
        for failure in FAILURES:
            print(f"FAIL {failure}", file=sys.stderr)
        return 1
    print("ok")
    return 0


def main(argv: list[str]) -> int:
    if len(argv) == 3 and argv[1] == "make":
        return make(argv[2])
    if len(argv) == 3 and argv[1] == "foreign":
        return foreign(argv[2])
    if len(argv) == 3 and argv[1] == "check":
        return verify(argv[2])
    if len(argv) == 4 and argv[1] == "render":
        return render(argv[2], int(argv[3]))
    print(__doc__, file=sys.stderr)
    return 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
