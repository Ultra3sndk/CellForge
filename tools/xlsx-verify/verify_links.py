#!/usr/bin/env python3
"""Independent verification of external workbook links.

Two modes, both through openpyxl (which shares no code with this project):

    verify_links.py make  <out.xlsx>   writes a foreign workbook with a link
    verify_links.py check <in.xlsx>    reads a CellForge workbook and checks its links

`make` produces what Excel would: a workbook whose formulas read `[1]Prix!B2`
and `'[1]Autre feuille'!C3`, an `externalLink1.xml` that caches those values and
the relationship naming the other file. `check` loads a file CellForge wrote
(after reading the foreign one, adding a second link and refreshing the first)
and verifies both links survived as real, loadable `externalLink` parts.
Exits 0 on success, 1 otherwise.
"""

from __future__ import annotations

import sys

from openpyxl import Workbook, load_workbook
from openpyxl.packaging.relationship import Relationship
from openpyxl.workbook.external_link.external import (
    ExternalBook,
    ExternalCell,
    ExternalLink,
    ExternalRow,
    ExternalSheetData,
    ExternalSheetDataSet,
    ExternalSheetNames,
)

FAILURES: list[str] = []


def check_equal(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def make(path: str) -> int:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet["A1"] = "=[1]Prix!B2*2"
    sheet["A2"] = "='[1]Autre feuille'!C3"
    sheet["A3"] = 5

    book = ExternalBook(
        sheetNames=ExternalSheetNames(sheetName=["Prix", "Autre feuille"]),
        sheetDataSet=ExternalSheetDataSet(
            sheetData=[
                ExternalSheetData(sheetId=0, row=[ExternalRow(r=2, cell=[ExternalCell(r="B2", v="10")])]),
                ExternalSheetData(
                    sheetId=1,
                    row=[ExternalRow(r=3, cell=[ExternalCell(r="C3", t="str", v="x & y")])],
                ),
            ]
        ),
    )
    book.id = "rId1"
    link = ExternalLink(externalBook=book)
    link.file_link = Relationship(type="externalLinkPath", Target="donnees.xlsx", TargetMode="External")
    workbook._external_links.append(link)
    workbook.save(path)
    print(f"ok: wrote {path}")
    return 0


def verify(path: str) -> int:
    workbook = load_workbook(path)
    links = workbook._external_links
    check_equal("link count", 2, len(links))
    if len(links) == 2:
        first, second = links
        check_equal("link 1 target", "donnees.xlsx", first.file_link.Target)
        check_equal("link 1 sheets", ["Prix", "Autre feuille"], list(first.externalBook.sheetNames.sheetName))
        cells = {
            cell.r: (cell.t or "n", cell.v)
            for data in first.externalBook.sheetDataSet.sheetData
            for row in data.row
            for cell in row.cell
        }
        check_equal("link 1 B2", ("n", "11"), cells.get("B2"))
        check_equal("link 1 C3", ("str", "x & y"), cells.get("C3"))
        check_equal("link 2 target", "file:///C:/dossier/autre.xlsx", second.file_link.Target)
        check_equal("link 2 TargetMode", "External", second.file_link.TargetMode)

    data = workbook["Data"]
    check_equal("A1 formula", "=[1]Prix!B2*2", data["A1"].value)
    check_equal("A2 formula", "='[1]Autre feuille'!C3", data["A2"].value)
    check_equal("A4 formula", "=[2]Feuil1!A1", data["A4"].value)

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: external links verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[1] not in {"make", "check"}:
        print("usage: verify_links.py make|check <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(make(sys.argv[2]) if sys.argv[1] == "make" else verify(sys.argv[2]))
