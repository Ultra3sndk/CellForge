#!/usr/bin/env python3
"""Independent verification that CellForge wrote real notes (legacy comments).

openpyxl reads the workbook and checks every note: cell, author and text. Two
sheets carry notes, so the per-sheet drawing ids are checked too. Exits 0 on
success, 1 otherwise.
"""

from __future__ import annotations

import sys
import zipfile
from xml.etree import ElementTree as ET

from openpyxl import load_workbook

FAILURES: list[str] = []
VML_ID = "{urn:schemas-microsoft-com:vml}id"


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def main(path: str) -> int:
    workbook = load_workbook(path)
    data = workbook["Data"]
    other = workbook["Autre"]

    check("B2 text", "Vérifier ce chiffre", data["B2"].comment.text if data["B2"].comment else None)
    check("B2 author", "Claire", data["B2"].comment.author if data["B2"].comment else None)
    check("D4 text", "ligne 1\nligne 2 & <fin>", data["D4"].comment.text if data["D4"].comment else None)
    check("D4 author", "Ben", data["D4"].comment.author if data["D4"].comment else None)
    check("A1 has no note", None, data["A1"].comment)
    check("Autre!C3 text", "sur l'autre feuille", other["C3"].comment.text if other["C3"].comment else None)

    # Every drawing is a valid XML part, holds one shape per note, and the two
    # sheets do not share a shape-id block.
    with zipfile.ZipFile(path) as archive:
        vml_parts = sorted(name for name in archive.namelist() if name.endswith(".vml"))
        check("vml part count", 2, len(vml_parts))
        blocks: set[str] = set()
        shape_ids: set[str] = set()
        for name in vml_parts:
            root = ET.fromstring(archive.read(name))
            idmap = root.find(".//{urn:schemas-microsoft-com:office:office}idmap")
            blocks.add(idmap.get("data") if idmap is not None else "?")
            for shape in root.iter("{urn:schemas-microsoft-com:vml}shape"):
                shape_ids.add(shape.get("id"))
        check("distinct idmap blocks", 2, len(blocks))
        check("shape count", 3, len(shape_ids))

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: notes verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_comments.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
