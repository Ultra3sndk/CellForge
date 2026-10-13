#!/usr/bin/env python3
"""Independent verification that CellForge wrote real pictures and shapes.

Two layers. The package layer uses only `zipfile` and `ElementTree`: every
picture relationship resolves to a media part, its extension is declared, shape
ids are unique inside each drawing, the sheet names the drawing, and a shape
carries its text. The reader layer asks openpyxl what it sees — with Pillow
installed it loads the pictures and the charts that share their drawing; without
it, openpyxl ignores pictures and only the package layer applies. Exits 0 on
success, 1 otherwise.
"""

from __future__ import annotations

import posixpath
import sys
import zipfile
from xml.etree import ElementTree as ET

from openpyxl import load_workbook

FAILURES: list[str] = []
XDR = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def relationships(archive: zipfile.ZipFile, owner: str) -> dict[str, tuple[str, str]]:
    folder, name = posixpath.split(owner)
    rels = posixpath.join(folder, "_rels", name + ".rels")
    if rels not in archive.namelist():
        return {}
    result: dict[str, tuple[str, str]] = {}
    for rel in ET.fromstring(archive.read(rels)).iter(REL + "Relationship"):
        target = posixpath.normpath(posixpath.join(folder, rel.get("Target", "")))
        result[rel.get("Id", "")] = (rel.get("Type", "").rsplit("/", 1)[-1], target)
    return result


def package_layer(path: str) -> None:
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        types = ET.fromstring(archive.read("[Content_Types].xml"))
        defaults = {d.get("Extension", "").lower() for d in types.iter(CT + "Default")}
        overrides = {o.get("PartName") for o in types.iter(CT + "Override")}

        drawings = sorted(n for n in names if n.startswith("xl/drawings/drawing") and n.endswith(".xml"))
        check("drawing count", 2, len(drawings))
        pictures = shapes = 0
        for drawing in drawings:
            check(f"{drawing} declared", True, "/" + drawing in overrides)
            root = ET.fromstring(archive.read(drawing))
            rels = relationships(archive, drawing)
            ids = [p.get("id") for p in root.iter(XDR + "cNvPr")]
            check(f"{drawing} unique ids", len(ids), len(set(ids)))
            for blip in root.iter(A + "blip"):
                pictures += 1
                kind, target = rels.get(blip.get(R + "embed", ""), ("", ""))
                check(f"{drawing} picture relationship", "image", kind)
                check(f"{target} present", True, target in names)
                check(f"{target} extension declared", True, target.rsplit(".", 1)[-1].lower() in defaults)
            shapes += sum(1 for _ in root.iter(XDR + "sp"))
        check("pictures in package", 3, pictures)
        check("shapes in package", 2, shapes)

        # Every sheet that has a drawing part names it.
        for sheet in sorted(n for n in names if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")):
            rels = relationships(archive, sheet)
            named = [target for kind, target in rels.values() if kind == "drawing"]
            root = ET.fromstring(archive.read(sheet))
            elements = [child for child in root if child.tag.endswith("}drawing")]
            check(f"{sheet} drawing element count", len(named), len(elements))

        # Shape text survives in plain reading.
        first = ET.fromstring(archive.read(drawings[0]))
        texts = ["".join(t.text or "" for t in sp.iter(A + "t")) for sp in first.iter(XDR + "sp")]
        check("shape text", ["Ligne 1Ligne 3 & <fin>"], texts)


def reader_layer(path: str) -> None:
    workbook = load_workbook(path)
    data = workbook["Data"]
    check("charts beside the objects", 1, len(data._charts))
    try:
        import PIL  # noqa: F401
    except ImportError:
        return
    check("pictures read by openpyxl", 2, len(data._images))
    anchors = sorted((image.anchor._from.col, image.anchor._from.row) for image in data._images)
    check("picture anchors", [(0, 9), (3, 1)], anchors)
    check("second sheet pictures", 1, len(workbook["Autre"]._images))


def main(path: str) -> int:
    package_layer(path)
    reader_layer(path)
    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: pictures and shapes verified")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_drawings.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
