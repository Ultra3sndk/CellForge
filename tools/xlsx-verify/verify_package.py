#!/usr/bin/env python3
"""Independent verification of the package a CellForge workbook is made of.

A feature such as a chart, a pivot table, or an external link needs three things
at once: the part must be in the archive, the package must declare its content
type, and something must name it through a relationship. "The part is there" is
the easy half and the one that proves nothing on its own.

This script walks those chains with `zipfile` and `xml.etree`, two standard
library modules that share no code with the TypeScript under test.

Usage:
    python3 verify_package.py <workbook.xlsx>

Exits 0 when every expectation holds, 1 otherwise.
"""

from __future__ import annotations

import sys
import xml.etree.ElementTree as ElementTree
import zipfile

# Namespaces of the package formats being read.
MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
OFFICE_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PACKAGE_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"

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


def relationship_target(package: zipfile.ZipFile, rels_path: str, wanted: str | None) -> str | None:
    """Finds the target a relationship id resolves to.

    Args:
        package: Archive being read.
        rels_path: Relationships part to read, or an empty string when absent.
        wanted: Relationship id to resolve.

    Returns:
        The target as the file states it, or None when it is not found.
    """
    if wanted is None:
        return None
    try:
        rels = ElementTree.fromstring(package.read(rels_path))
    except KeyError:
        return None
    for relationship in rels.findall(f"{PACKAGE_REL}Relationship"):
        if relationship.get("Id") == wanted:
            return relationship.get("Target")
    return None


def verify(path: str) -> int:
    """Verifies the chains that make a copied part reachable.

    Args:
        path: File to read.

    Returns:
        The process exit code.
    """
    with zipfile.ZipFile(path) as package:
        names = set(package.namelist())
        content_types = package.read("[Content_Types].xml").decode("utf-8")

        # A sheet names its drawing by relationship; the drawing names its image
        # in its own relationships part, which is copied as it was.
        sheet = ElementTree.fromstring(package.read("xl/worksheets/sheet1.xml"))
        drawing = sheet.find(f"{MAIN}drawing")
        drawing_id = None if drawing is None else drawing.get(f"{OFFICE_REL}id")
        check(
            "sheet drawing target",
            "../drawings/drawing1.xml",
            relationship_target(package, "xl/worksheets/_rels/sheet1.xml.rels", drawing_id),
        )
        check("drawing part present", True, "xl/drawings/drawing1.xml" in names)
        check("drawing content type", True, "/xl/drawings/drawing1.xml" in content_types)

        # The workbook names the pivot cache and the external link, and each is
        # reachable only through the relationship it holds.
        workbook = ElementTree.fromstring(package.read("xl/workbook.xml"))
        caches = workbook.find(f"{MAIN}pivotCaches")
        cache_id = None if caches is None else caches.find(f"{MAIN}pivotCache").get(f"{OFFICE_REL}id")
        check(
            "workbook pivot cache target",
            "pivotCache/pivotCacheDefinition1.xml",
            relationship_target(package, "xl/_rels/workbook.xml.rels", cache_id),
        )
        check("pivot cache part present", True, "xl/pivotCache/pivotCacheDefinition1.xml" in names)
        check(
            "pivot cache content type",
            True,
            "/xl/pivotCache/pivotCacheDefinition1.xml" in content_types,
        )

        links = workbook.find(f"{MAIN}externalReferences")
        link_id = None if links is None else links.find(f"{MAIN}externalReference").get(f"{OFFICE_REL}id")
        check(
            "workbook external link target",
            "externalLinks/externalLink1.xml",
            relationship_target(package, "xl/_rels/workbook.xml.rels", link_id),
        )
        check("external link part present", True, "xl/externalLinks/externalLink1.xml" in names)

        # The macro project is left out, and nothing may name it: a dangling
        # reference is worse than a missing feature.
        check("macro project absent", False, "xl/vbaProject.bin" in names)
        rels = package.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        check("no macro reference", False, "vbaProject" in rels)

    if FAILURES:
        print(f"FAIL: {len(FAILURES)} of {CHECKS} expectations did not hold")
        for failure in FAILURES:
            print(f"  - {failure}")
        return 1

    print(f"OK: {CHECKS} package expectations verified")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_package.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(verify(sys.argv[1]))
