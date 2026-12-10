#!/usr/bin/env python3
"""Independent verification that CellForge writes valid Palier 4 OOXML parts:
- <sheetProtection> readable by openpyxl with matching Excel legacy password hash and flags
- Conditional formatting <cfRule type="iconSet"> readable by openpyxl
- xl/threadedComments/threadedComment1.xml + xl/persons/person.xml valid XML
- customXml slicers part (urn:cellforge:slicers:1)
- Pivot cache calculated field (<cacheField formula="..." databaseField="0"/>)

Exits 0 on success, 1 on any check failure.
"""

from __future__ import annotations

import json
import sys
import zipfile
from xml.etree import ElementTree as ET
from openpyxl import load_workbook
from openpyxl.utils.protection import hash_password

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def main(path: str) -> int:
    wb = load_workbook(path)
    check("sheet Palier4 exists", True, "Palier4" in wb.sheetnames)
    ws = wb["Palier4"]

    # 1. Sheet protection readable by openpyxl with exact Excel legacy hash compatibility
    check("protection.sheet active", True, bool(ws.protection.sheet))
    check("protection.password matches openpyxl hash_password", hash_password("Secret42").upper(), (ws.protection.password or "").upper())
    check("protection.sort allowed (False)", False, bool(ws.protection.sort))
    check("protection.autoFilter allowed (False)", False, bool(ws.protection.autoFilter))

    # 2. Conditional formatting iconSet readable by openpyxl
    icon_rules = []
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            if rule.type == "iconSet" and rule.iconSet is not None:
                icon_rules.append(rule)
    check("iconSet CF rule count >= 1", True, len(icon_rules) >= 1)
    if icon_rules:
        check("iconSet preset", "3Arrows", icon_rules[0].iconSet.iconSet)
        check("iconSet reverse", True, bool(icon_rules[0].iconSet.reverse))

    # 3. Package-level inspection: threadedComments, persons, slicers customXml, pivot calculatedField
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        check("xl/persons/person.xml exists", True, "xl/persons/person.xml" in names)
        check("xl/threadedComments/threadedComment1.xml exists", True, "xl/threadedComments/threadedComment1.xml" in names)
        if "xl/threadedComments/threadedComment1.xml" in names:
            tc_root = ET.fromstring(zf.read("xl/threadedComments/threadedComment1.xml").decode("utf-8"))
            tc_nodes = [el for el in tc_root if el.tag.endswith("}threadedComment")]
            check("threadedComment entries (root + reply)", 2, len(tc_nodes))
            if tc_nodes:
                check("root threadedComment resolved done=1", "1", tc_nodes[0].attrib.get("done"))

        found_slicer = False
        for name in names:
            if name.startswith("customXml/item") and name.endswith(".xml") and "Props" not in name:
                raw = zf.read(name).decode("utf-8")
                if "urn:cellforge:slicers:1" in raw:
                    root = ET.fromstring(raw)
                    payload = json.loads(root.text or "[]")
                    if isinstance(payload, list) and len(payload) == 1 and payload[0].get("slicer", {}).get("name") == "Region Filter":
                        found_slicer = True
        check("cellforge slicers customXml part", True, found_slicer)

        found_calc_field = False
        for name in names:
            if name.startswith("xl/pivotCache/pivotCacheDefinition") and name.endswith(".xml"):
                cache_root = ET.fromstring(zf.read(name).decode("utf-8"))
                for cf_el in cache_root.iter():
                    if cf_el.tag.endswith("}cacheField") and cf_el.attrib.get("name") == "Profit":
                        if cf_el.attrib.get("databaseField") == "0" and "[Sales]" in (cf_el.attrib.get("formula") or ""):
                            found_calc_field = True
        check("pivot cache calculatedField Profit", True, found_calc_field)

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: Palier 4 sheetProtection, iconSet, threadedComments, slicers, and pivot calculatedField verified")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_palier4.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
