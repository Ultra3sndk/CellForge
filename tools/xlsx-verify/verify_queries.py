#!/usr/bin/env python3
"""Independent verification of saved imports (queries).

    verify_queries.py check <in.xlsx>

Reads a CellForge workbook with two tools that share no code with this project:

* `zipfile` and `xml.etree`, to check the package the way a strict OPC reader
  would — the custom XML part is well formed XML, declares its namespace, is
  reachable from the workbook through a `customXml` relationship, has the
  properties part and content type a datastore item needs, and its JSON holds
  the queries the test saved;
* `openpyxl`, to check that the workbook still loads with the part present and
  that the cells a query loaded hold the values the query produced.

Exits 0 on success, 1 otherwise.
"""

from __future__ import annotations

import json
import sys
import xml.etree.ElementTree as ET
import zipfile

from openpyxl import load_workbook

NS_QUERIES = "urn:cellforge:queries:1"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
TYPES = "{http://schemas.openxmlformats.org/package/2006/content-types}"
CUSTOM_XML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
CUSTOM_XML_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps"
DS = "{http://schemas.openxmlformats.org/officeDocument/2006/customXml}"

FAILURES: list[str] = []


def check_equal(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def verify(path: str) -> int:
    with zipfile.ZipFile(path) as package:
        names = set(package.namelist())
        check_equal("zip integrity", None, package.testzip())

        rels = ET.fromstring(package.read("xl/_rels/workbook.xml.rels"))
        targets = [r.get("Target") for r in rels.iter(REL) if r.get("Type") == CUSTOM_XML]
        check_equal("workbook customXml relationships", ["../customXml/item1.xml"], targets)

        item = ET.fromstring(package.read("customXml/item1.xml"))  # raises on malformed XML
        check_equal("root element", f"{{{NS_QUERIES}}}cellforgeQueries", item.tag)
        queries = json.loads(item.text or "[]")
        check_equal("query names", ["Ventes", "Commandes"], [q["name"] for q in queries])
        check_equal("load range", "A1:G5", queries[1]["loaded"]["range"])

        item_rels = ET.fromstring(package.read("customXml/_rels/item1.xml.rels"))
        props = [(r.get("Type"), r.get("Target")) for r in item_rels.iter(REL)]
        check_equal("item relationships", [(CUSTOM_XML_PROPS, "itemProps1.xml")], props)

        properties = ET.fromstring(package.read("customXml/itemProps1.xml"))
        check_equal("props root", f"{DS}datastoreItem", properties.tag)
        refs = [ref.get(f"{DS}uri") for ref in properties.iter(f"{DS}schemaRef")]
        check_equal("schema reference", [NS_QUERIES], refs)

        content_types = ET.fromstring(package.read("[Content_Types].xml"))
        overrides = {
            o.get("PartName"): o.get("ContentType") for o in content_types.iter(f"{TYPES}Override")
        }
        check_equal(
            "props content type",
            "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
            overrides.get("/customXml/itemProps1.xml"),
        )
        defaults = {d.get("Extension") for d in content_types.iter(f"{TYPES}Default")}
        if "xml" not in defaults:
            FAILURES.append("no Default content type for .xml")
        for part in ("customXml/item1.xml", "customXml/itemProps1.xml"):
            if part not in names:
                FAILURES.append(f"missing part {part}")

    workbook = load_workbook(path)
    check_equal("sheets", ["Résumé", "Commandes"], workbook.sheetnames)
    sheet = workbook["Commandes"]
    header = [cell.value for cell in sheet[1]]
    check_equal(
        "header",
        ["id", "client.name", "client.city", "amount", "paid", "tags", "note"],
        header,
    )
    check_equal("row 2", [1, "Alice", "Lyon", 120.5, True, '["a","b"]', None], [c.value for c in sheet[2]])
    check_equal("row 5", [4, "Dan", "Lille", None, False, None, None], [c.value for c in sheet[5]])

    if FAILURES:
        for failure in FAILURES:
            print(f"FAIL {failure}")
        return 1
    print("ok: queries verified")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[1] != "check":
        print(__doc__)
        sys.exit(2)
    sys.exit(verify(sys.argv[2]))
