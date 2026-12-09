#!/usr/bin/env python3
"""Independent verification that CellForge writes valid Palier 3 OOXML parts:
- Rich text runs (<si><r><rPr>...) in xl/sharedStrings.xml readable by openpyxl
- Automation scripts customXml part under urn:cellforge:scripts:1
- Hidden solver_* sheet-scoped defined names readable by openpyxl

Exits 0 on success, 1 on any check failure.
"""

from __future__ import annotations

import json
import sys
import zipfile
from xml.etree import ElementTree as ET
from openpyxl import load_workbook

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def main(path: str) -> int:
    wb = load_workbook(path)
    check("sheet exists", True, "Palier3" in wb.sheetnames)
    ws = wb["Palier3"]
    check("rich text plain value readable", "Hot deal", ws["A1"].value)

    # Hidden solver_* defined names readable by openpyxl
    sheet_names = {dn.name: dn for dn in ws.defined_names.values()}
    check("solver_opt present", True, "solver_opt" in sheet_names)
    check("solver_opt hidden", True, bool(sheet_names["solver_opt"].hidden) if "solver_opt" in sheet_names else False)
    check("solver_adj present", True, "solver_adj" in sheet_names)

    with zipfile.ZipFile(path) as zf:
        # Rich text runs in xl/sharedStrings.xml
        sst_xml = zf.read("xl/sharedStrings.xml").decode("utf-8")
        sst_root = ET.fromstring(sst_xml)
        rich_sis = [si for si in sst_root if any(c.tag.endswith("}r") for c in si)]
        check("rich <si> count >= 1", True, len(rich_sis) >= 1)
        if rich_sis:
            runs = [c for c in rich_sis[-1] if c.tag.endswith("}r")]
            check("rich runs count", 2, len(runs))
            has_bold = any(el.tag.endswith("}b") for el in runs[0].iter())
            check("first run bold", True, has_bold)

        # Automation scripts customXml part
        script_items = [
            name
            for name in zf.namelist()
            if name.startswith("customXml/item") and name.endswith(".xml") and "Props" not in name
        ]
        found_scripts = False
        for name in script_items:
            raw = zf.read(name).decode("utf-8")
            if "urn:cellforge:scripts:1" in raw:
                root = ET.fromstring(raw)
                payload = json.loads(root.text or "[]")
                if isinstance(payload, list) and len(payload) == 1 and payload[0].get("name") == "AutoSum":
                    found_scripts = True
        check("cellforge scripts customXml part", True, found_scripts)

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print("ok: Palier 3 rich text, scripts customXml, and solver_* names verified")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_palier3.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
