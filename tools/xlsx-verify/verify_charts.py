#!/usr/bin/env python3
"""Independent verification that CellForge wrote real DrawingML charts.

openpyxl reads the workbook and checks that each expected chart kind (including
radar, bubble, surface and the 3D variants) is present with the stated title. Exits 0 on success, 1 otherwise.
"""

from __future__ import annotations

import re
import sys
import zipfile
from openpyxl import load_workbook
from openpyxl.chart import (
    AreaChart,
    BarChart,
    BubbleChart,
    DoughnutChart,
    LineChart,
    PieChart,
    RadarChart,
    ScatterChart,
    SurfaceChart,
)
from openpyxl.chart.area_chart import AreaChart3D
from openpyxl.chart.bar_chart import BarChart3D
from openpyxl.chart.line_chart import LineChart3D
from openpyxl.chart.pie_chart import PieChart3D
from openpyxl.chart.surface_chart import SurfaceChart3D

FAILURES: list[str] = []


def check(label: str, expected: object, actual: object) -> None:
    if expected != actual:
        FAILURES.append(f"{label}: expected {expected!r}, got {actual!r}")


def title_of(chart: object) -> str | None:
    title = getattr(chart, "title", None)
    if title is None:
        return None
    tx = getattr(title, "tx", None)
    rich = getattr(tx, "rich", None) if tx is not None else None
    paragraphs = getattr(rich, "p", None) if rich is not None else None
    if not paragraphs:
        return None
    parts: list[str] = []
    for paragraph in paragraphs:
        for run in getattr(paragraph, "r", None) or []:
            text = getattr(run, "t", None)
            if text:
                parts.append(text)
    return "".join(parts) or None


def main(path: str) -> int:
    workbook = load_workbook(path)
    sheet = workbook.active
    charts = list(sheet._charts)
    check("chart count", 15, len(charts))

    by_title = {title_of(chart): chart for chart in charts}
    for title, kind in [
        ("Title col", BarChart),
        ("Title bar", BarChart),
        ("Title line", LineChart),
        ("Title pie", PieChart),
        ("Title doughnut", DoughnutChart),
        ("Title area", AreaChart),
        ("Title scatter", ScatterChart),
        ("Title radar", RadarChart),
        ("Title bubble", BubbleChart),
        ("Title surface", SurfaceChart),
        ("Title 3D col", BarChart3D),
        ("Title 3D line", LineChart3D),
        ("Title 3D area", AreaChart3D),
        ("Title 3D pie", PieChart3D),
        ("Title 3D surface", SurfaceChart3D),
    ]:
        chart = by_title.get(title)
        if chart is None:
            FAILURES.append(f"missing chart titled {title!r}; have {sorted(t for t in by_title if t)}")
            continue
        check(f"{title} type", kind, type(chart))
        if isinstance(chart, BarChart) and title == "Title col":
            check("col barDir", "col", chart.type)
        if isinstance(chart, BarChart) and title == "Title bar":
            check("bar barDir", "bar", chart.type)
        if isinstance(chart, BubbleChart):
            ser = chart.series[0]
            check("bubble has sizes", True, ser.bubbleSize is not None)
            check("bubble has x values", True, ser.xVal is not None)

    # openpyxl does not surface <c:view3D>; read the camera from the raw part.
    with zipfile.ZipFile(path) as archive:
        cameras = [
            archive.read(name).decode("utf-8")
            for name in archive.namelist()
            if re.fullmatch(r"xl/charts/chart\d+\.xml", name)
        ]
    explicit = [xml for xml in cameras if "Title 3D col" in xml]
    check("3D col chart part count", 1, len(explicit))
    if explicit:
        check("3D col rotX", True, '<c:rotX val="20"/>' in explicit[0])
        check("3D col rotY", True, '<c:rotY val="30"/>' in explicit[0])

    if FAILURES:
        for line in FAILURES:
            print(line)
        return 1
    print(f"ok: {len(charts)} charts verified by openpyxl")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("usage: verify_charts.py <workbook.xlsx>", file=sys.stderr)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
