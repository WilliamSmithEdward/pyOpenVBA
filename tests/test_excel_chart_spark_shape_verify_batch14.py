"""Replay Batch 14 live-Excel verification fixture (ChartGroup, Series, ErrorBars, LeaderLines,
ChartFormat, DataLabel, FullSeriesCollection, Point, Sparkline*, Shape, ShapeRange)."""

from __future__ import annotations

import json
import struct
import tempfile
import zlib
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "chart_spark_shape_verify_batch14.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
SOURCES: dict[str, str] = DATA["sources"]
MEASURED: dict[str, dict[str, dict[str, str]]] = DATA["measured"]
MATCH_SET: set[tuple[str, str]] = {(obj, mem) for obj, mem in DATA["matches"]}

GROUP_TO_CLASS: dict[str, str] = {
    "ChartGroup_Pie": "ChartGroup",
    "ChartGroup_Doughnut": "ChartGroup",
    "ChartGroup_Line": "ChartGroup",
    "ChartGroup_Stacked": "ChartGroup",
    "Series_PieAndCol": "Series",
    "Series_ErrorBars": "Series",
    "ErrorBars": "ErrorBars",
    "LeaderLines": "LeaderLines",
    "ChartFormat": "ChartFormat",
    "DataLabel": "DataLabel",
    "DataTable": "DataTable",
    "FullSeriesCollection": "FullSeriesCollection",
    "Axis_Misc": "Axis",
    "Point_Misc": "Point",
    "TickLabels_Misc": "TickLabels",
    "CategoryCollection_Misc": "CategoryCollection",
    "SparklineGroup": "SparklineGroup",
    "SparklineGroups": "SparklineGroups",
    "SparkPoints": "SparkPoints",
    "SparkAxes": "SparkAxes",
    "SparkHorizontalAxis": "SparkHorizontalAxis",
    "SparkVerticalAxis": "SparkVerticalAxis",
    "SparkColor": "SparkColor",
    "Shape_Misc": "Shape",
    "ShapeRange_Misc": "ShapeRange",
    "ShapeRange_FreeAndPic": "ShapeRange",
}


def _make_tiny_png(path: Path) -> None:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", 2, 2, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + b"\xff\x00\x00" * 2 for _ in range(2))
    png = b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")
    path.write_bytes(png)


def _parse(raw: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in raw.replace("\r\n", "\n").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


GROUPS_WITH_MATCHES = [
    g for g, cls_name in GROUP_TO_CLASS.items()
    if g in SOURCES and any((cls_name, m) in MATCH_SET for m in MEASURED.get(g, {}))
]


@pytest.mark.parametrize("group", GROUPS_WITH_MATCHES)
def test_batch14_live_excel_matches(group: str) -> None:
    cls_name = GROUP_TO_CLASS[group]
    src = SOURCES[group]
    expected_map = MEASURED[group]
    with tempfile.TemporaryDirectory() as tmp:
        png_path = str(Path(tmp) / "tiny.png")
        _make_tiny_png(Path(png_path))
        reports: dict[str, dict[str, str]] = {}
        for tag, fn, rnd in (
            ("r1_early", "RunEarly", 1),
            ("r1_late", "RunLate", 1),
            ("r2_early", "RunEarly", 2),
            ("r2_late", "RunLate", 2),
        ):
            app = ExcelApplication(sandbox=False)
            app.add_workbook()
            app.add_module(src, name="Probe")
            reports[tag] = _parse(str(app.run(f"Probe.{fn}", rnd, png_path)))

        for member, exp in expected_map.items():
            if (cls_name, member) not in MATCH_SET:
                continue
            got = {tag: reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
            assert got == exp, f"{cls_name}.{member}: got {got!r}, expected {exp!r}"
