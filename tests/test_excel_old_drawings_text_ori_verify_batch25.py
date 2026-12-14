"""Replay Batch 25 live-Excel verification fixture for 12 unlocked old-drawing members across
Arc, Oval, Rectangle, and TextBox (Text, Caption, Orientation)."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "old_drawings_text_ori_verify_batch25.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
SOURCES: dict[str, str] = DATA["sources"]
MEASURED: dict[str, dict[str, dict[str, str]]] = DATA["measured"]
MATCH_SET: set[tuple[str, str]] = {(obj, mem) for obj, mem in DATA["matches"]}

GROUP_TO_CLASS: dict[str, str] = {
    "Arc_TextOri": "Arc",
    "Oval_TextOri": "Oval",
    "Rectangle_TextOri": "Rectangle",
    "TextBox_TextOri": "TextBox",
}


def _parse(raw: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in raw.replace("\r\n", "\n").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


@pytest.mark.parametrize("group", list(GROUP_TO_CLASS.keys()))
def test_batch25_old_drawings_text_and_orientation(group: str) -> None:
    cls_name = GROUP_TO_CLASS[group]
    src = SOURCES[group]
    expected_map = MEASURED[group]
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
        reports[tag] = _parse(str(app.run(f"Probe.{fn}", rnd)))

    for member, exp in expected_map.items():
        assert (cls_name, member) in MATCH_SET
        got = {tag: reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
        assert got == exp, f"{cls_name}.{member}: got {got!r}, expected {exp!r}"
