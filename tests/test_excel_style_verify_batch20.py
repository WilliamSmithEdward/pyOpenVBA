"""Replay Batch 20 live-Excel verification fixture for 18 unlocked Style members."""

from __future__ import annotations

import json
from pathlib import Path

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "style_verify_batch20.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
SOURCES: dict[str, str] = DATA["sources"]
MEASURED: dict[str, dict[str, dict[str, str]]] = DATA["measured"]
MATCH_SET: set[tuple[str, str]] = {(obj, mem) for obj, mem in DATA["matches"]}


def _parse(raw: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in raw.replace("\r\n", "\n").splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


def test_batch20_style_members() -> None:
    src = SOURCES["Style_Unlocked"]
    expected_map = MEASURED["Style_Unlocked"]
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
        assert ("Style", member) in MATCH_SET
        got = {tag: reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
        assert got == exp, f"Style.{member}: got {got!r}, expected {exp!r}"
