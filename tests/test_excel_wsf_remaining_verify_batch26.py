"""Replay Batch 26 live-Excel verification fixture for 78 remaining WorksheetFunction members."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "wsf_remaining_verify_batch26.json"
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


@pytest.mark.parametrize("group", list(SOURCES.keys()))
def test_batch26_worksheet_functions(group: str) -> None:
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
        if ("WorksheetFunction", member) not in MATCH_SET:
            continue
        got = {tag: reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
        assert got == exp, f"WorksheetFunction.{member}: got {got!r}, expected {exp!r}"
