"""Replay Batch 18 live-Excel verification fixture (Application, Workbook, Range, ConditionValue,
SortField, CustomXMLParts)."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "app_wb_rng_oledb_verify_batch18.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
SOURCES: dict[str, str] = DATA["sources"]
MEASURED: dict[str, dict[str, dict[str, str]]] = DATA["measured"]
MATCH_SET: set[tuple[str, str]] = {(obj, mem) for obj, mem in DATA["matches"]}

GROUP_TO_CLASS: dict[str, str] = {
    "Application_Safe": "Application",
    "Workbook_Safe": "Workbook",
    "Range_Misc": "Range",
    "OLEDBConnection": "OLEDBConnection",
    "CalculatedItems_Misc": "CalculatedItems",
    "Errors_Misc": "Errors",
    "ConditionValue_Misc": "ConditionValue",
    "SortField_Misc": "SortField",
    "CustomXMLParts_Misc": "CustomXMLParts",
    "WebOptions_Misc": "WebOptions",
    "Workbooks_Misc": "Workbooks",
}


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
def test_batch18_live_excel_matches(group: str) -> None:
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
        if (cls_name, member) not in MATCH_SET:
            continue
        got = {tag: reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
        assert got == exp, f"{cls_name}.{member}: got {got!r}, expected {exp!r}"
