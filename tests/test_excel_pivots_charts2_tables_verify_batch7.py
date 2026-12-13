"""Replay live-Excel verification measurements for 155 ChartGroup, Series,
DataTable, ChartFormat, CalloutFormat, Pivot*, ListObject/AutoFilter/Sort,
Hyperlink/Comment/Validation/PageBreak/AllowEditRange/DocumentProperties members
across 35 classes over two fresh held-out rounds (early-bound and late-bound).
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "pivots_charts2_tables_verify_batch7.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
MATCHES_BY_CLASS: dict[str, list[str]] = {}
for obj, member in DATA["matches"]:
    MATCHES_BY_CLASS.setdefault(obj, []).append(member)


def _parse_report(text: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for line in text.splitlines():
        if "=" in line:
            k, v = line.split("=", 1)
            out[k] = v
    return out


@pytest.mark.parametrize("cls_name", sorted(MATCHES_BY_CLASS))
def test_pivots_charts2_tables_verify_batch7(cls_name: str) -> None:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    mod = f"PCTVerify_{cls_name}"
    app.add_module(DATA["sources"][cls_name], name=mod)

    actual_reports = {
        "r1_early": _parse_report(str(app.run(f"{mod}.RunEarly", 1))),
        "r1_late": _parse_report(str(app.run(f"{mod}.RunLate", 1))),
        "r2_early": _parse_report(str(app.run(f"{mod}.RunEarly", 2))),
        "r2_late": _parse_report(str(app.run(f"{mod}.RunLate", 2))),
    }
    measured_cls = DATA["measured"][cls_name]
    for member in MATCHES_BY_CLASS[cls_name]:
        actual = {tag: actual_reports[tag].get(member, "MISSING") for tag in ("r1_early", "r1_late", "r2_early", "r2_late")}
        assert actual == measured_cls[member], f"{cls_name}.{member}: {actual} != {measured_cls[member]}"
