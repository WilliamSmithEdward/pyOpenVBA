"""Replay live-Excel verification measurements for 7 fixed discrepancies across
two fresh held-out rounds (early-bound and late-bound):
- DropDown._Default, DropDown.Selected
- ListBox._Default, ListBox.Selected
- DataLabel.Characters
- Font.OutlineFont, Font.Shadow
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "discrepancy_fixes_verify.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
CASES: list[tuple[int, str, str, dict[str, str]]] = [
    (idx, obj, member, expected)
    for idx, (obj, member, expected) in enumerate(DATA["cases"])
]


@pytest.fixture(scope="module")
def excel_app() -> ExcelApplication:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(DATA["source"], name="DiscFix")
    return app


@pytest.mark.parametrize(
    ("idx", "obj", "member", "expected"),
    CASES,
    ids=[f"{obj}.{member}" for _, obj, member, _ in CASES],
)
def test_discrepancy_fixes_verify(
    excel_app: ExcelApplication,
    idx: int,
    obj: str,
    member: str,
    expected: dict[str, str],
) -> None:
    actual = {
        "r1_early": str(excel_app.run("DiscFix.RunEarly", idx, 1)),
        "r1_late": str(excel_app.run("DiscFix.RunLate", idx, 1)),
        "r2_early": str(excel_app.run("DiscFix.RunEarly", idx, 2)),
        "r2_late": str(excel_app.run("DiscFix.RunLate", idx, 2)),
    }
    assert actual == expected, f"{obj}.{member}: {actual} != {expected}"
