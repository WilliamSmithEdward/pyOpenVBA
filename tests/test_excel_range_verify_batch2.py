"""Replay live-Excel verification measurements for 41 Range members across two
fresh held-out rounds (early-bound As Range and late-bound As Object).
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "range_verify_batch2.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
MATCHES: set[str] = set(DATA["matches"])
CASES: list[tuple[int, str, dict[str, str]]] = [
    (idx, member, expected)
    for idx, (member, expected) in enumerate(DATA["cases"])
    if member in MATCHES
]


@pytest.fixture(scope="module")
def excel_app() -> ExcelApplication:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(DATA["source"], name="RangeVerify2")
    return app


@pytest.mark.parametrize(
    ("idx", "member", "expected"),
    CASES,
    ids=[member for _, member, _ in CASES],
)
def test_range_verify_batch2(
    excel_app: ExcelApplication,
    idx: int,
    member: str,
    expected: dict[str, str],
) -> None:
    actual = {
        "r1_early": str(excel_app.run("RangeVerify2.RunEarly", idx, 1)),
        "r1_late": str(excel_app.run("RangeVerify2.RunLate", idx, 1)),
        "r2_early": str(excel_app.run("RangeVerify2.RunEarly", idx, 2)),
        "r2_late": str(excel_app.run("RangeVerify2.RunLate", idx, 2)),
    }
    assert actual == expected, f"Range.{member}: {actual} != {expected}"
