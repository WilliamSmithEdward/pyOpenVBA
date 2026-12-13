"""Replay live-Excel verification measurements for 114 Worksheet, Workbook, and
Application members across two fresh held-out rounds (early-bound and late-bound).
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

FIXTURE = Path(__file__).parent / "fixtures" / "core_verify_batch3.json"
DATA = json.loads(FIXTURE.read_text(encoding="utf-8"))
MATCHES: set[tuple[str, str]] = {(obj, member) for obj, member in DATA["matches"]}
CASES: list[tuple[int, str, str, dict[str, str]]] = [
    (idx, obj, member, expected)
    for idx, (obj, member, expected) in enumerate(DATA["cases"])
    if (obj, member) in MATCHES
]


@pytest.fixture(scope="module")
def excel_app() -> ExcelApplication:
    app = ExcelApplication(sandbox=False)
    app.add_workbook()
    app.add_module(DATA["source"], name="CoreVerify3")
    return app


@pytest.mark.parametrize(
    ("idx", "obj", "member", "expected"),
    CASES,
    ids=[f"{obj}.{member}" for _, obj, member, _ in CASES],
)
def test_core_verify_batch3(
    excel_app: ExcelApplication,
    idx: int,
    obj: str,
    member: str,
    expected: dict[str, str],
) -> None:
    actual = {
        "r1_early": str(excel_app.run("CoreVerify3.RunEarly", idx, 1)),
        "r1_late": str(excel_app.run("CoreVerify3.RunLate", idx, 1)),
        "r2_early": str(excel_app.run("CoreVerify3.RunEarly", idx, 2)),
        "r2_late": str(excel_app.run("CoreVerify3.RunLate", idx, 2)),
    }
    assert actual == expected, f"{obj}.{member}: {actual} != {expected}"
