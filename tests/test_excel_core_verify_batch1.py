"""Replay two consecutive fresh held-out live Excel rounds (early-bound and late-bound)
for 47 core Application, Workbook, and Worksheet members verified in
scripts/verify_core_objects_batch1.py (tests/fixtures/core_objects_verify_batch1.json).
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

ROOT = Path(__file__).resolve().parents[1]
RECORD = json.loads((ROOT / "tests/fixtures/core_objects_verify_batch1.json").read_text(encoding="utf-8"))
MATCHED = {f"{cls}.{member}" for cls, member in RECORD["matches"]}


@pytest.fixture(scope="module")
def app() -> ExcelApplication:
    made = ExcelApplication(sandbox=False)
    made.add_workbook()
    made.add_module(RECORD["source"], name="CoreVerify1")
    return made


CASES = [
    (idx, name, expected)
    for idx, (name, expected) in enumerate(RECORD["cases"])
    if name in MATCHED
]


@pytest.mark.parametrize(
    ("index", "name", "expected"),
    CASES,
    ids=[case[1] for case in CASES],
)
def test_core_member_two_heldout_rounds(
    app: ExcelApplication, index: int, name: str, expected: dict[str, str]
) -> None:
    del name
    actual = {
        "r1_early": str(app.run("CoreVerify1.RunEarly", index, 1)),
        "r1_late": str(app.run("CoreVerify1.RunLate", index, 1)),
        "r2_early": str(app.run("CoreVerify1.RunEarly", index, 2)),
        "r2_late": str(app.run("CoreVerify1.RunLate", index, 2)),
    }
    assert actual == expected
