"""Replay live Excel VBA measurements for Wave 1 single-member Excel APIs:
UserAccess.Delete, UserAccessList.DeleteAll, WebOptions.UseDefaultFolderSuffix,
TextColumn2.TextDirection, PageSetup.PrintQuality, and Windows.Arrange
(scripts/measure_quick_wins_wave1.py, tests/fixtures/quick_wins_wave1.json).
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication

ROOT = Path(__file__).resolve().parents[1]
RECORD = json.loads((ROOT / "tests/fixtures/quick_wins_wave1.json").read_text(encoding="utf-8"))


@pytest.fixture(scope="module")
def app() -> ExcelApplication:
    made = ExcelApplication(sandbox=False)
    made.add_workbook()
    made.add_module(RECORD["source"], name="QuickWinsWave1")
    return made


@pytest.mark.parametrize(
    ("index", "expected"),
    [(idx, case[1]) for idx, case in enumerate(RECORD["cases"])],
    ids=[case[0] for case in RECORD["cases"]],
)
def test_live_excel_case(app: ExcelApplication, index: int, expected: str) -> None:
    actual = str(app.run("QuickWinsWave1.Probe", index))
    assert actual == expected
