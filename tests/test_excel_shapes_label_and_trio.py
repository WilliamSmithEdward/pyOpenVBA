"""Replay live Excel VBA measurements for Shapes.AddLabel, TextRange2._NewEnum,
and the eight previously unassessed Shape/Office object-trio members
(scripts/measure_shapes_label_and_trio.py, tests/fixtures/shapes_label_and_trio.json).
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from pyopenvba.apps.excel import ExcelApplication
from pyopenvba.exceptions import VBAUnsupportedError

ROOT = Path(__file__).resolve().parents[1]
RECORD = json.loads((ROOT / "tests/fixtures/shapes_label_and_trio.json").read_text(encoding="utf-8"))

# Shape.OLEFormat on a non-formControl (e.g. TextBox) is explicitly reported as a gap.
EXPECTED_GAPS = {"shape_oleformat_on_textbox"}


@pytest.fixture(scope="module")
def app() -> ExcelApplication:
    made = ExcelApplication(sandbox=False)
    made.add_workbook()
    made.add_module(RECORD["source"], name="LabelAndTrio")
    return made


@pytest.mark.parametrize(
    ("index", "name", "expected"),
    [(idx, case[0], case[1]) for idx, case in enumerate(RECORD["cases"])],
    ids=[case[0] for case in RECORD["cases"]],
)
def test_live_excel_case(app: ExcelApplication, index: int, name: str, expected: str) -> None:
    if name in EXPECTED_GAPS:
        with pytest.raises(VBAUnsupportedError):
            app.run("LabelAndTrio.Probe", index)
        return
    actual = str(app.run("LabelAndTrio.Probe", index))
    assert actual == expected
